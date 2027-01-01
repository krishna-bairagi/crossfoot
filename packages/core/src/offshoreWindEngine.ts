/**
 * Crossfoot v19.8.0 — 73rd Enterprise Super-Engine:
 * Institutional Offshore-Wind, HVDC Subsea-Interconnector & Regulated-Transmission
 * Project-Finance Engine (Dogger Bank / Hornsea / Ørsted / TenneT HVDC / OFTO / BOEM CfD).
 *
 * Deterministic project-finance audit covering:
 *  - OW-01A/B/C: WTG Turbine Count × Rating = Nameplate MW, P50/P90 Net Capacity Factor & Annual GWh Yield (MW × 8.760 × CF%)
 *  - OW-02A/B/C/D: Offshore EPC CapEx Stack (WTG+Foundations + BoP/OSS/Subsea HVDC + Dev/Owner's/IDC), Unit $/kW Benchmark, Sources & Uses Tie
 *  - OW-03A/B: CfD / OREC / Offshore PPA Fixed Revenue Tie & Annual Project CFADS (Revenue − O&M/Seabed/OFTO OpEx)
 *  - OW-04A/B/C: CfD Contracted Share, CfD/OFTO Remaining Revenue Term & Seabed/BOEM Lease Tail Coverage
 *  - OW-05A/B/C/D: P50 Project DSCR Tie & Covenant, P90 Debt-Sizing DSCR & Loan Life Coverage Ratio (LLCR)
 *  - OW-06A/B/C: Offtaker / CfD Counterparty Schedule Tie, IG Credit Mix (derived from rating if omitted) & Single Non-Sovereign Buyer Concentration
 *  - OW-ERR / OW-NEG: Fail-closed Formula Error & Negative Physical/Coverage Integrity Gates
 */

import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parseFinancialNumber } from "./decimal.ts";

export type OffshoreWindCheckStatus = "PASS" | "WATCH" | "FAIL";

export type OffshoreWindOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface OffshoreWindCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface OffshoreWindCheck {
  id: string;
  category:
    | "Wind Farm Capacity & Energy Yield"
    | "Offshore CapEx, $/kW & Funding Stack"
    | "CfD / Regulated Revenue & CFADS"
    | "CfD Tenor & Seabed Lease Tail"
    | "Project Debt Coverage (P50/P90 DSCR & LLCR)"
    | "Offtaker Credit & Sovereign CfD Concentration"
    | "Formula & Integrity Gate";
  title: string;
  status: OffshoreWindCheckStatus;
  expected?: string;
  actual?: string;
  delta?: string;
  detail: string;
  refs: OffshoreWindCellRef[];
}

export interface OffshoreWindOfftakerRow {
  buyer: string;
  buyerGroup: string;
  creditRating?: string;
  isSovereignOrRegulated: boolean;
  isInvestmentGrade?: boolean;
  allocatedMw?: number;
  annualRevenue?: number;
  allocationSharePct?: number;
  remainingTermYrs?: number;
  refs: OffshoreWindCellRef[];
}

export interface OffshoreWindMetrics {
  turbineCount?: number;
  turbineRatingMw?: number;
  nameplateCapacityMw?: number;
  p50NetCapacityFactorPct?: number;
  p90NetCapacityFactorPct?: number;
  annualP50GenerationGwh?: number;
  annualP90GenerationGwh?: number;
  turbineFoundationCapex?: number;
  bopSubseaHvdcCapex?: number;
  devOwnersIdcCapex?: number;
  totalProjectCapex?: number;
  unitCapexPerKw?: number;
  seniorProjectDebt?: number;
  sponsorEquity?: number;
  taxEquityGrant?: number;
  totalFundingSources?: number;
  cfdStrikePricePerMwh?: number;
  cfdContractedSharePct?: number;
  cfdRemainingTermYrs?: number;
  seabedLeaseRemainingYrs?: number;
  annualContractedRevenue?: number;
  totalProjectRevenue?: number;
  annualOpexPerKwYr?: number;
  annualOmExpense?: number;
  projectCfads?: number;
  annualDebtService?: number;
  p50Dscr?: number;
  p90Dscr?: number;
  llcr?: number;
  igOfftakerSharePct?: number;
  maxSingleBuyerSharePct?: number;
  maxSingleBuyerName?: string;
  maxSingleBuyerSovereign?: boolean;
  offshoreScore: number;
  offshoreGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface OffshoreWindAuditOptions {
  /** Minimum P50 Net Capacity Factor % benchmark (default 42.0%; distress < 34.0%) */
  minP50CfPct?: number;
  /** Maximum Unit Offshore CapEx benchmark in $/kW (default 4500; overrun > 6000; USD/EUR/GBP only unless explicitly set) */
  maxCapexPerKw?: number;
  /** Minimum CfD / Long-Term PPA Contracted Share % (default 75.0%; merchant breach < 60.0%) */
  minCfdSharePct?: number;
  /** Minimum CfD / Regulated Revenue Remaining Term in years (default 15.0; breach < 10.0) */
  minCfdTermYrs?: number;
  /** Minimum Seabed / BOEM Lease Remaining Term in years (default 25.0; breach < 18.0) */
  minLeaseTermYrs?: number;
  /** Minimum Investment-Grade Offtaker Share % (default 75.0%; sub-IG breach < 55.0%) */
  minIgOfftakerPct?: number;
  /** Minimum P50 Project DSCR (default 1.35x; default breach < 1.15x) */
  minP50Dscr?: number;
  /** Minimum P90 Debt-Sizing DSCR (default 1.15x; breach < 1.05x) */
  minP90Dscr?: number;
  /** Minimum Loan Life Coverage Ratio LLCR (default 1.40x; hard breach < 1.15x) */
  minLlcr?: number;
  /** Maximum Single Non-Sovereign Buyer Share % (default 40.0%; severe > 55.0%) */
  maxSingleBuyerPct?: number;
  /** Monetary materiality tolerance in base currency units (default 0.01M = 10,000; 0 = exact) */
  materiality?: number;
  /** Currency override (ISO-4217) */
  currency?: string;
}

export interface OffshoreWindAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceKind: "XLSX" | "PDF";
  currency: string;
  periodLabel: string;
  overallStatus: OffshoreWindOverallStatus;
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: OffshoreWindMetrics;
  offtakers: OffshoreWindOfftakerRow[];
  checks: OffshoreWindCheck[];
  warnings: string[];
}

interface MetricPoint {
  value: number;
  ref?: OffshoreWindCellRef;
  label?: string;
}

interface ExtractedOffshoreWindData {
  sourceName: string;
  sourceKind: "XLSX" | "PDF";
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  formulaErrors: OffshoreWindCellRef[];
  metrics: {
    turbineCount?: MetricPoint;
    turbineRatingMw?: MetricPoint;
    nameplateCapacityMw?: MetricPoint;
    p50NetCapacityFactorPct?: MetricPoint;
    p90NetCapacityFactorPct?: MetricPoint;
    annualP50GenerationGwh?: MetricPoint;
    annualP90GenerationGwh?: MetricPoint;
    turbineFoundationCapex?: MetricPoint;
    bopSubseaHvdcCapex?: MetricPoint;
    devOwnersIdcCapex?: MetricPoint;
    totalProjectCapex?: MetricPoint;
    unitCapexPerKw?: MetricPoint;
    seniorProjectDebt?: MetricPoint;
    sponsorEquity?: MetricPoint;
    taxEquityGrant?: MetricPoint;
    totalFundingSources?: MetricPoint;
    cfdStrikePricePerMwh?: MetricPoint;
    cfdContractedSharePct?: MetricPoint;
    cfdRemainingTermYrs?: MetricPoint;
    seabedLeaseRemainingYrs?: MetricPoint;
    annualContractedRevenue?: MetricPoint;
    totalProjectRevenue?: MetricPoint;
    annualOpexPerKwYr?: MetricPoint;
    annualOmExpense?: MetricPoint;
    projectCfads?: MetricPoint;
    annualDebtService?: MetricPoint;
    p50Dscr?: MetricPoint;
    p90Dscr?: MetricPoint;
    llcr?: MetricPoint;
    igOfftakerSharePct?: MetricPoint;
  };
  offtakers: OffshoreWindOfftakerRow[];
  warnings: string[];
}

const EXCEL_ERROR_RE = /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!)$/i;

const CURRENCY_SYMBOLS: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  JPY: "¥",
  CNY: "¥",
  KRW: "₩",
  INR: "₹",
  CHF: "CHF ",
  CAD: "C$",
  AUD: "A$",
  NZD: "NZ$",
  HKD: "HK$",
  SGD: "S$",
  TWD: "NT$",
  NOK: "NOK ",
  DKK: "DKK ",
  SEK: "SEK ",
};

const ZERO_DEC_CCY = new Set(["JPY", "KRW"]);
const BENCHMARK_KW_CCY = new Set(["USD", "EUR", "GBP"]);

function ccySym(ccy: string): string {
  return CURRENCY_SYMBOLS[ccy.toUpperCase()] ?? `${ccy.toUpperCase()} `;
}

function fmtMoney(v: number, ccy: string): string {
  const sym = ccySym(ccy);
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return ZERO_DEC_CCY.has(ccy.toUpperCase())
    ? `${sign}${sym}${Math.round(abs).toLocaleString("en-US")}`
    : `${sign}${sym}${abs.toFixed(2)}`;
}

function fmtUnitRate(v: number, ccy: string, unit: string): string {
  const sym = ccySym(ccy);
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  const numStr = ZERO_DEC_CCY.has(ccy.toUpperCase())
    ? Math.round(abs).toLocaleString("en-US")
    : abs >= 100
      ? Math.round(abs).toLocaleString("en-US")
      : abs.toFixed(2);
  return `${sign}${sym}${numStr}/${unit}`;
}

function cleanLabel(s: string): string {
  return s.replace(/[\r\n\t]+/g, " ").replace(/\s+/g, " ").trim();
}

function colLetter(c: number): string {
  let n = c + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function detectCurrency(text: string): string | undefined {
  const t = text;
  // RT185-10: Detect multi-char & non-USD symbols/codes BEFORE bare `$` fallback to USD!
  if (/\bGBP\b|£|\bsterling\b|\bpounds?\b/i.test(t)) return "GBP";
  if (/\bEUR\b|€|\beuros?\b/i.test(t)) return "EUR";
  if (/\bCHF\b|\bswiss\s+franc/i.test(t)) return "CHF";
  if (/\bDKK\b|\bdanish\s+krone/i.test(t)) return "DKK";
  if (/\bNOK\b|\bnorwegian\s+krone/i.test(t)) return "NOK";
  if (/\bSEK\b|\bswedish\s+krona/i.test(t)) return "SEK";
  if (/\bTWD\b|\bNT\$|\btaiwan\s+dollar/i.test(t)) return "TWD";
  if (/\bHKD\b|\bHK\$/i.test(t)) return "HKD";
  if (/\bNZD\b|\bNZ\$/i.test(t)) return "NZD";
  if (/\bSGD\b|\bS\$/i.test(t)) return "SGD";
  if (/\bBRL\b|\bR\$/i.test(t)) return "BRL";
  if (/\bMXN\b|\bMX\$/i.test(t)) return "MXN";
  if (/\bINR\b|₹|\brupees?\b/i.test(t)) return "INR";
  if (/\bCNY\b|\bRMB\b|CN¥/i.test(t)) return "CNY";
  if (/\bJPY\b|\byen\b|¥/i.test(t)) return "JPY";
  if (/\bKRW\b|₩|\bwon\b/i.test(t)) return "KRW";
  if (/\bAUD\b|\bA\$/i.test(t)) return "AUD";
  if (/\bCAD\b|\bC\$/i.test(t)) return "CAD";
  if (/\bZAR\b/i.test(t)) return "ZAR";
  if (/\bPLN\b/i.test(t)) return "PLN";
  if (/\bAED\b/i.test(t)) return "AED";
  if (/\bSAR\b/i.test(t)) return "SAR";
  if (/\bUSD\b|\bUS\$|\$/i.test(t)) return "USD";
  return undefined;
}

function detectPeriodLabel(text: string): string | undefined {
  const m = text.match(/\b(FY\s*20\d{2}[A-Z]?|CY\s*20\d{2}|20\d{2}E?|COD\s*20\d{2}|Q[1-4]\s*20\d{2})\b/i);
  return m ? m[1]!.replace(/\s+/g, "") : undefined;
}

/**
 * RT185-01: Detect sheet/table monetary banner scale without broken `\b` before `(` or currency symbols,
 * requiring currency or `in ` context so bare `"Dogger Bank (B)"` or `"Phase (M)"` never trigger scaling!
 */
function detectBannerScaleFromText(headerText: string): number {
  const ccyPat = "(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt)?[$€£¥₹₩]|usd|eur|gbp|dkk|nok|sek|twd|jpy|krw|cad|aud|nzd|chf|cny|inr|hkd|sgd|brl|mxn|zar|pln|aed|sar)";
  if (
    new RegExp(`\\bin\\s+(?:${ccyPat}\\s+)?billions?\\b|\\(\\s*${ccyPat}\\s*(?:bn|b|billions?)\\s*\\)|(?:^|[\\s(])${ccyPat}\\s*bn\\b`, "i").test(headerText)
  ) {
    return 1e9;
  }
  if (
    new RegExp(`\\bin\\s+(?:${ccyPat}\\s+)?millions?\\b|\\(\\s*${ccyPat}\\s*(?:mm|m|millions?)\\s*\\)|(?:^|[\\s(])${ccyPat}\\s*mm\\b`, "i").test(headerText)
  ) {
    return 1e6;
  }
  if (
    new RegExp(`\\bin\\s+(?:${ccyPat}\\s+)?thousands?\\b|\\(\\s*${ccyPat}\\s*(?:k|000s?|thousands?)\\s*\\)|\\(\\s*000s?\\s*\\)`, "i").test(headerText)
  ) {
    return 1e3;
  }
  return 1;
}

function detectSheetBannerScale(sheet: XlsxSheetModel): number {
  const maxR = Math.min(sheet.rowCount, 6);
  const maxC = Math.min(sheet.colCount, 8);
  let headerText = sheet.name + " ";
  for (let r = 0; r < maxR; r++) {
    for (let c = 0; c < maxC; c++) {
      const cell = sheet.cells.get(`${colLetter(c)}${r + 1}`);
      const v = getCellValue(cell);
      if (typeof v === "string") headerText += " " + v;
    }
  }
  return detectBannerScaleFromText(headerText);
}

function detectRowMonetaryScale(label: string, bannerScale: number): number {
  const l = label.toLowerCase();
  const explicit = detectBannerScaleFromText(l);
  if (explicit > 1) return explicit;
  return bannerScale;
}

/**
 * RT185-02: Strip offshore-wind / transmission dimensionless & rate units BEFORE calling parseFinancialNumber
 * so trailing units (e.g. "15.0 MW", "15MW", "5,466 GWh", "£73.00/MWh", "7.3p/kWh", "10.5¢/kWh", "$4,100/kW", "80WTGs")
 * never trigger spurious K/M/B/T suffix multiplication or parse failures.
 */
function stripOffshoreWindUnits(raw: string): string {
  return raw
    // Strip c/kWh, p/kWh, ¢/kWh, cents/kWh, pence/kWh BEFORE bare kWh!
    .replace(/(?:^|(?<=[\s\d(]))(?:cents?|pence|[cp¢])\s*\/\s*kwh\b/gi, "")
    .replace(/\/\s*(?:kw[\s-]*yr|mw[\s-]*yr|mwh|kwh|kw|mw|yr|year|annum)\b/gi, "")
    .replace(/(?:^|(?<=[\s\d(]))per\s+(?:kw[\s-]*yr|mw[\s-]*yr|mwh|kwh|kw|mw|yr|year)\b/gi, "")
    .replace(/(?:^|(?<=[\s\d(]))(?:twh|gwh|mwh|kwh)\b/gi, "")
    .replace(/(?:^|(?<=[\s\d(]))(?:gw|mw|kw|wtgs?|turbines?|years?|yrs?|mos?|months?)\b/gi, "")
    .replace(/\s*x\s*$/i, "")
    .trim();
}

function parseRawNumeric(
  raw: unknown,
  opts: { isPercent?: boolean; isMoney?: boolean; moneyScale?: number } = {},
): number | undefined {
  if (typeof raw === "number") {
    if (!Number.isFinite(raw)) return undefined;
    if (opts.isPercent) {
      return Math.abs(raw) > 0 && Math.abs(raw) <= 1 ? raw * 100 : raw;
    }
    return opts.isMoney ? raw * (opts.moneyScale ?? 1) : raw;
  }
  if (typeof raw !== "string") return undefined;
  const trimmed = raw.trim();
  if (!trimmed || trimmed === "—" || trimmed === "-" || trimmed === "N/A" || EXCEL_ERROR_RE.test(trimmed)) {
    return undefined;
  }
  if (opts.isMoney) {
    const parsed = parseFinancialNumber(trimmed, {
      bannerScale: BigInt(Math.round(opts.moneyScale ?? 1)),
    });
    if (!parsed) return undefined;
    return Number(parsed.valueMicro) / 1e6;
  }
  const hasExplicitPct = trimmed.includes("%");
  const stripped = stripOffshoreWindUnits(trimmed);
  if (!stripped) return undefined;
  // Direct clean numeric extraction after stripping physical units
  const m = stripped.match(/^\(?([+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\)?%?$/);
  if (m) {
    const isParenNeg = stripped.startsWith("(") && stripped.endsWith(")");
    let num = Number(m[1]!.replace(/,/g, ""));
    if (!Number.isFinite(num)) return undefined;
    if (isParenNeg) num = -Math.abs(num);
    if (opts.isPercent && !hasExplicitPct && Math.abs(num) > 0 && Math.abs(num) <= 1) {
      num *= 100;
    }
    return num;
  }
  const parsed = parseFinancialNumber(stripped, { bannerScale: 1n });
  if (!parsed) return undefined;
  let val = Number(parsed.valueMicro) / 1e6;
  if (opts.isPercent) {
    if (parsed.isPercent) return val * 100;
    if (Math.abs(val) > 0 && Math.abs(val) <= 1) val *= 100;
  }
  return val;
}

function normalizeCapacityToMw(val: number, label: string, rawText: string): number {
  const combined = `${label} ${rawText}`.toLowerCase();
  const hasMwInRaw = /(?:^|[\s\d(])mw\b/i.test(rawText);
  if (/(?:^|[\s\d(])gw\b(?!h)/i.test(combined) && !hasMwInRaw) {
    return val * 1000;
  }
  if (/(?:^|[\s\d(])kw\b(?!h)/i.test(combined) && !hasMwInRaw) {
    return val / 1000;
  }
  return val;
}

function normalizeGenerationToGwh(val: number, label: string, rawText: string): number {
  const combined = `${label} ${rawText}`.toLowerCase();
  const hasGwhInRaw = /(?:^|[\s\d(])gwh\b/i.test(rawText);
  if (/(?:^|[\s\d(])twh\b/i.test(combined) && !hasGwhInRaw) {
    return val * 1000;
  }
  if (/(?:^|[\s\d(])mwh\b/i.test(combined) && !hasGwhInRaw) {
    return val / 1000;
  }
  // RT185-04: Support kWh -> GWh (/ 1e6)!
  if (/(?:^|[\s\d(])kwh\b/i.test(combined) && !hasGwhInRaw) {
    return val / 1e6;
  }
  return val;
}

function normalizeUnitCapexToPerKw(val: number, label: string, rawText: string): number {
  const combined = `${label} ${rawText}`.toLowerCase();
  const hasKwUnit = /\/\s*kw\b|\bper\s+kw\b/i.test(combined);
  const hasMwUnit = /\/\s*mw\b|\bper\s+mw\b/i.test(combined);
  // RT185-03: Check if rawText ALREADY had an inline M/MM/K suffix scaled by parseFinancialNumber (e.g. "$4.2M/MW" -> val=4_200_000)!
  const rawAlreadyScaledSuffix = /\d(?:\.\d+)?\s*(?:mm?|bn?|k)\s*(?:\/\s*(?:mw|kw)|\bper\s+(?:mw|kw)|$)/i.test(rawText);
  if (rawAlreadyScaledSuffix) {
    return hasMwUnit && !hasKwUnit ? val / 1000 : val;
  }
  // Label says ($M/MW) with plain numeric 4.2 -> 4.2 * 1000 = $4,200/kW!
  if (/(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt)?[$€£¥₹₩]|usd|eur|gbp|dkk|nok|sek|twd|jpy|krw|cad|aud|chf|cny|inr)?\s*mm?\s*\/\s*mw\b/i.test(label) && !hasKwUnit) {
    return val * 1000;
  }
  // Explicit $/MW without M: always divide by 1000 ($4,200,000/MW -> $4,200/kW; $4,200/MW -> $4.20/kW)!
  if (hasMwUnit && !hasKwUnit) {
    return val / 1000;
  }
  return val;
}

function normalizeStrikeToPerMwh(val: number, label: string, rawText: string): number {
  const combined = `${label} ${rawText}`.toLowerCase();
  // RT185-04: Anchor leading boundary so "cap/kWh" NEVER matches "p/kWh"!
  if (/(?:^|[\s\d(])(?:cents?|pence|[cp¢])\s*\/\s*kwh\b/i.test(combined)) {
    return val * 10;
  }
  if (/\/\s*kwh\b|\bper\s+kwh\b/i.test(combined) && !/mwh/i.test(combined)) {
    return val * 1000;
  }
  return val;
}

function normalizeOpexToPerKwYr(val: number, label: string, rawText: string): number {
  const combined = `${label} ${rawText}`.toLowerCase();
  if (/\/\s*mw(?:[\s-]*yr)?\b|\bper\s+mw\b/i.test(combined) && !/\/\s*kw/i.test(combined)) {
    return val / 1000;
  }
  return val;
}

function isSovereignOrRegulatedCfdCounterparty(name: string): boolean {
  // RT185-07: Require full institutional/sovereign CfD or TSO names (never match bare "sovereign", "bpu", "dea", "state grid")!
  return /\b(?:lccc|low\s+carbon\s+contracts?\s+company|nyserda|nj\s*bpu|new\s+jersey\s+bpu|tennet|rvo|netherlands\s+enterprise\s+agency|danish\s+energy\s+agency|edf\s+oa|crown\s+estate|boem|ofto|ofgem|elia\s+(?:transmission|group|system)|50hertz|amprion|energinet|bnetza|national\s+grid\s+eso|neso|taipower|meti|occto|uk\s+government|sovereign\s+(?:cfd|treasury|ministry|guarantor|agency)|ministry\s+of\s+energy|state\s+grid\s+corporation)\b/i.test(
    name,
  );
}

function isInvestmentGradeRating(rating: string | undefined): boolean | undefined {
  if (!rating) return undefined;
  // RT185-07: Strip trailing parenthetical/word outlooks ("BBB- (Negative)", "A- Stable") & classify SD/RD as sub-IG!
  const cleaned = rating
    .replace(/\([^)]*\)/g, " ")
    .replace(/\b(?:stable|negative|positive|developing|watch|creditwatch|outlook|cw[\s-]*neg|cw[\s-]*pos)\b/gi, " ")
    .trim()
    .toUpperCase()
    .replace(/\s+/g, "");
  if (!cleaned || cleaned === "-" || cleaned === "—" || cleaned === "NR" || cleaned === "N/A" || cleaned === "UNRATED") {
    return undefined;
  }
  // Sub-IG check first (includes SD / RD!)
  if (/^(?:SD|RD|D|BB[+-]?|B[+-]?|CCC[+-]?|CC|C|BA[123]|B[123]|CAA[123]?|CA)(?:\/|$)/.test(cleaned)) {
    return false;
  }
  // S&P / Fitch IG: AAA, AA+, AA, AA-, A+, A, A-, BBB+, BBB, BBB-
  if (/^(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?)(?:\/|$)/.test(cleaned)) return true;
  // Moody's IG: Aaa, Aa1..3, A1..3, Baa1..3
  if (/^(?:AAA|AA[123]|A[123]|BAA[123])(?:\/|$)/.test(cleaned)) return true;
  return undefined;
}

function hasExplicitOffshoreWindSignal(corpus: string): boolean {
  const c = corpus.toLowerCase();
  // RT185-12: Require genuine offshore wind / subsea HVDC / OFTO / seabed anchors (never match onshore wind or generic CfD alone)!
  const strongOffshoreAnchor =
    /\b(?:offshore\s+wind(?:\s+farm|\s+project|\s+park|\s+array)?|monopile|jacket\s+foundation|floating\s+(?:offshore|wind|foundations?)|subsea\s+(?:export\s+)?cable|offshore\s+substation|hvdc\s+(?:subsea|converter|interconnector|link|transmission)|ofto\s+(?:transmission|regime|license|regulated)|orec\s+strike|boem\s+(?:lease|wind)|seabed\s+lease|crown\s+estate\s+lease|dogger\s+bank|hornsea|east\s+anglia\s+(?:one|two|three)|vineyard\s+wind|coastal\s+virginia\s+offshore|north\s+sea\s+wind|baltic\s+wind|offshore\s+ppa)\b/i.test(
      c,
    );
  const cfdWithWindAnchor =
    /\b(?:cfd\s+strike(?:\s+price)?|contract\s+for\s+difference)\b/i.test(c) &&
    /\b(?:offshore|north\s+sea|baltic|monopile|seabed|crown\s+estate|subsea|lccc)\b/i.test(c);
  if (!strongOffshoreAnchor && !cfdWithWindAnchor) return false;

  // Reject unrelated asset classes (including onshore wind when no explicit offshore/subsea/HVDC anchor dominates)
  if (/\bonshore\s+wind\b/i.test(c) && !/\boffshore\s+wind\b|\bsubsea\b|\bhvdc\b|\bseabed\b/i.test(c)) {
    return false;
  }
  const nonOffshoreExclusive =
    /\b(?:lng\s+liquefaction|liquefaction\s+trains?|fsru\s+regasification|crude\s+oil\s+pipeline|upstream\s+e&p|shale\s+basin|coal[\s-]+fired|nuclear\s+smr|small\s+modular\s+reactor|pressurized\s+water\s+reactor|lithium\s+brine|copper\s+smelter|solar\s+pv\s+utility|photovoltaic\s+module|telecom\s+tower\s+tenancy|colocation\s+data\s+center|toll\s+road\s+concession|aircraft\s+engine\s+lease)\b/i.test(
      c,
    );
  if (nonOffshoreExclusive) return false;

  return true;
}

type MetricKey = keyof ExtractedOffshoreWindData["metrics"];

function classifyMetricRow(label: string): MetricKey | undefined {
  const s = cleanLabel(label).toLowerCase();
  if (!s) return undefined;

  // Exclusions for summary/header/target-only rows
  if (/^(?:total\s+offtakers?|total\s+buyers?|total\s+portfolio|grand\s+total|summary|notes?|assumptions?|covenant\s+minimum|target\s+threshold)$/i.test(s)) {
    return undefined;
  }

  // Turbine count
  if (/\b(?:(?:number\s+of\s+|total\s+)?(?:offshore\s+)?(?:wind\s+)?turbines?|wtg\s+count|turbine\s+count|wtgs?\s+installed|number\s+of\s+wtgs?)\b/.test(s) && !/\b(?:rating|capacity|mw|capex|cost|availability|revenue)\b/.test(s)) {
    return "turbineCount";
  }

  // Unit turbine rating (MW)
  if (/\b(?:(?:unit\s+|per[\s-]+)?(?:wind\s+)?turbine\s+(?:rating|capacity|size)|wtg\s+(?:unit\s+)?(?:rating|capacity|size)|rated\s+capacity\s+per\s+(?:turbine|wtg))\b/.test(s)) {
    return "turbineRatingMw";
  }

  // Total nameplate installed capacity (MW/GW)
  if (/\b(?:(?:total\s+|installed\s+|gross\s+|wind\s+farm\s+|project\s+|hvdc\s+)?(?:nameplate|installed|rated|interconnector)\s+capacity|(?:total\s+)?offshore\s+wind\s+capacity)\b/.test(s) && !/\b(?:factor|utilization|per\s+turbine|per\s+wtg|capex|cost)\b/.test(s)) {
    return "nameplateCapacityMw";
  }

  // P90 Net Capacity Factor (check P90 BEFORE P50!)
  if (/\bp90\b/.test(s) && /\b(?:net\s+)?(?:capacity\s+factor|ncf|load\s+factor)\b/.test(s)) {
    return "p90NetCapacityFactorPct";
  }

  // P50 Net Capacity Factor (or generic Net Capacity Factor)
  if (/\b(?:p50\s+)?(?:net\s+)?(?:capacity\s+factor|ncf|wind\s+load\s+factor)\b/.test(s) && !/\bp90\b|\bp75\b|\bp99\b/.test(s)) {
    return "p50NetCapacityFactorPct";
  }

  // Annual P90 Net Generation (GWh/MWh/TWh) — RT185-09: exclude revenue/price/tariff/share/%!
  if (/\bp90\b/.test(s) && /\b(?:annual\s+)?(?:net\s+)?(?:energy\s+)?(?:generation|production|output|yield|aep)\b/.test(s) && !/\brevenue\b|\bprice\b|\btariff\b|\bshare\b|\b%\b/.test(s)) {
    return "annualP90GenerationGwh";
  }

  // Annual P50 Net Generation (GWh/MWh/TWh)
  if (/\b(?:annual\s+)?(?:p50\s+)?(?:net\s+)?(?:energy\s+)?(?:generation|production|output|yield|aep)\b/.test(s) && !/\bp90\b|\bp75\b|\bp99\b|\brevenue\b|\bprice\b|\btariff\b|\bshare\b|\b%\b/.test(s)) {
    return "annualP50GenerationGwh";
  }

  // Unit Offshore CapEx ($/kW or $/MW)
  if (/\b(?:unit\s+(?:offshore\s+)?capex|(?:offshore\s+)?capex\s*(?:per|\/)\s*(?:kw|mw)|installed\s+cost\s*(?:per|\/)\s*(?:kw|mw)|specific\s+capex)\b/.test(s)) {
    return "unitCapexPerKw";
  }

  // Total Project CapEx
  if (/\b(?:total\s+(?:project\s+|offshore\s+|construction\s+|epc\s+)?capex|total\s+project\s+costs?|total\s+uses(?:\s+of\s+funds)?|total\s+capital\s+expenditure)\b/.test(s) && !/\/\s*(?:kw|mw)|\bper\s+(?:kw|mw)\b/.test(s)) {
    return "totalProjectCapex";
  }

  // CapEx stack components — RT185-12: broaden for Floating Foundations, BoP & Subsea HVDC, Dev/Owner's/IDC!
  if (/\b(?:(?:wtg|turbine)(?:\s*(?:&|and|\+|\/)\s*foundations?)?|(?:monopiles?|jacket|floating)(?:\s*(?:&|and|\+|\/)\s*wtgs?|\s+foundations?)?|foundations?\s*(?:&|and|\+|\/)\s*installation)\s+(?:supply\s*(?:&|and)\s*installation\s+)?(?:capex|costs?)\b/.test(s) && !/\b(?:operating|opex|o&m|maintenance)\b/.test(s)) {
    return "turbineFoundationCapex";
  }
  if (/\b(?:bop|balance\s+of\s+plant|offshore\s+substation|oss|subsea\s+(?:export\s+)?(?:cables?|hvdc)|hvdc\s+(?:converter|interconnector|cables?|transmission)|export\s+transmission)(?:[\s,&+\/]+(?:bop|subsea(?:\s+export)?\s*(?:cables?|hvdc)|oss|hvdc|offshore\s+substation|array\s+cables?|transmission))*\s+(?:capex|costs?)\b/.test(s) && !/\b(?:operating|opex|o&m|maintenance|charge|tariff|fee)\b/.test(s)) {
    return "bopSubseaHvdcCapex";
  }
  if (
    /\b(?:(?:dev(?:elopment)?[\s,&+\/]+)?owner'?s?'?(?:\s+costs?)?(?:[\s,&+\/]+(?:idc|contingency))+(?:\s+(?:capex|costs?))?|(?:dev(?:elopment)?[\s,&+\/]+)?owner'?s?'?\s+costs?(?:[\s,&+\/]+(?:idc|contingency))?|idc\s*(?:&|and|\+|\/)\s*contingency|(?:construction|project|epc|capex)\s+contingency(?:\s*(?:&|and|\+|\/)\s*idc)?|devex\s*(?:&|and|\+|\/)\s*idc)\b/.test(s) &&
    !/\b(?:operating|opex|o&m|maintenance|insurance|tax|litigation|debt\s+service)\b/.test(s)
  ) {
    return "devOwnersIdcCapex";
  }

  // Sources of Funds
  if (/\b(?:total\s+(?:funding\s+)?sources(?:\s+of\s+funds)?|total\s+project\s+funding|total\s+financing\s+sources)\b/.test(s)) {
    return "totalFundingSources";
  }
  if (/\b(?:senior\s+(?:project\s+)?debt|project\s+(?:finance\s+)?debt(?:\s+facility)?|term\s+loan\s+facility|eca[\s-]+backed\s+debt)\b/.test(s) && !/\b(?:service|dscr|llcr|coverage|ratio|rate|margin|spread)\b/.test(s)) {
    return "seniorProjectDebt";
  }
  if (/\b(?:sponsor\s+equity(?:\s+commitment)?|shareholder\s+equity|equity\s+contribution|common\s+equity)\b/.test(s) && !/\b(?:irr|return|multiple|tax\s+equity)\b/.test(s)) {
    return "sponsorEquity";
  }
  if (/\b(?:tax\s+equity(?:\s+investment|\s+proceeds)?|itc\s+transfer\s+proceeds|pre[\s-]+cod\s+(?:revenue|cash)|commissioning\s+cash|government\s+grant)\b/.test(s)) {
    return "taxEquityGrant";
  }

  // CfD Strike Price / Fixed Tariff ($/MWh, £/MWh, €/MWh)
  if (/\b(?:cfd\s+strike(?:\s+price)?|orec\s+strike(?:\s+price)?|offshore\s+ppa\s+(?:strike|price|tariff)|contracted\s+(?:power\s+|cfd\s+)?(?:strike\s+)?price|fixed\s+cfd\s+tariff)\b/.test(s) && !/\b(?:revenue|income|cash|total)\b/.test(s)) {
    return "cfdStrikePricePerMwh";
  }

  // CfD / Long-Term PPA Contracted Share (%)
  if (/\b(?:cfd\s+(?:contracted\s+)?(?:share|coverage)|contracted\s+(?:cfd|ppa|generation|capacity|revenue)\s+(?:share|coverage)|regulated\s+revenue\s+share)\b/.test(s) && !/\b(?:term|tenor|years?|yrs?|walt|revenue\s*\()\b/.test(s)) {
    return "cfdContractedSharePct";
  }

  // Seabed / Crown Estate / BOEM Lease Remaining Term (check BEFORE generic CfD term!)
  if (/\b(?:seabed|crown\s+estate|boem|site|concession)\s+(?:lease\s+)?(?:remaining\s+)?(?:term|tenor|life)\b/.test(s)) {
    return "seabedLeaseRemainingYrs";
  }

  // CfD / PPA / OFTO Remaining Term (years)
  if (/\b(?:(?:cfd|orec|ppa|ofto|regulated\s+revenue)\s+(?:contract\s+|remaining\s+|weighted[\s-]+average\s+)?(?:term|tenor|walt)|(?:weighted[\s-]+(?:average|avg\.?)|wa)\s+(?:remaining\s+)?(?:cfd|ppa)\s+(?:term|tenor))\b/.test(s)) {
    return "cfdRemainingTermYrs";
  }

  // Annual Contracted CfD / Regulated Revenue
  if (/\b(?:annual\s+)?(?:contracted\s+)?(?:cfd|orec|ppa|regulated\s+transmission)\s+(?:power\s+)?revenue\b/.test(s) && !/\b(?:share|mix|%|pct|per\s+mwh)\b/.test(s)) {
    return "annualContractedRevenue";
  }

  // Total Project Revenue (Contracted + Merchant) — RT185-12: accept "Annual Offshore Wind Revenue"
  if (/\b(?:total\s+(?:annual\s+)?(?:project\s+|wind\s+farm\s+|offshore\s+wind\s+|operating\s+)?revenue|annual\s+(?:offshore\s+wind|project|wind\s+farm)\s+revenue|gross\s+power\s+revenue)\b/.test(s) && !/\b(?:share|mix|%|pct)\b/.test(s)) {
    return "totalProjectRevenue";
  }

  // Unit O&M OpEx ($/kW-yr)
  if (/\b(?:unit\s+(?:o&m|opex)|(?:annual\s+)?(?:o&m|opex)\s*(?:per|\/)\s*(?:kw|mw))\b/.test(s)) {
    return "annualOpexPerKwYr";
  }

  // Annual Total O&M / Seabed Lease / OFTO OpEx — RT185-12: accept plain "O&M Expense" / "Operating Expenses"
  if (/\b(?:(?:total\s+)?(?:annual\s+)?(?:o&m|opex)(?:\s+(?:expense|costs?))?|(?:total\s+)?(?:annual\s+)?operating\s+(?:expense|expenses|costs?)|(?:o&m|operating)\s+(?:&|and)\s+(?:seabed|ofto|transmission|insurance)\s+(?:expense|costs?|opex))\b/.test(s) && !/\/\s*(?:kw|mw)|\bper\s+(?:kw|mw)\b|\bmargin\b|\bratio\b|\b%\b/.test(s)) {
    return "annualOmExpense";
  }

  // Project CFADS
  if (/\b(?:(?:annual\s+)?(?:project\s+)?cfads|cash\s+flow\s+available\s+for\s+debt\s+service|p50\s+cfads)\b/.test(s)) {
    return "projectCfads";
  }

  // Annual Debt Service
  if (/\b(?:annual\s+(?:senior\s+)?debt\s+service|total\s+debt\s+service|scheduled\s+debt\s+service)\b/.test(s) && !/\b(?:reserve|dsra|coverage|ratio|dscr)\b/.test(s)) {
    return "annualDebtService";
  }

  // P90 DSCR (check BEFORE P50/generic DSCR!)
  if (/\bp90\b/.test(s) && /\b(?:dscr|debt\s+service\s+coverage)\b/.test(s)) {
    return "p90Dscr";
  }

  // P50 / Project DSCR
  if (/\b(?:(?:p50|project|annual|min(?:imum)?|avg\.?|average)\s+)?(?:dscr|debt\s+service\s+coverage(?:\s+ratio)?)\b/.test(s) && !/\bp90\b|\bcovenant\b|\block[\s-]*up\b|\bdefault\b|\btrigger\b/.test(s)) {
    return "p50Dscr";
  }

  // LLCR
  if (/\b(?:(?:project\s+)?llcr|loan\s+life\s+coverage(?:\s+ratio)?)\b/.test(s) && !/\bcovenant\b|\btrigger\b/.test(s)) {
    return "llcr";
  }

  // Investment-Grade Offtaker Share (%)
  if (/\b(?:investment[\s-]*grade|\big\b)\s+(?:offtaker|buyer|counterparty|cfd)\s+(?:share|mix|coverage)\b/.test(s)) {
    return "igOfftakerSharePct";
  }

  return undefined;
}

const MONEY_KEYS = new Set<MetricKey>([
  "turbineFoundationCapex",
  "bopSubseaHvdcCapex",
  "devOwnersIdcCapex",
  "totalProjectCapex",
  "seniorProjectDebt",
  "sponsorEquity",
  "taxEquityGrant",
  "totalFundingSources",
  "annualContractedRevenue",
  "totalProjectRevenue",
  "annualOmExpense",
  "projectCfads",
  "annualDebtService",
]);

const PCT_KEYS = new Set<MetricKey>([
  "p50NetCapacityFactorPct",
  "p90NetCapacityFactorPct",
  "cfdContractedSharePct",
  "igOfftakerSharePct",
]);

function normalizeMetricValue(key: MetricKey, rawVal: number, label: string, rawText: string): number {
  if (key === "nameplateCapacityMw" || key === "turbineRatingMw") {
    return normalizeCapacityToMw(rawVal, label, rawText);
  }
  if (key === "annualP50GenerationGwh" || key === "annualP90GenerationGwh") {
    return normalizeGenerationToGwh(rawVal, label, rawText);
  }
  if (key === "unitCapexPerKw") {
    return normalizeUnitCapexToPerKw(rawVal, label, rawText);
  }
  if (key === "cfdStrikePricePerMwh") {
    return normalizeStrikeToPerMwh(rawVal, label, rawText);
  }
  if (key === "annualOpexPerKwYr") {
    return normalizeOpexToPerKwYr(rawVal, label, rawText);
  }
  return rawVal;
}

function getCellValue(cell: XlsxCellModel | undefined): unknown {
  if (!cell) return undefined;
  if (cell.rawType === "error") {
    const ev = cell.evaluatedValue ?? cell.cachedValue;
    return typeof ev === "string" && EXCEL_ERROR_RE.test(ev.trim()) ? ev.trim() : "#VALUE!";
  }
  if (typeof cell.evaluatedValue === "string" && EXCEL_ERROR_RE.test(cell.evaluatedValue.trim())) {
    return cell.evaluatedValue.trim();
  }
  if (typeof cell.cachedValue === "string" && EXCEL_ERROR_RE.test(cell.cachedValue.trim())) {
    return cell.cachedValue.trim();
  }
  if (cell.evaluatedValue !== undefined && cell.evaluatedValue !== null && cell.evaluatedValue !== "") {
    return cell.evaluatedValue;
  }
  return cell.cachedValue;
}

function parseOfftakerScheduleSheet(
  sheet: XlsxSheetModel,
  bannerScale: number,
): { rows: OffshoreWindOfftakerRow[]; startRow: number; endRow: number } {
  const rows: OffshoreWindOfftakerRow[] = [];
  const maxR = Math.min(sheet.rowCount, 120);
  const maxC = Math.min(sheet.colCount, 14);

  let headerRow = -1;
  let buyerCol = -1;
  let groupCol = -1;
  let ratingCol = -1;
  let mwCol = -1;
  let mwHeaderText = "";
  let revCol = -1;
  let revHeaderText = "";
  let shareCol = -1;
  let termCol = -1;

  for (let r = 0; r < Math.min(maxR, 30); r++) {
    let bCol = -1;
    let gCol = -1;
    let rtCol = -1;
    let mCol = -1;
    let mTxt = "";
    let rvCol = -1;
    let rvTxt = "";
    let sCol = -1;
    let tCol = -1;
    for (let c = 0; c < maxC; c++) {
      const cell = sheet.cells.get(`${colLetter(c)}${r + 1}`);
      const cv = getCellValue(cell);
      const txt = typeof cv === "string" ? cleanLabel(cv) : "";
      const l = txt.toLowerCase();
      if (!l) continue;
      if (bCol < 0 && /\b(?:offtaker|counterparty|cfd\s+entity|power\s+buyer|buyer|customer|utility|corporate\s+buyer)\b/.test(l) && !/\bgroup\b/.test(l)) {
        bCol = c;
      } else if (gCol < 0 && /\b(?:buyer\s+group|parent|sponsor|group)\b/.test(l)) {
        gCol = c;
      } else if (rtCol < 0 && /\b(?:credit\s+rating|rating|s&p|moody|fitch)\b/.test(l)) {
        rtCol = c;
      } else if (mCol < 0 && /\b(?:allocated|contracted|capacity|volume)\b/.test(l) && /\b(?:mw|gw|kw)\b/.test(l)) {
        mCol = c;
        mTxt = txt;
      } else if (rvCol < 0 && /\b(?:annual\s+)?(?:cfd\s+|ppa\s+|contracted\s+)?revenue\b/.test(l)) {
        rvCol = c;
        rvTxt = txt;
      } else if (sCol < 0 && /\b(?:share|allocation|weight|%)\b/.test(l)) {
        sCol = c;
      } else if (tCol < 0 && /\b(?:term|tenor|walt|yrs?|years?)\b/.test(l)) {
        tCol = c;
      }
    }
    if (bCol >= 0 && (mCol >= 0 || rvCol >= 0 || sCol >= 0)) {
      headerRow = r;
      buyerCol = bCol;
      groupCol = gCol;
      ratingCol = rtCol;
      mwCol = mCol;
      mwHeaderText = mTxt;
      revCol = rvCol;
      revHeaderText = rvTxt;
      shareCol = sCol;
      termCol = tCol;
      break;
    }
  }
  if (headerRow < 0) return { rows, startRow: -1, endRow: -1 };

  const revScale = detectRowMonetaryScale(revHeaderText, bannerScale);
  let endRow = headerRow;

  for (let r = headerRow + 1; r < maxR; r++) {
    const buyerAddr = `${colLetter(buyerCol)}${r + 1}`;
    const buyerVal = getCellValue(sheet.cells.get(buyerAddr));
    if (typeof buyerVal !== "string") {
      if (rows.length > 0) break;
      continue;
    }
    const buyer = cleanLabel(buyerVal);
    if (!buyer) {
      if (rows.length > 0) break;
      continue;
    }
    // RT185-05: BREAK (not continue!) on Total/Subtotal/Grand Total rows so trailing sensitivity/note rows are never ingested!
    if (/^(?:total|combined\s+total|subtotal|grand\s+total|sum|portfolio\s+total|weighted\s+average|average|memo|notes?)\b/i.test(buyer)) {
      endRow = r;
      break;
    }

    const refs: OffshoreWindCellRef[] = [{ sheet: sheet.name, address: buyerAddr, label: buyer }];
    const readCol = (c: number) => {
      if (c < 0) return undefined;
      const addr = `${colLetter(c)}${r + 1}`;
      const cell = sheet.cells.get(addr);
      if (!cell) return undefined;
      const v = getCellValue(cell);
      if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR" || (typeof v === "string" && EXCEL_ERROR_RE.test(v))) {
        return undefined;
      }
      return { addr, v };
    };

    const gCell = readCol(groupCol);
    const rtCell = readCol(ratingCol);
    const mCell = readCol(mwCol);
    const rvCell = readCol(revCol);
    const sCell = readCol(shareCol);
    const tCell = readCol(termCol);

    const buyerGroup = typeof gCell?.v === "string" && cleanLabel(gCell.v) ? cleanLabel(gCell.v) : buyer;
    const creditRating = typeof rtCell?.v === "string" && cleanLabel(rtCell.v) ? cleanLabel(rtCell.v) : undefined;
    const isSov = isSovereignOrRegulatedCfdCounterparty(`${buyer} ${buyerGroup}`);
    const parsedIg = isInvestmentGradeRating(creditRating);
    const isInvestmentGrade = parsedIg !== undefined ? parsedIg : isSov ? true : undefined;

    let allocatedMw: number | undefined;
    if (mCell?.v !== undefined) {
      const n = parseRawNumeric(mCell.v);
      if (n !== undefined) {
        allocatedMw = normalizeCapacityToMw(n, mwHeaderText, String(mCell.v));
        refs.push({ sheet: sheet.name, address: mCell.addr, label: `${buyer} MW` });
      }
    }

    let annualRevenue: number | undefined;
    if (rvCell?.v !== undefined) {
      const n = parseRawNumeric(rvCell.v, { isMoney: true, moneyScale: revScale });
      if (n !== undefined) {
        annualRevenue = n;
        refs.push({ sheet: sheet.name, address: rvCell.addr, label: `${buyer} Rev` });
      }
    }

    let allocationSharePct: number | undefined;
    if (sCell?.v !== undefined) {
      const n = parseRawNumeric(sCell.v, { isPercent: true });
      if (n !== undefined) {
        allocationSharePct = n;
        refs.push({ sheet: sheet.name, address: sCell.addr, label: `${buyer} Share` });
      }
    }

    let remainingTermYrs: number | undefined;
    if (tCell?.v !== undefined) {
      const n = parseRawNumeric(tCell.v);
      if (n !== undefined) {
        remainingTermYrs = n;
        refs.push({ sheet: sheet.name, address: tCell.addr, label: `${buyer} Term` });
      }
    }

    if (allocatedMw === undefined && annualRevenue === undefined && allocationSharePct === undefined) {
      if (rows.length > 0) break;
      continue;
    }

    endRow = r;
    rows.push({
      buyer,
      buyerGroup,
      creditRating,
      isSovereignOrRegulated: isSov,
      isInvestmentGrade,
      allocatedMw,
      annualRevenue,
      allocationSharePct,
      remainingTermYrs,
      refs,
    });
  }

  return { rows, startRow: headerRow, endRow };
}

function parseWorkbookOffshoreWind(wb: XlsxWorkbookModel, currencyOverride?: string): ExtractedOffshoreWindData {
  let corpus = `${wb.fileName} `;
  let detectedCcy: string | undefined;
  let detectedPeriod: string | undefined;
  const formulaErrors: OffshoreWindCellRef[] = [];
  const metrics: ExtractedOffshoreWindData["metrics"] = {};
  const offtakers: OffshoreWindOfftakerRow[] = [];
  const warnings: string[] = [];

  for (const sheet of wb.sheets) {
    corpus += ` ${sheet.name} `;
    const maxR = Math.min(sheet.rowCount, 150);
    const maxC = Math.min(sheet.colCount, 16);
    for (let r = 0; r < maxR; r++) {
      for (let c = 0; c < maxC; c++) {
        const cell = sheet.cells.get(`${colLetter(c)}${r + 1}`);
        if (!cell) continue;
        const v = getCellValue(cell);
        if (typeof v === "string") {
          corpus += ` ${v}`;
          if (!detectedCcy) detectedCcy = detectCurrency(v);
          if (!detectedPeriod) detectedPeriod = detectPeriodLabel(v);
        }
      }
    }
  }

  const hasDomainAnchor = hasExplicitOffshoreWindSignal(corpus);
  if (!hasDomainAnchor) {
    return {
      sourceName: wb.fileName,
      sourceKind: "XLSX",
      currency: (currencyOverride ?? detectedCcy ?? "USD").toUpperCase(),
      periodLabel: detectedPeriod ?? "FY",
      hasDomainAnchor: false,
      formulaErrors: [],
      metrics: {},
      offtakers: [],
      warnings: [
        "No explicit offshore-wind, HVDC subsea-interconnector, or OFTO regulated-transmission anchor detected in workbook.",
      ],
    };
  }

  // Score sheets so primary offshore wind model sheet is parsed first
  const rankedSheets = [...wb.sheets].sort((a, b) => {
    const score = (n: string) => {
      const l = n.toLowerCase();
      if (/offshore|wind|hvdc|ofto|cfd/.test(l) && !/buyer|offtaker|counterpart/.test(l)) return 3;
      if (/model|summary|project|finance/.test(l)) return 2;
      return 1;
    };
    return score(b.name) - score(a.name);
  });

  for (const sheet of rankedSheets) {
    const bannerScale = detectSheetBannerScale(sheet);
    const maxR = Math.min(sheet.rowCount, 150);
    const maxC = Math.min(sheet.colCount, 16);

    // RT185-05: Always scan ALL cells (including offtaker tabs & single-sheet models!) for formula/EVAL_ERROR errors!
    for (let r = 0; r < maxR; r++) {
      for (let c = 0; c < maxC; c++) {
        const addr = `${colLetter(c)}${r + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const v = getCellValue(cell);
        const isFormulaErr =
          cell.rawType === "error" ||
          cell.staleCheckStatus === "EVAL_ERROR" ||
          (typeof v === "string" && EXCEL_ERROR_RE.test(v));
        if (isFormulaErr) {
          const rowLabelVal = getCellValue(sheet.cells.get(`A${r + 1}`));
          const lbl = typeof rowLabelVal === "string" ? cleanLabel(rowLabelVal) : addr;
          const errTag = typeof v === "string" && EXCEL_ERROR_RE.test(v) ? v : "EVAL_ERROR";
          formulaErrors.push({ sheet: sheet.name, address: addr, label: `${lbl} (${errTag})` });
        }
      }
    }

    // Check if this sheet contains an Offtaker / CfD Counterparty schedule (do NOT skip remaining rows on single-sheet models!)
    const parsedSchedule = parseOfftakerScheduleSheet(sheet, bannerScale);
    let skipStart = -1;
    let skipEnd = -1;
    if (parsedSchedule.rows.length > 0 && offtakers.length === 0) {
      offtakers.push(...parsedSchedule.rows);
      skipStart = parsedSchedule.startRow;
      skipEnd = parsedSchedule.endRow;
    }

    // Extract row metrics (skipping only the embedded offtaker table row range if present on the same sheet)
    for (let r = 0; r < maxR; r++) {
      if (skipStart >= 0 && r >= skipStart && r <= skipEnd) continue;
      let labelCol = -1;
      let labelText = "";
      for (let c = 0; c < Math.min(maxC, 4); c++) {
        const v = getCellValue(sheet.cells.get(`${colLetter(c)}${r + 1}`));
        if (typeof v === "string" && cleanLabel(v).length >= 3 && !EXCEL_ERROR_RE.test(v.trim())) {
          labelCol = c;
          labelText = cleanLabel(v);
          break;
        }
      }
      if (labelCol < 0) continue;
      const key = classifyMetricRow(labelText);
      if (!key || metrics[key]) continue;

      const isMoney = MONEY_KEYS.has(key);
      const isPercent = PCT_KEYS.has(key);
      const rowScale = isMoney ? detectRowMonetaryScale(labelText, bannerScale) : 1;

      // RT185-12: Pick the FIRST valid numeric value on the row so trailing Benchmark / Covenant / Target columns NEVER overwrite Actual!
      let chosen: MetricPoint | undefined;
      for (let c = labelCol + 1; c < maxC; c++) {
        const addr = `${colLetter(c)}${r + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const v = getCellValue(cell);
        if (v === undefined || v === null || v === "") continue;
        if (typeof v === "string" && EXCEL_ERROR_RE.test(v.trim())) continue;

        const parsed = parseRawNumeric(v, { isPercent, isMoney, moneyScale: rowScale });
        if (parsed === undefined) continue;
        const normalized = normalizeMetricValue(key, parsed, labelText, String(v));
        chosen = {
          value: normalized,
          ref: { sheet: sheet.name, address: addr, label: labelText },
          label: labelText,
        };
        break;
      }

      if (chosen) {
        metrics[key] = chosen;
      }
    }
  }

  return {
    sourceName: wb.fileName,
    sourceKind: "XLSX",
    currency: (currencyOverride ?? detectedCcy ?? "USD").toUpperCase(),
    periodLabel: detectedPeriod ?? "FY",
    hasDomainAnchor: true,
    formulaErrors,
    metrics,
    offtakers,
    warnings,
  };
}

function parsePdfOffshoreWind(pdf: PdfExtractionResult, currencyOverride?: string): ExtractedOffshoreWindData {
  const fullTextParts: string[] = [pdf.fileName];
  for (const t of pdf.tables) {
    if (t.title) fullTextParts.push(t.title);
    if (t.bannerText) fullTextParts.push(t.bannerText);
    fullTextParts.push(t.headers.join(" "));
    for (const r of t.rows) {
      fullTextParts.push(r.label);
      for (const c of r.cells) fullTextParts.push(c.rawText);
    }
  }
  for (const nc of pdf.narrativeClaims) {
    fullTextParts.push(`${nc.label} ${nc.rawText} ${nc.contextSnippet}`);
  }
  const corpus = fullTextParts.join("\n");
  const detectedCcy = detectCurrency(corpus);
  const detectedPeriod = detectPeriodLabel(corpus);

  if (!hasExplicitOffshoreWindSignal(corpus)) {
    return {
      sourceName: pdf.fileName,
      sourceKind: "PDF",
      currency: (currencyOverride ?? detectedCcy ?? "USD").toUpperCase(),
      periodLabel: detectedPeriod ?? "FY",
      hasDomainAnchor: false,
      formulaErrors: [],
      metrics: {},
      offtakers: [],
      warnings: [
        "No explicit offshore-wind, HVDC subsea-interconnector, or OFTO regulated-transmission anchor detected in PDF.",
      ],
    };
  }

  const metrics: ExtractedOffshoreWindData["metrics"] = {};
  const offtakers: OffshoreWindOfftakerRow[] = [];
  const warnings: string[] = [];

  // 1. Parse structured PDF tables (RT185-08: respect explicit tbl.bannerScale & parse PDF offtaker tables!)
  for (const tbl of pdf.tables) {
    // Respect tbl.bannerScale directly (1n override from Web UI stays 1n; do not re-inflate full-dollar tables!)
    const bannerScale = Number(tbl.bannerScale > 0n ? tbl.bannerScale : 1n);

    // Check if this PDF table is an Offtaker / CfD Counterparty schedule
    const firstHdr = (tbl.headers[0] ?? "").toLowerCase();
    const otherHdrs = tbl.headers.slice(1).map((h) => h.toLowerCase());
    if (
      offtakers.length === 0 &&
      /\b(?:offtaker|counterparty|cfd\s+entity|power\s+buyer|buyer)\b/.test(firstHdr) &&
      otherHdrs.some((h) => /\b(?:mw|gw|kw|revenue|share|allocation)\b|%/.test(h))
    ) {
      for (const row of tbl.rows) {
        const buyer = cleanLabel(row.label);
        if (!buyer || /^(?:total|combined\s+total|subtotal|grand\s+total|sum)\b/i.test(buyer)) break;
        const isSov = isSovereignOrRegulatedCfdCounterparty(buyer);
        let allocatedMw: number | undefined;
        let annualRevenue: number | undefined;
        let allocationSharePct: number | undefined;
        let remainingTermYrs: number | undefined;
        for (const cell of row.cells) {
          const ch = (cell.colHeader ?? "").toLowerCase();
          if (/\b(?:mw|gw|kw)\b/.test(ch) && allocatedMw === undefined) {
            const n = parseRawNumeric(cell.rawText);
            if (n !== undefined) allocatedMw = normalizeCapacityToMw(n, ch, cell.rawText);
          } else if (/\brevenue\b/.test(ch) && annualRevenue === undefined) {
            const n = parseRawNumeric(cell.rawText, { isMoney: true, moneyScale: detectRowMonetaryScale(ch, bannerScale) });
            if (n !== undefined) annualRevenue = n;
          } else if ((/\b(?:share|allocation|weight)\b/.test(ch) || ch.includes("%")) && allocationSharePct === undefined) {
            const n = parseRawNumeric(cell.rawText, { isPercent: true });
            if (n !== undefined) allocationSharePct = n;
          } else if (/\b(?:term|tenor|yrs?|years?)\b/.test(ch) && remainingTermYrs === undefined) {
            const n = parseRawNumeric(cell.rawText);
            if (n !== undefined) remainingTermYrs = n;
          }
        }
        if (allocatedMw !== undefined || annualRevenue !== undefined || allocationSharePct !== undefined) {
          offtakers.push({
            buyer,
            buyerGroup: buyer,
            isSovereignOrRegulated: isSov,
            isInvestmentGrade: isSov ? true : undefined,
            allocatedMw,
            annualRevenue,
            allocationSharePct,
            remainingTermYrs,
            refs: [{ sheet: `PDF p.${tbl.page}`, address: `R${row.rowIndex + 1}`, label: buyer }],
          });
        }
      }
      continue;
    }

    for (const row of tbl.rows) {
      const label = cleanLabel(row.label);
      const key = classifyMetricRow(label);
      if (!key || metrics[key]) continue;
      const isMoney = MONEY_KEYS.has(key);
      const isPercent = PCT_KEYS.has(key);
      const rowScale = isMoney ? detectRowMonetaryScale(label, bannerScale) : 1;
      for (const cell of row.cells) {
        const raw = cell.rawText ?? "";
        const parsed = parseRawNumeric(raw, { isPercent, isMoney, moneyScale: rowScale });
        if (parsed !== undefined) {
          metrics[key] = {
            value: normalizeMetricValue(key, parsed, label, raw),
            ref: { sheet: `PDF p.${tbl.page}`, address: `R${row.rowIndex + 1}`, label },
            label,
          };
          break;
        }
      }
    }
  }

  // 2. Parse narrative claims extracted from PDF (RT185-08: never inflate full-dollar 7+-digit narrative amounts!)
  const globalBannerScale = detectBannerScaleFromText(corpus);

  for (const nc of pdf.narrativeClaims) {
    const label = cleanLabel(nc.label);
    const key = classifyMetricRow(label);
    if (!key || metrics[key]) continue;
    const isMoney = MONEY_KEYS.has(key);
    const isPercent = PCT_KEYS.has(key);
    const hasInlineSuffix = /\d(?:\.\d+)?\s*(?:t|bn?|mm?|k)\b/i.test(nc.rawText);
    const digitsOnly = nc.rawText.replace(/[^0-9]/g, "");
    const looksFullDollar = !hasInlineSuffix && digitsOnly.length >= 7 && nc.rawText.includes(",");
    const claimBannerScale = hasInlineSuffix || looksFullDollar ? 1 : detectBannerScaleFromText(nc.contextSnippet) || globalBannerScale;
    const rowScale = isMoney ? detectRowMonetaryScale(label, claimBannerScale) : 1;
    const parsed = parseRawNumeric(nc.rawText, { isPercent, isMoney, moneyScale: rowScale });
    if (parsed !== undefined) {
      metrics[key] = {
        value: normalizeMetricValue(key, parsed, label, nc.rawText),
        ref: { sheet: `PDF p.${nc.page}`, address: nc.id, label },
        label,
      };
    }
  }

  return {
    sourceName: pdf.fileName,
    sourceKind: "PDF",
    currency: (currencyOverride ?? detectedCcy ?? "USD").toUpperCase(),
    periodLabel: detectedPeriod ?? "FY",
    hasDomainAnchor: true,
    formulaErrors: [],
    metrics,
    offtakers,
    warnings,
  };
}

function scoreToGrade(score: number): OffshoreWindMetrics["offshoreGrade"] {
  if (score >= 95) return "A+";
  if (score >= 85) return "A";
  if (score >= 75) return "B";
  if (score >= 65) return "C";
  if (score >= 50) return "D";
  return "F";
}

export function runOffshoreWindAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  options: OffshoreWindAuditOptions = {},
): OffshoreWindAuditReport {
  const isPdf = "tables" in source;
  const extracted = isPdf
    ? parsePdfOffshoreWind(source, options.currency)
    : parseWorkbookOffshoreWind(source, options.currency);

  const ccy = extracted.currency;
  const minP50CfPct = options.minP50CfPct ?? 42.0;
  const maxCapexPerKw = options.maxCapexPerKw ?? 4500;
  const explicitMaxCapexPerKw = options.maxCapexPerKw !== undefined;
  const minCfdSharePct = options.minCfdSharePct ?? 75.0;
  const minCfdTermYrs = options.minCfdTermYrs ?? 15.0;
  const minLeaseTermYrs = options.minLeaseTermYrs ?? 25.0;
  const minIgOfftakerPct = options.minIgOfftakerPct ?? 75.0;
  const minP50Dscr = options.minP50Dscr ?? 1.35;
  const minP90Dscr = options.minP90Dscr ?? 1.15;
  const minLlcr = options.minLlcr ?? 1.40;
  const maxSingleBuyerPct = options.maxSingleBuyerPct ?? 40.0;
  const mat = options.materiality ?? 10_000; // $0.01M default

  if (!extracted.hasDomainAnchor) {
    return {
      engineVersion: CROSSFOOT_VERSION,
      sourceName: extracted.sourceName,
      sourceKind: extracted.sourceKind,
      currency: ccy,
      periodLabel: extracted.periodLabel,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { offshoreScore: 0, offshoreGrade: "F" },
      offtakers: [],
      checks: [],
      warnings: extracted.warnings,
    };
  }

  const m = extracted.metrics;
  const checks: OffshoreWindCheck[] = [];
  const warnings = [...extracted.warnings];
  let hardCap40 = false;

  const refList = (...pts: Array<MetricPoint | undefined>): OffshoreWindCellRef[] =>
    pts.flatMap((p) => (p?.ref ? [p.ref] : []));

  // 0. Formula Error Gate (OW-ERR)
  if (extracted.formulaErrors.length > 0) {
    hardCap40 = true;
    checks.push({
      id: "OW-ERR",
      category: "Formula & Integrity Gate",
      title: "Zero Spreadsheet Formula Errors in Offshore Wind Model",
      status: "FAIL",
      expected: "0 errors",
      actual: `${extracted.formulaErrors.length} error(s)`,
      delta: `+${extracted.formulaErrors.length}`,
      detail: `Detected ${extracted.formulaErrors.length} formula error(s): ${extracted.formulaErrors.slice(0, 4).map((e) => `${e.sheet}!${e.address}`).join(", ")}.`,
      refs: extracted.formulaErrors.slice(0, 8),
    });
  }

  // 0B. Negative Physical / Coverage Gate (OW-NEG) — RT185-09: include P90 GWh, O&M, CapEx/funding parts, unit CapEx, shares & offtaker cells!
  const exactMode = options.materiality === 0;
  const moneyTol = (base: number, relPct: number): number =>
    exactMode ? 1e-6 : Math.max(mat, Math.abs(base) * relPct);

  const negItems: Array<{ name: string; value: number; ref?: OffshoreWindCellRef }> = [];
  const nonNegKeys: Array<[MetricKey, string]> = [
    ["turbineCount", "Turbine Count"],
    ["turbineRatingMw", "Unit Turbine Rating (MW)"],
    ["nameplateCapacityMw", "Nameplate Capacity (MW)"],
    ["p50NetCapacityFactorPct", "P50 Net Capacity Factor (%)"],
    ["p90NetCapacityFactorPct", "P90 Net Capacity Factor (%)"],
    ["annualP50GenerationGwh", "Annual P50 Generation (GWh)"],
    ["annualP90GenerationGwh", "Annual P90 Generation (GWh)"],
    ["turbineFoundationCapex", "WTG & Foundations CapEx"],
    ["bopSubseaHvdcCapex", "BoP / OSS / Subsea HVDC CapEx"],
    ["devOwnersIdcCapex", "Dev / Owner's / IDC CapEx"],
    ["totalProjectCapex", "Total Project CapEx"],
    ["unitCapexPerKw", "Unit Offshore CapEx ($/kW)"],
    ["seniorProjectDebt", "Senior Project Debt"],
    ["sponsorEquity", "Sponsor Equity"],
    ["taxEquityGrant", "Tax Equity / Grant"],
    ["totalFundingSources", "Total Funding Sources"],
    ["cfdContractedSharePct", "CfD Contracted Share (%)"],
    ["igOfftakerSharePct", "IG Offtaker Share (%)"],
    ["annualContractedRevenue", "Annual Contracted Revenue"],
    ["totalProjectRevenue", "Total Project Revenue"],
    ["annualOmExpense", "Annual O&M Expense"],
    ["projectCfads", "Project CFADS"],
    ["annualDebtService", "Annual Debt Service"],
    ["p50Dscr", "P50 DSCR"],
    ["p90Dscr", "P90 DSCR"],
    ["llcr", "LLCR"],
  ];
  for (const [k, label] of nonNegKeys) {
    const pt = m[k];
    if (pt && pt.value < 0) negItems.push({ name: label, value: pt.value, ref: pt.ref });
  }
  for (const row of extracted.offtakers) {
    if (row.allocatedMw !== undefined && row.allocatedMw < 0) {
      negItems.push({ name: `${row.buyer} Allocated MW`, value: row.allocatedMw, ref: row.refs[0] });
    }
    if (row.annualRevenue !== undefined && row.annualRevenue < 0) {
      negItems.push({ name: `${row.buyer} Annual Revenue`, value: row.annualRevenue, ref: row.refs[0] });
    }
    if (row.allocationSharePct !== undefined && row.allocationSharePct < 0) {
      negItems.push({ name: `${row.buyer} Allocation Share`, value: row.allocationSharePct, ref: row.refs[0] });
    }
  }
  if (negItems.length > 0) {
    hardCap40 = true;
    checks.push({
      id: "OW-NEG",
      category: "Formula & Integrity Gate",
      title: "Non-Negative Offshore Capacity, CapEx, OpEx, CFADS, Offtakers & Coverage Ratios",
      status: "FAIL",
      expected: ">= 0",
      actual: negItems.map((x) => `${x.name}: ${x.value}`).join("; "),
      detail: `Negative physical capacity, capital stack, OpEx, offtaker allocation, cash flow, or coverage ratio detected (${negItems.map((x) => x.name).join(", ")}).`,
      refs: negItems.flatMap((x) => (x.ref ? [x.ref] : [])),
    });
  }

  // 1. Capacity & Energy Yield (OW-01A, OW-01B, OW-01C)
  const nameplateMw =
    m.nameplateCapacityMw?.value ??
    (m.turbineCount && m.turbineRatingMw ? m.turbineCount.value * m.turbineRatingMw.value : undefined);

  if (m.turbineCount && m.turbineRatingMw && m.nameplateCapacityMw) {
    const expectedMw = m.turbineCount.value * m.turbineRatingMw.value;
    const actualMw = m.nameplateCapacityMw.value;
    const diff = Math.abs(actualMw - expectedMw);
    const tol = Math.max(1.0, Math.abs(expectedMw) * 0.005);
    const ok = diff <= tol;
    checks.push({
      id: "OW-01A",
      category: "Wind Farm Capacity & Energy Yield",
      title: "Installed Nameplate Capacity (MW) = WTG Count × Unit Turbine Rating (MW)",
      status: ok ? "PASS" : "FAIL",
      expected: `${expectedMw.toFixed(1)} MW`,
      actual: `${actualMw.toFixed(1)} MW`,
      delta: ok ? "0.0 MW" : `${(actualMw - expectedMw >= 0 ? "+" : "")}${(actualMw - expectedMw).toFixed(1)} MW`,
      detail: ok
        ? `${m.turbineCount.value} WTGs × ${m.turbineRatingMw.value.toFixed(1)} MW reconciles to ${actualMw.toFixed(1)} MW.`
        : `Nameplate capacity ${actualMw.toFixed(1)} MW breaks WTG Count × Rating (${expectedMw.toFixed(1)} MW).`,
      refs: refList(m.nameplateCapacityMw, m.turbineCount, m.turbineRatingMw),
    });
  }

  if (nameplateMw !== undefined && nameplateMw > 0 && m.p50NetCapacityFactorPct && m.annualP50GenerationGwh) {
    const expectedGwh = nameplateMw * 8.76 * (m.p50NetCapacityFactorPct.value / 100);
    const actualGwh = m.annualP50GenerationGwh.value;
    const diff = Math.abs(actualGwh - expectedGwh);
    const tol = Math.max(5.0, Math.abs(expectedGwh) * 0.01);
    const ok = diff <= tol;
    checks.push({
      id: "OW-01B",
      category: "Wind Farm Capacity & Energy Yield",
      title: "Annual P50 Net Generation (GWh) = Nameplate MW × 8.760 hrs/yr × P50 NCF (%)",
      status: ok ? "PASS" : "FAIL",
      expected: `${expectedGwh.toFixed(1)} GWh`,
      actual: `${actualGwh.toFixed(1)} GWh`,
      delta: ok ? "0.0 GWh" : `${actualGwh - expectedGwh >= 0 ? "+" : ""}${(actualGwh - expectedGwh).toFixed(1)} GWh`,
      detail: ok
        ? `P50 annual net energy yield (${actualGwh.toFixed(1)} GWh) reconciles to ${nameplateMw.toFixed(0)} MW × 8.760 × ${m.p50NetCapacityFactorPct.value.toFixed(1)}%.`
        : `Reported P50 generation ${actualGwh.toFixed(1)} GWh diverges from nameplate × 8.760 × P50 NCF (${expectedGwh.toFixed(1)} GWh).`,
      refs: refList(m.annualP50GenerationGwh, m.nameplateCapacityMw, m.p50NetCapacityFactorPct),
    });
  }

  if (m.p50NetCapacityFactorPct) {
    const cf = m.p50NetCapacityFactorPct.value;
    const distress = Math.max(20, minP50CfPct - 8.0);
    const status: OffshoreWindCheckStatus =
      cf > 75 || cf < distress ? "FAIL" : cf < minP50CfPct ? "WATCH" : "PASS";
    checks.push({
      id: "OW-01C",
      category: "Wind Farm Capacity & Energy Yield",
      title: `P50 Net Capacity Factor (>= ${minP50CfPct.toFixed(1)}% / Wake & Wind-Resource Distress < ${distress.toFixed(1)}%)`,
      status,
      expected: `>= ${minP50CfPct.toFixed(1)}%`,
      actual: `${cf.toFixed(1)}%`,
      detail:
        cf > 75
          ? `Reported P50 Net Capacity Factor (${cf.toFixed(1)}%) exceeds physical offshore wind Betz/wake ceiling (75%).`
          : status === "PASS"
            ? `P50 Net Capacity Factor of ${cf.toFixed(1)}% meets institutional offshore wind resource standard (>= ${minP50CfPct.toFixed(1)}%).`
            : `P50 Net Capacity Factor of ${cf.toFixed(1)}% falls below institutional benchmark (${minP50CfPct.toFixed(1)}%).`,
      refs: refList(m.p50NetCapacityFactorPct),
    });
  }

  if (m.p50NetCapacityFactorPct && m.p90NetCapacityFactorPct) {
    const p50 = m.p50NetCapacityFactorPct.value;
    const p90 = m.p90NetCapacityFactorPct.value;
    const ok = p90 > 0 && p90 <= p50;
    if (!ok) {
      checks.push({
        id: "OW-01D",
        category: "Wind Farm Capacity & Energy Yield",
        title: "P90 Exceedance Net Capacity Factor <= P50 Net Capacity Factor",
        status: "FAIL",
        expected: `<= ${p50.toFixed(1)}%`,
        actual: `${p90.toFixed(1)}%`,
        detail: `P90 exceedance capacity factor (${p90.toFixed(1)}%) cannot exceed P50 median capacity factor (${p50.toFixed(1)}%).`,
        refs: refList(m.p90NetCapacityFactorPct, m.p50NetCapacityFactorPct),
      });
    }
  }

  // RT185-09: OW-01E — Annual P90 Net Generation consistency (<= P50 GWh and ties to MW * 8.76 * P90 NCF when present)
  if (m.annualP90GenerationGwh) {
    const p90Gwh = m.annualP90GenerationGwh.value;
    if (nameplateMw !== undefined && nameplateMw > 0 && m.p90NetCapacityFactorPct) {
      const expectedP90 = nameplateMw * 8.76 * (m.p90NetCapacityFactorPct.value / 100);
      const diff = Math.abs(p90Gwh - expectedP90);
      const tol = exactMode ? 1e-3 : Math.max(5.0, Math.abs(expectedP90) * 0.01);
      const ok = p90Gwh > 0 && diff <= tol && (m.annualP50GenerationGwh === undefined || p90Gwh <= m.annualP50GenerationGwh.value + 1e-3);
      checks.push({
        id: "OW-01E",
        category: "Wind Farm Capacity & Energy Yield",
        title: "Annual P90 Net Generation (GWh) = Nameplate MW × 8.760 × P90 NCF (%) & <= P50",
        status: ok ? "PASS" : "FAIL",
        expected: `${expectedP90.toFixed(1)} GWh`,
        actual: `${p90Gwh.toFixed(1)} GWh`,
        delta: ok ? "0.0 GWh" : `${p90Gwh - expectedP90 >= 0 ? "+" : ""}${(p90Gwh - expectedP90).toFixed(1)} GWh`,
        detail: ok
          ? `P90 annual net energy yield (${p90Gwh.toFixed(1)} GWh) reconciles to Nameplate × 8.760 × P90 NCF.`
          : `Reported P90 generation (${p90Gwh.toFixed(1)} GWh) breaks P90 yield math (${expectedP90.toFixed(1)} GWh) or exceeds P50.`,
        refs: refList(m.annualP90GenerationGwh, m.nameplateCapacityMw, m.p90NetCapacityFactorPct, m.annualP50GenerationGwh),
      });
    } else if (m.annualP50GenerationGwh && (p90Gwh <= 0 || p90Gwh > m.annualP50GenerationGwh.value)) {
      checks.push({
        id: "OW-01E",
        category: "Wind Farm Capacity & Energy Yield",
        title: "Annual P90 Net Generation (GWh) > 0 & <= Annual P50 Net Generation",
        status: "FAIL",
        expected: `<= ${m.annualP50GenerationGwh.value.toFixed(1)} GWh`,
        actual: `${p90Gwh.toFixed(1)} GWh`,
        detail: `P90 generation (${p90Gwh.toFixed(1)} GWh) must be positive and not exceed P50 generation (${m.annualP50GenerationGwh.value.toFixed(1)} GWh).`,
        refs: refList(m.annualP90GenerationGwh, m.annualP50GenerationGwh),
      });
    }
  }

  // 2. CapEx Stack, $/kW Benchmark & Sources/Uses Tie (OW-02A, OW-02B, OW-02C, OW-02D, OW-02E)
  const capexParts = [m.turbineFoundationCapex, m.bopSubseaHvdcCapex, m.devOwnersIdcCapex].filter(
    (x): x is MetricPoint => x !== undefined,
  );
  if (capexParts.length >= 2 && m.totalProjectCapex) {
    const sumCapex = capexParts.reduce((acc, p) => acc + p.value, 0);
    const repCapex = m.totalProjectCapex.value;
    const diff = Math.abs(repCapex - sumCapex);
    const tol = moneyTol(sumCapex, 0.002);
    const ok = diff <= tol;
    checks.push({
      id: "OW-02A",
      category: "Offshore CapEx, $/kW & Funding Stack",
      title: "Offshore CapEx Stack Sum (WTG/Foundations + BoP/OSS/Subsea HVDC + Dev/Owner's/IDC)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(sumCapex, ccy),
      actual: fmtMoney(repCapex, ccy),
      delta: ok ? fmtMoney(0, ccy) : fmtMoney(repCapex - sumCapex, ccy),
      detail: ok
        ? `CapEx components sum exactly to Total Project CapEx (${fmtMoney(repCapex, ccy)}).`
        : `Reported Total Project CapEx (${fmtMoney(repCapex, ccy)}) breaks component sum (${fmtMoney(sumCapex, ccy)}).`,
      refs: refList(m.totalProjectCapex, ...capexParts),
    });
  }

  // Computed or reported unit CapEx ($/kW)
  const derivedUnitCapexPerKw =
    m.totalProjectCapex && nameplateMw && nameplateMw > 0
      ? m.totalProjectCapex.value / (nameplateMw * 1000)
      : undefined;
  const effectiveUnitCapexPerKw = m.unitCapexPerKw?.value ?? derivedUnitCapexPerKw;

  if (m.unitCapexPerKw && derivedUnitCapexPerKw !== undefined) {
    const diff = Math.abs(m.unitCapexPerKw.value - derivedUnitCapexPerKw);
    const tol = Math.max(25, Math.abs(derivedUnitCapexPerKw) * 0.01);
    const ok = diff <= tol;
    checks.push({
      id: "OW-02D",
      category: "Offshore CapEx, $/kW & Funding Stack",
      title: "Unit Offshore CapEx ($/kW) = Total Project CapEx / (Nameplate MW × 1,000)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtUnitRate(derivedUnitCapexPerKw, ccy, "kW"),
      actual: fmtUnitRate(m.unitCapexPerKw.value, ccy, "kW"),
      delta: ok ? "0/kW" : fmtUnitRate(m.unitCapexPerKw.value - derivedUnitCapexPerKw, ccy, "kW"),
      detail: ok
        ? `Reported unit CapEx (${fmtUnitRate(m.unitCapexPerKw.value, ccy, "kW")}) reconciles to Total Project CapEx / Nameplate kW.`
        : `Reported unit CapEx (${fmtUnitRate(m.unitCapexPerKw.value, ccy, "kW")}) diverges from derived ${fmtUnitRate(derivedUnitCapexPerKw, ccy, "kW")}.`,
      refs: refList(m.unitCapexPerKw, m.totalProjectCapex, m.nameplateCapacityMw),
    });
  }

  if (effectiveUnitCapexPerKw !== undefined && effectiveUnitCapexPerKw > 0) {
    if (BENCHMARK_KW_CCY.has(ccy) || explicitMaxCapexPerKw) {
      const failCeiling = Math.max(maxCapexPerKw + 1500, maxCapexPerKw * 1.33);
      const status: OffshoreWindCheckStatus =
        effectiveUnitCapexPerKw > failCeiling ? "FAIL" : effectiveUnitCapexPerKw > maxCapexPerKw ? "WATCH" : "PASS";
      checks.push({
        id: "OW-02C",
        category: "Offshore CapEx, $/kW & Funding Stack",
        title: `Unit Offshore CapEx Benchmark (<= ${fmtUnitRate(maxCapexPerKw, ccy, "kW")} / Overrun > ${fmtUnitRate(failCeiling, ccy, "kW")})`,
        status,
        expected: `<= ${fmtUnitRate(maxCapexPerKw, ccy, "kW")}`,
        actual: fmtUnitRate(effectiveUnitCapexPerKw, ccy, "kW"),
        detail:
          status === "PASS"
            ? `Unit CapEx of ${fmtUnitRate(effectiveUnitCapexPerKw, ccy, "kW")} sits within institutional offshore wind EPC benchmark.`
            : status === "WATCH"
              ? `Unit CapEx of ${fmtUnitRate(effectiveUnitCapexPerKw, ccy, "kW")} exceeds standard benchmark (${fmtUnitRate(maxCapexPerKw, ccy, "kW")}); review vessel/monopile escalation.`
              : `Severe offshore EPC CapEx overrun (${fmtUnitRate(effectiveUnitCapexPerKw, ccy, "kW")} > ${fmtUnitRate(failCeiling, ccy, "kW")}).`,
        refs: refList(m.unitCapexPerKw, m.totalProjectCapex, m.nameplateCapacityMw),
      });
    } else {
      warnings.push(
        `OW-02C unit CapEx benchmark (${maxCapexPerKw}/kW) skipped for non-USD/EUR/GBP currency ${ccy}; pass --max-capex-kw to enforce in ${ccy}.`,
      );
    }
  }

  // Funding stack sum & Sources = Uses tie (RT185-06 + RT185-11: reconcile funding components AND exact materiality!)
  const fundParts = [m.seniorProjectDebt, m.sponsorEquity, m.taxEquityGrant].filter(
    (x): x is MetricPoint => x !== undefined,
  );
  const derivedTotalFunding = fundParts.length >= 2 ? fundParts.reduce((a, b) => a + b.value, 0) : undefined;
  if (derivedTotalFunding !== undefined && m.totalFundingSources) {
    const repFunding = m.totalFundingSources.value;
    const diff = Math.abs(repFunding - derivedTotalFunding);
    const tol = moneyTol(derivedTotalFunding, 0.002);
    const ok = diff <= tol;
    checks.push({
      id: "OW-02E",
      category: "Offshore CapEx, $/kW & Funding Stack",
      title: "Funding Stack Sum (Senior Debt + Sponsor Equity + Tax Equity/Grant) = Total Funding Sources",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(derivedTotalFunding, ccy),
      actual: fmtMoney(repFunding, ccy),
      delta: ok ? fmtMoney(0, ccy) : fmtMoney(repFunding - derivedTotalFunding, ccy),
      detail: ok
        ? `Funding stack components sum cleanly to Total Funding Sources (${fmtMoney(repFunding, ccy)}).`
        : `Sources & Uses funding plug detected: reported Total Funding Sources (${fmtMoney(repFunding, ccy)}) breaks component sum (${fmtMoney(derivedTotalFunding, ccy)}).`,
      refs: refList(m.totalFundingSources, ...fundParts),
    });
  }
  const totalFunding = m.totalFundingSources?.value ?? derivedTotalFunding;

  if (m.totalProjectCapex && totalFunding !== undefined) {
    const capex = m.totalProjectCapex.value;
    const diff = Math.abs(totalFunding - capex);
    const tol = moneyTol(capex, 0.002);
    const ok = diff <= tol && totalFunding >= capex - tol;
    checks.push({
      id: "OW-02B",
      category: "Offshore CapEx, $/kW & Funding Stack",
      title: "Sources & Uses Tie: Total Funding Sources Reconciles to Total Project CapEx",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(capex, ccy),
      actual: fmtMoney(totalFunding, ccy),
      delta: ok ? fmtMoney(0, ccy) : fmtMoney(totalFunding - capex, ccy),
      detail: ok
        ? `Total funding sources (${fmtMoney(totalFunding, ccy)}) fully fund Total Project CapEx (${fmtMoney(capex, ccy)}).`
        : `Sources & Uses funding gap: ${fmtMoney(totalFunding, ccy)} sources vs ${fmtMoney(capex, ccy)} CapEx uses.`,
      refs: refList(m.totalFundingSources, m.totalProjectCapex, ...fundParts),
    });
  }

  // 3. CfD Revenue & CFADS Proofs (OW-03A, OW-03B)
  const effectiveP50Gwh =
    m.annualP50GenerationGwh?.value ??
    (nameplateMw !== undefined && m.p50NetCapacityFactorPct
      ? nameplateMw * 8.76 * (m.p50NetCapacityFactorPct.value / 100)
      : undefined);

  if (effectiveP50Gwh !== undefined && m.cfdStrikePricePerMwh && m.annualContractedRevenue) {
    const share = (m.cfdContractedSharePct?.value ?? 100) / 100;
    const expectedCfdRev = effectiveP50Gwh * 1000 * share * m.cfdStrikePricePerMwh.value;
    const actualCfdRev = m.annualContractedRevenue.value;
    const diff = Math.abs(actualCfdRev - expectedCfdRev);
    // Multiplicative physical-yield revenue allows 1bp (0.01%) display rounding in $0 exact mode (e.g. £359.13M vs £359.131968M)
    const tol = exactMode ? Math.max(1e-6, Math.abs(expectedCfdRev) * 0.0001) : moneyTol(expectedCfdRev, 0.015);
    const ok = diff <= tol;
    checks.push({
      id: "OW-03A",
      category: "CfD / Regulated Revenue & CFADS",
      title: "Annual Contracted CfD/PPA Revenue = P50 GWh × 1,000 × Contracted Share × Strike Price",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(expectedCfdRev, ccy),
      actual: fmtMoney(actualCfdRev, ccy),
      delta: ok ? fmtMoney(0, ccy) : fmtMoney(actualCfdRev - expectedCfdRev, ccy),
      detail: ok
        ? `Contracted CfD/PPA revenue (${fmtMoney(actualCfdRev, ccy)}) reconciles to P50 generation × contracted share × strike (${fmtUnitRate(m.cfdStrikePricePerMwh.value, ccy, "MWh")}).`
        : `Reported CfD/PPA revenue (${fmtMoney(actualCfdRev, ccy)}) breaks expected ${fmtMoney(expectedCfdRev, ccy)}.`,
      refs: refList(m.annualContractedRevenue, m.annualP50GenerationGwh, m.cfdStrikePricePerMwh, m.cfdContractedSharePct),
    });
  }

  // RT185-09: Reject Total Project Revenue < Annual Contracted Revenue & never silently mask CFADS breaks!
  const revForCfads = m.totalProjectRevenue ?? m.annualContractedRevenue;
  if (revForCfads && m.annualOmExpense && m.projectCfads) {
    const totalBelowContracted =
      m.totalProjectRevenue !== undefined &&
      m.annualContractedRevenue !== undefined &&
      m.totalProjectRevenue.value + moneyTol(m.annualContractedRevenue.value, 0.005) < m.annualContractedRevenue.value;
    const expectedCfads = revForCfads.value - m.annualOmExpense.value;
    const actualCfads = m.projectCfads.value;
    const diff = Math.abs(actualCfads - expectedCfads);
    const tol = moneyTol(expectedCfads, 0.01);
    const ok = !totalBelowContracted && diff <= tol;
    checks.push({
      id: "OW-03B",
      category: "CfD / Regulated Revenue & CFADS",
      title: "Project CFADS = Project Power Revenue − Annual O&M / Seabed / OFTO OpEx",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(expectedCfads, ccy),
      actual: fmtMoney(actualCfads, ccy),
      delta: ok ? fmtMoney(0, ccy) : fmtMoney(actualCfads - expectedCfads, ccy),
      detail: totalBelowContracted
        ? `Total Project Revenue (${fmtMoney(m.totalProjectRevenue!.value, ccy)}) cannot be less than Annual Contracted CfD Revenue (${fmtMoney(m.annualContractedRevenue!.value, ccy)}).`
        : ok
          ? `Project CFADS (${fmtMoney(actualCfads, ccy)}) reconciles cleanly to Revenue (${fmtMoney(revForCfads.value, ccy)}) minus O&M/Transmission OpEx (${fmtMoney(m.annualOmExpense.value, ccy)}).`
          : `Project CFADS (${fmtMoney(actualCfads, ccy)}) diverges from Revenue − O&M (${fmtMoney(expectedCfads, ccy)}).`,
      refs: refList(m.projectCfads, revForCfads, m.annualOmExpense),
    });
  }

  // 4. CfD Contracted Share, Remaining Term & Seabed Lease Tail (OW-04A, OW-04B, OW-04C)
  if (m.cfdContractedSharePct) {
    const share = m.cfdContractedSharePct.value;
    const breach = Math.max(30, minCfdSharePct - 15.0);
    // RT185-09: Enforce 0..100% bound on contracted share!
    const status: OffshoreWindCheckStatus =
      share > 100 || share < breach ? "FAIL" : share < minCfdSharePct ? "WATCH" : "PASS";
    checks.push({
      id: "OW-04A",
      category: "CfD Tenor & Seabed Lease Tail",
      title: `CfD / Long-Term PPA Contracted Share (>= ${minCfdSharePct.toFixed(1)}% / Merchant Breach < ${breach.toFixed(1)}%)`,
      status,
      expected: `${minCfdSharePct.toFixed(1)}%–100.0%`,
      actual: `${share.toFixed(1)}%`,
      detail:
        share > 100
          ? `Invalid CfD Contracted Share (${share.toFixed(1)}% > 100% physical generation ceiling).`
          : status === "PASS"
            ? `${share.toFixed(1)}% of annual output is locked under CfD / long-term PPA contracts.`
            : `Elevated merchant power price exposure: only ${share.toFixed(1)}% contracted vs ${minCfdSharePct.toFixed(1)}% threshold.`,
      refs: refList(m.cfdContractedSharePct),
    });
  }

  if (m.cfdRemainingTermYrs) {
    const term = m.cfdRemainingTermYrs.value;
    const breach = Math.max(5, minCfdTermYrs - 5.0);
    const status: OffshoreWindCheckStatus = term < breach ? "FAIL" : term < minCfdTermYrs ? "WATCH" : "PASS";
    checks.push({
      id: "OW-04B",
      category: "CfD Tenor & Seabed Lease Tail",
      title: `CfD / Regulated Revenue Remaining Term (>= ${minCfdTermYrs.toFixed(1)} yrs / Debt-Tail Mismatch < ${breach.toFixed(1)} yrs)`,
      status,
      expected: `>= ${minCfdTermYrs.toFixed(1)} yrs`,
      actual: `${term.toFixed(1)} yrs`,
      detail:
        status === "PASS"
          ? `CfD / regulated revenue tenor (${term.toFixed(1)} yrs) adequately covers project debt amortization.`
          : `Short CfD / PPA remaining term (${term.toFixed(1)} yrs) exposes lenders to merchant tail risk.`,
      refs: refList(m.cfdRemainingTermYrs),
    });
  }

  if (m.seabedLeaseRemainingYrs) {
    const lease = m.seabedLeaseRemainingYrs.value;
    const breach = Math.max(10, minLeaseTermYrs - 7.0);
    const shorterThanCfd = m.cfdRemainingTermYrs !== undefined && lease < m.cfdRemainingTermYrs.value;
    const status: OffshoreWindCheckStatus =
      shorterThanCfd || lease < breach ? "FAIL" : lease < minLeaseTermYrs ? "WATCH" : "PASS";
    checks.push({
      id: "OW-04C",
      category: "CfD Tenor & Seabed Lease Tail",
      title: `Seabed / BOEM Lease Remaining Term (>= ${minLeaseTermYrs.toFixed(1)} yrs & >= CfD Term)`,
      status,
      expected: `>= ${minLeaseTermYrs.toFixed(1)} yrs`,
      actual: `${lease.toFixed(1)} yrs`,
      detail: shorterThanCfd
        ? `CRITICAL: Seabed lease (${lease.toFixed(1)} yrs) expires BEFORE CfD contract term (${m.cfdRemainingTermYrs!.value.toFixed(1)} yrs).`
        : status === "PASS"
          ? `Seabed / Crown Estate / BOEM lease remaining term (${lease.toFixed(1)} yrs) provides healthy asset-life tail.`
          : `Seabed lease remaining term (${lease.toFixed(1)} yrs) falls short of ${minLeaseTermYrs.toFixed(1)}-yr benchmark.`,
      refs: refList(m.seabedLeaseRemainingYrs, m.cfdRemainingTermYrs),
    });
  }

  // 5. Debt Service Coverage (P50 DSCR, P90 DSCR, LLCR) (OW-05A, OW-05B, OW-05C, OW-05D)
  const derivedP50Dscr =
    m.projectCfads && m.annualDebtService && m.annualDebtService.value > 0
      ? m.projectCfads.value / m.annualDebtService.value
      : undefined;
  const effectiveP50Dscr = m.p50Dscr?.value ?? derivedP50Dscr;

  if (m.p50Dscr && derivedP50Dscr !== undefined) {
    const diff = Math.abs(m.p50Dscr.value - derivedP50Dscr);
    const ok = diff <= 0.03;
    checks.push({
      id: "OW-05A",
      category: "Project Debt Coverage (P50/P90 DSCR & LLCR)",
      title: "P50 Project DSCR = Project CFADS / Annual Senior Debt Service",
      status: ok ? "PASS" : "FAIL",
      expected: `${derivedP50Dscr.toFixed(2)}x`,
      actual: `${m.p50Dscr.value.toFixed(2)}x`,
      delta: ok ? "0.00x" : `${m.p50Dscr.value - derivedP50Dscr >= 0 ? "+" : ""}${(m.p50Dscr.value - derivedP50Dscr).toFixed(2)}x`,
      detail: ok
        ? `P50 DSCR (${m.p50Dscr.value.toFixed(2)}x) reconciles to CFADS / Annual Debt Service.`
        : `Reported P50 DSCR (${m.p50Dscr.value.toFixed(2)}x) breaks CFADS / Annual Debt Service (${derivedP50Dscr.toFixed(2)}x).`,
      refs: refList(m.p50Dscr, m.projectCfads, m.annualDebtService),
    });
  }

  if (effectiveP50Dscr !== undefined) {
    const breach = Math.max(1.0, minP50Dscr - 0.20);
    const status: OffshoreWindCheckStatus =
      effectiveP50Dscr < breach ? "FAIL" : effectiveP50Dscr < minP50Dscr ? "WATCH" : "PASS";
    checks.push({
      id: "OW-05B",
      category: "Project Debt Coverage (P50/P90 DSCR & LLCR)",
      title: `P50 Project DSCR Covenant (>= ${minP50Dscr.toFixed(2)}x / Default Breach < ${breach.toFixed(2)}x)`,
      status,
      expected: `>= ${minP50Dscr.toFixed(2)}x`,
      actual: `${effectiveP50Dscr.toFixed(2)}x`,
      detail:
        status === "PASS"
          ? `P50 DSCR of ${effectiveP50Dscr.toFixed(2)}x clears project-finance debt covenant (>= ${minP50Dscr.toFixed(2)}x).`
          : `P50 DSCR of ${effectiveP50Dscr.toFixed(2)}x falls below offshore wind lender covenant (${minP50Dscr.toFixed(2)}x).`,
      refs: refList(m.p50Dscr, m.projectCfads, m.annualDebtService),
    });
  }

  if (m.p90Dscr) {
    const p90d = m.p90Dscr.value;
    const breach = Math.max(0.95, minP90Dscr - 0.10);
    const exceedsP50 = effectiveP50Dscr !== undefined && p90d > effectiveP50Dscr + 0.02;
    const status: OffshoreWindCheckStatus =
      exceedsP50 || p90d < breach ? "FAIL" : p90d < minP90Dscr ? "WATCH" : "PASS";
    checks.push({
      id: "OW-05C",
      category: "Project Debt Coverage (P50/P90 DSCR & LLCR)",
      title: `P90 Debt-Sizing DSCR (>= ${minP90Dscr.toFixed(2)}x / Downside Breach < ${breach.toFixed(2)}x)`,
      status,
      expected: `>= ${minP90Dscr.toFixed(2)}x`,
      actual: `${p90d.toFixed(2)}x`,
      detail: exceedsP50
        ? `P90 downside DSCR (${p90d.toFixed(2)}x) cannot exceed P50 base-case DSCR (${effectiveP50Dscr!.toFixed(2)}x).`
        : status === "PASS"
          ? `P90 wind-downside DSCR of ${p90d.toFixed(2)}x satisfies lender sizing floor (>= ${minP90Dscr.toFixed(2)}x).`
          : `P90 downside DSCR of ${p90d.toFixed(2)}x breaches lender sizing threshold (${minP90Dscr.toFixed(2)}x).`,
      refs: refList(m.p90Dscr, m.p50Dscr),
    });
  }

  if (m.llcr) {
    const llcr = m.llcr.value;
    const breach = Math.max(1.0, minLlcr - 0.25);
    const status: OffshoreWindCheckStatus = llcr < breach ? "FAIL" : llcr < minLlcr ? "WATCH" : "PASS";
    checks.push({
      id: "OW-05D",
      category: "Project Debt Coverage (P50/P90 DSCR & LLCR)",
      title: `Loan Life Coverage Ratio (LLCR >= ${minLlcr.toFixed(2)}x / Hard Breach < ${breach.toFixed(2)}x)`,
      status,
      expected: `>= ${minLlcr.toFixed(2)}x`,
      actual: `${llcr.toFixed(2)}x`,
      detail:
        status === "PASS"
          ? `LLCR of ${llcr.toFixed(2)}x provides robust NPV debt-life coverage.`
          : `LLCR of ${llcr.toFixed(2)}x falls below offshore wind project-finance threshold (${minLlcr.toFixed(2)}x).`,
      refs: refList(m.llcr),
    });
  }

  // 6. Offtaker / CfD Counterparty Schedule (OW-06A, OW-06B, OW-06C)
  let derivedIgSharePct: number | undefined;
  let maxSingleBuyerSharePct: number | undefined;
  let maxSingleBuyerName: string | undefined;
  let maxSingleBuyerSovereign: boolean | undefined;

  if (extracted.offtakers.length > 0) {
    const totalSchedMw = extracted.offtakers.reduce((a, r) => a + (r.allocatedMw ?? 0), 0);
    const hasMw = extracted.offtakers.some((r) => r.allocatedMw !== undefined);
    const totalSchedRev = extracted.offtakers.reduce((a, r) => a + (r.annualRevenue ?? 0), 0);
    const hasRev = extracted.offtakers.some((r) => r.annualRevenue !== undefined);
    const totalSchedShare = extracted.offtakers.reduce((a, r) => a + (r.allocationSharePct ?? 0), 0);
    const hasShare = extracted.offtakers.some((r) => r.allocationSharePct !== undefined);

    // OW-06A: Schedule tie against contracted MW, contracted revenue, or shares-only 100% tie (RT185-09 + RT185-11!)
    if (hasMw && nameplateMw !== undefined && nameplateMw > 0) {
      const expectedContractedMw = nameplateMw * ((m.cfdContractedSharePct?.value ?? 100) / 100);
      const diff = Math.abs(totalSchedMw - expectedContractedMw);
      const tol = exactMode ? 1e-6 : Math.max(5.0, expectedContractedMw * 0.02);
      const ok = diff <= tol || Math.abs(totalSchedMw - nameplateMw) <= (exactMode ? 1e-6 : Math.max(5.0, nameplateMw * 0.02));
      checks.push({
        id: "OW-06A",
        category: "Offtaker Credit & Sovereign CfD Concentration",
        title: "Offtaker / CfD Counterparty Schedule Allocated MW Reconciles to Contracted Capacity",
        status: ok ? "PASS" : "FAIL",
        expected: `${expectedContractedMw.toFixed(1)} MW`,
        actual: `${totalSchedMw.toFixed(1)} MW`,
        delta: ok ? "0.0 MW" : `${totalSchedMw - expectedContractedMw >= 0 ? "+" : ""}${(totalSchedMw - expectedContractedMw).toFixed(1)} MW`,
        detail: ok
          ? `Offtaker schedule sums to ${totalSchedMw.toFixed(1)} MW across ${extracted.offtakers.length} counterparties.`
          : `Offtaker schedule sum (${totalSchedMw.toFixed(1)} MW) diverges from contracted capacity (${expectedContractedMw.toFixed(1)} MW).`,
        refs: extracted.offtakers.flatMap((o) => o.refs.slice(0, 1)).slice(0, 8),
      });
    } else if (hasRev && m.annualContractedRevenue) {
      const repRev = m.annualContractedRevenue.value;
      const diff = Math.abs(totalSchedRev - repRev);
      const tol = moneyTol(repRev, 0.02);
      const ok = diff <= tol;
      checks.push({
        id: "OW-06A",
        category: "Offtaker Credit & Sovereign CfD Concentration",
        title: "Offtaker / CfD Counterparty Schedule Revenue Reconciles to Annual Contracted Revenue",
        status: ok ? "PASS" : "FAIL",
        expected: fmtMoney(repRev, ccy),
        actual: fmtMoney(totalSchedRev, ccy),
        delta: ok ? fmtMoney(0, ccy) : fmtMoney(totalSchedRev - repRev, ccy),
        detail: ok
          ? `Offtaker revenue schedule sums to ${fmtMoney(totalSchedRev, ccy)} matching contracted revenue.`
          : `Offtaker revenue sum (${fmtMoney(totalSchedRev, ccy)}) breaks contracted revenue (${fmtMoney(repRev, ccy)}).`,
        refs: extracted.offtakers.flatMap((o) => o.refs.slice(0, 1)).slice(0, 8),
      });
    } else if (hasShare) {
      const targetPct = m.cfdContractedSharePct?.value ?? 100;
      const tolPct = exactMode ? 1e-4 : 2.0;
      const ok = Math.abs(totalSchedShare - 100) <= tolPct || Math.abs(totalSchedShare - targetPct) <= tolPct;
      checks.push({
        id: "OW-06A",
        category: "Offtaker Credit & Sovereign CfD Concentration",
        title: "Offtaker / CfD Counterparty Schedule Allocation Shares Reconcile to 100% / Contracted Share",
        status: ok ? "PASS" : "FAIL",
        expected: `${targetPct.toFixed(1)}%`,
        actual: `${totalSchedShare.toFixed(1)}%`,
        delta: ok ? "0.0%" : `${totalSchedShare - targetPct >= 0 ? "+" : ""}${(totalSchedShare - targetPct).toFixed(1)}%`,
        detail: ok
          ? `Offtaker share schedule sums to ${totalSchedShare.toFixed(1)}% across ${extracted.offtakers.length} counterparties.`
          : `Offtaker share schedule sum (${totalSchedShare.toFixed(1)}%) fails to reconcile to 100% or contracted share (${targetPct.toFixed(1)}%).`,
        refs: extracted.offtakers.flatMap((o) => o.refs.slice(0, 1)).slice(0, 8),
      });
    }

    // Group concentration & IG share derivation (RT185-07 + RT185-09: unrated/NR counts as non-IG in denominator; shares-only never renormalizes below 100!)
    const byGroup = new Map<string, { weight: number; sovereign: boolean; refs: OffshoreWindCellRef[] }>();
    let igWeight = 0;
    let totalRatedOrPresentWeight = 0;
    let anyRatingOrSov = false;
    const denom =
      hasMw && totalSchedMw > 0
        ? totalSchedMw
        : hasRev && totalSchedRev > 0
          ? totalSchedRev
          : hasShare && totalSchedShare > 0
            ? Math.max(100, totalSchedShare)
            : 0;

    if (denom > 0) {
      for (const row of extracted.offtakers) {
        const w = hasMw && totalSchedMw > 0
          ? (row.allocatedMw ?? 0)
          : hasRev && totalSchedRev > 0
            ? (row.annualRevenue ?? 0)
            : (row.allocationSharePct ?? 0);
        if (w > 0) {
          totalRatedOrPresentWeight += w;
          if (row.isInvestmentGrade !== undefined || row.creditRating !== undefined || row.isSovereignOrRegulated) {
            anyRatingOrSov = true;
          }
          if (row.isInvestmentGrade === true) igWeight += w;
        }
        const gKey = row.buyerGroup.toLowerCase();
        const prev = byGroup.get(gKey);
        if (prev) {
          prev.weight += w;
          prev.sovereign = prev.sovereign && row.isSovereignOrRegulated;
          prev.refs.push(...row.refs.slice(0, 1));
        } else {
          byGroup.set(gKey, {
            weight: w,
            sovereign: row.isSovereignOrRegulated,
            refs: [...row.refs.slice(0, 1)],
          });
        }
      }
      if (anyRatingOrSov && totalRatedOrPresentWeight > 0) {
        derivedIgSharePct = (igWeight / totalRatedOrPresentWeight) * 100;
      }

      // Compute max single buyer share (tracking whether top buyer is sovereign/regulated CfD entity)
      let topNonSovPct = 0;
      let topNonSovName = "";
      let topNonSovRefs: OffshoreWindCellRef[] = [];
      let topAllPct = 0;
      let topAllName = "";
      let topAllSov = false;
      let topAllRefs: OffshoreWindCellRef[] = [];

      for (const [gKey, info] of byGroup.entries()) {
        const pct = (info.weight / denom) * 100;
        const displayName = extracted.offtakers.find((o) => o.buyerGroup.toLowerCase() === gKey)?.buyerGroup ?? gKey;
        if (pct > topAllPct) {
          topAllPct = pct;
          topAllName = displayName;
          topAllSov = info.sovereign;
          topAllRefs = info.refs;
        }
        if (!info.sovereign && pct > topNonSovPct) {
          topNonSovPct = pct;
          topNonSovName = displayName;
          topNonSovRefs = info.refs;
        }
      }

      if (topNonSovPct > 0) {
        maxSingleBuyerSharePct = topNonSovPct;
        maxSingleBuyerName = topNonSovName;
        maxSingleBuyerSovereign = false;
        const severe = Math.max(maxSingleBuyerPct + 15, 55);
        const status: OffshoreWindCheckStatus =
          topNonSovPct > severe ? "FAIL" : topNonSovPct > maxSingleBuyerPct ? "WATCH" : "PASS";
        checks.push({
          id: "OW-06C",
          category: "Offtaker Credit & Sovereign CfD Concentration",
          title: `Max Single Corporate Offtaker Concentration (<= ${maxSingleBuyerPct.toFixed(1)}% / Severe > ${severe.toFixed(1)}%)`,
          status,
          expected: `<= ${maxSingleBuyerPct.toFixed(1)}%`,
          actual: `${topNonSovPct.toFixed(1)}% (${topNonSovName})`,
          detail:
            status === "PASS"
              ? `Largest corporate offtaker (${topNonSovName} at ${topNonSovPct.toFixed(1)}%) sits within institutional single-buyer concentration limits.`
              : `Elevated corporate offtaker concentration: ${topNonSovName} accounts for ${topNonSovPct.toFixed(1)}% of contracted allocation.`,
          refs: topNonSovRefs.slice(0, 4),
        });
      } else if (topAllPct > 0 && topAllSov) {
        maxSingleBuyerSharePct = topAllPct;
        maxSingleBuyerName = topAllName;
        maxSingleBuyerSovereign = true;
        checks.push({
          id: "OW-06C",
          category: "Offtaker Credit & Sovereign CfD Concentration",
          title: "Sovereign / Regulated CfD Counterparty Concentration (Exempt from Corporate Cap)",
          status: "PASS",
          expected: "Sovereign / Regulated CfD",
          actual: `${topAllPct.toFixed(1)}% (${topAllName})`,
          detail: `${topAllName} (${topAllPct.toFixed(1)}%) is a sovereign-backed or regulated CfD/transmission counterparty; corporate single-buyer concentration cap waived.`,
          refs: topAllRefs.slice(0, 4),
        });
      }
    }
  }

  // OW-06B: Investment-Grade Offtaker Share (%) — RT185-09: enforce <= 100%!
  const effectiveIgPct = m.igOfftakerSharePct?.value ?? derivedIgSharePct;
  if (effectiveIgPct !== undefined) {
    const breach = Math.max(30, minIgOfftakerPct - 20.0);
    const status: OffshoreWindCheckStatus =
      effectiveIgPct > 100 || effectiveIgPct < breach ? "FAIL" : effectiveIgPct < minIgOfftakerPct ? "WATCH" : "PASS";
    checks.push({
      id: "OW-06B",
      category: "Offtaker Credit & Sovereign CfD Concentration",
      title: `Investment-Grade (IG) Offtaker Mix (>= ${minIgOfftakerPct.toFixed(1)}% / Sub-IG Breach < ${breach.toFixed(1)}%)`,
      status,
      expected: `${minIgOfftakerPct.toFixed(1)}%–100.0%`,
      actual: `${effectiveIgPct.toFixed(1)}%`,
      detail:
        effectiveIgPct > 100
          ? `Invalid Investment-Grade Offtaker Mix (${effectiveIgPct.toFixed(1)}% > 100%).`
          : status === "PASS"
            ? `Investment-grade & sovereign offtakers represent ${effectiveIgPct.toFixed(1)}% of contracted revenue.`
            : `Sub-investment-grade or unrated offtaker credit exposure: only ${effectiveIgPct.toFixed(1)}% IG vs ${minIgOfftakerPct.toFixed(1)}% floor.`,
      refs: m.igOfftakerSharePct
        ? refList(m.igOfftakerSharePct)
        : extracted.offtakers.flatMap((o) => o.refs.slice(0, 1)).slice(0, 6),
    });
  }

  if (checks.length === 0) {
    return {
      engineVersion: CROSSFOOT_VERSION,
      sourceName: extracted.sourceName,
      sourceKind: extracted.sourceKind,
      currency: ccy,
      periodLabel: extracted.periodLabel,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { offshoreScore: 0, offshoreGrade: "F" },
      offtakers: extracted.offtakers,
      checks: [],
      warnings: [...warnings, "Offshore wind anchor found, but no quantitative capacity, CapEx, CfD, or DSCR rows could be verified."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  let score = 100 - failCount * 20 - warningCount * 8;
  if (hardCap40) score = Math.min(score, 40);
  score = Math.max(0, Math.min(100, score));

  const overallStatus: OffshoreWindOverallStatus =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WATCH" : "PASS";

  return {
    engineVersion: CROSSFOOT_VERSION,
    sourceName: extracted.sourceName,
    sourceKind: extracted.sourceKind,
    currency: ccy,
    periodLabel: extracted.periodLabel,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      turbineCount: m.turbineCount?.value,
      turbineRatingMw: m.turbineRatingMw?.value,
      nameplateCapacityMw: nameplateMw,
      p50NetCapacityFactorPct: m.p50NetCapacityFactorPct?.value,
      p90NetCapacityFactorPct: m.p90NetCapacityFactorPct?.value,
      annualP50GenerationGwh: effectiveP50Gwh,
      annualP90GenerationGwh: m.annualP90GenerationGwh?.value,
      turbineFoundationCapex: m.turbineFoundationCapex?.value,
      bopSubseaHvdcCapex: m.bopSubseaHvdcCapex?.value,
      devOwnersIdcCapex: m.devOwnersIdcCapex?.value,
      totalProjectCapex: m.totalProjectCapex?.value,
      unitCapexPerKw: effectiveUnitCapexPerKw,
      seniorProjectDebt: m.seniorProjectDebt?.value,
      sponsorEquity: m.sponsorEquity?.value,
      taxEquityGrant: m.taxEquityGrant?.value,
      totalFundingSources: totalFunding,
      cfdStrikePricePerMwh: m.cfdStrikePricePerMwh?.value,
      cfdContractedSharePct: m.cfdContractedSharePct?.value,
      cfdRemainingTermYrs: m.cfdRemainingTermYrs?.value,
      seabedLeaseRemainingYrs: m.seabedLeaseRemainingYrs?.value,
      annualContractedRevenue: m.annualContractedRevenue?.value,
      totalProjectRevenue: m.totalProjectRevenue?.value,
      annualOpexPerKwYr: m.annualOpexPerKwYr?.value,
      annualOmExpense: m.annualOmExpense?.value,
      projectCfads: m.projectCfads?.value,
      annualDebtService: m.annualDebtService?.value,
      p50Dscr: effectiveP50Dscr,
      p90Dscr: m.p90Dscr?.value,
      llcr: m.llcr?.value,
      igOfftakerSharePct: effectiveIgPct,
      maxSingleBuyerSharePct,
      maxSingleBuyerName,
      maxSingleBuyerSovereign,
      offshoreScore: score,
      offshoreGrade: scoreToGrade(score),
    },
    offtakers: extracted.offtakers,
    checks,
    warnings,
  };
}

function escapeMd(s: string): string {
  return s
    .replace(/[\u200B-\u200F\u202A-\u202E\u2066-\u2069\uFEFF]/g, "")
    .replace(/\|/g, "\\|")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/[\r\n]+/g, " ");
}

export function renderOffshoreWindMarkdown(report: OffshoreWindAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot Institutional Offshore-Wind, HVDC Subsea & Regulated-Transmission Audit Memo",
    "",
    `- **Engine Version:** v${report.engineVersion}`,
    `- **Project / Source:** ${escapeMd(report.sourceName)}`,
    `- **Period / Currency:** ${escapeMd(report.periodLabel)} (${ccy})`,
    `- **Overall Verdict:** **${report.overallStatus}** — Offshore Wind Integrity Score **${m.offshoreScore}/100 (${m.offshoreGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Offshore Wind, CapEx, CfD & Debt-Coverage Metrics (${ccy})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Turbines / Rating / Nameplate MW / P50 NCF / P50 GWh | ${m.turbineCount !== undefined ? m.turbineCount : "—"} / ${m.turbineRatingMw !== undefined ? `${m.turbineRatingMw.toFixed(1)} MW` : "—"} / ${m.nameplateCapacityMw !== undefined ? `${m.nameplateCapacityMw.toFixed(0)} MW` : "—"} / ${m.p50NetCapacityFactorPct !== undefined ? `${m.p50NetCapacityFactorPct.toFixed(1)}%` : "—"} / ${m.annualP50GenerationGwh !== undefined ? `${m.annualP50GenerationGwh.toFixed(1)} GWh` : "—"} |`,
    `| Total Project CapEx / Unit CapEx (${ccySym(ccy).trim()}/kW) / Total Funding | ${m.totalProjectCapex !== undefined ? fmtMoney(m.totalProjectCapex, ccy) : "—"} / ${m.unitCapexPerKw !== undefined ? fmtUnitRate(m.unitCapexPerKw, ccy, "kW") : "—"} / ${m.totalFundingSources !== undefined ? fmtMoney(m.totalFundingSources, ccy) : "—"} |`,
    `| CfD Strike / Contracted Revenue / Project CFADS | ${m.cfdStrikePricePerMwh !== undefined ? fmtUnitRate(m.cfdStrikePricePerMwh, ccy, "MWh") : "—"} / ${m.annualContractedRevenue !== undefined ? fmtMoney(m.annualContractedRevenue, ccy) : "—"} / ${m.projectCfads !== undefined ? fmtMoney(m.projectCfads, ccy) : "—"} |`,
    `| CfD Share / CfD Term / Seabed Lease / IG Mix | ${m.cfdContractedSharePct !== undefined ? `${m.cfdContractedSharePct.toFixed(1)}%` : "—"} / ${m.cfdRemainingTermYrs !== undefined ? `${m.cfdRemainingTermYrs.toFixed(1)} yrs` : "—"} / ${m.seabedLeaseRemainingYrs !== undefined ? `${m.seabedLeaseRemainingYrs.toFixed(1)} yrs` : "—"} / ${m.igOfftakerSharePct !== undefined ? `${m.igOfftakerSharePct.toFixed(1)}%` : "—"} |`,
    `| P50 DSCR / P90 DSCR / LLCR / Top Offtaker | ${m.p50Dscr !== undefined ? `${m.p50Dscr.toFixed(2)}x` : "—"} / ${m.p90Dscr !== undefined ? `${m.p90Dscr.toFixed(2)}x` : "—"} / ${m.llcr !== undefined ? `${m.llcr.toFixed(2)}x` : "—"} / ${m.maxSingleBuyerSharePct !== undefined ? `${m.maxSingleBuyerSharePct.toFixed(1)}% (${escapeMd(m.maxSingleBuyerName ?? "")})` : "—"} |`,
    "",
  ];

  if (report.checks.length > 0) {
    lines.push(`## Deterministic Audit Proofs (${report.checks.length} Checks)`, "");
    lines.push("| ID | Category | Proof | Expected | Actual | Status | Cells |");
    lines.push("| --- | --- | --- | --- | --- | --- | --- |");
    for (const chk of report.checks) {
      const cells = chk.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—";
      lines.push(
        `| ${escapeMd(chk.id)} | ${escapeMd(chk.category)} | ${escapeMd(chk.title)} | ${escapeMd(chk.expected ?? "—")} | ${escapeMd(chk.actual ?? "—")} | **${chk.status}** | ${escapeMd(cells)} |`,
      );
    }
    lines.push("");
  }

  if (report.warnings.length > 0) {
    lines.push("## Scope Notes & Warnings", "");
    for (const w of report.warnings) lines.push(`- ${escapeMd(w)}`);
    lines.push("");
  }

  return lines.join("\n");
}
