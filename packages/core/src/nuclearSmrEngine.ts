/**
 * Crossfoot v19.9.0 — 74th Enterprise Super-Engine:
 * Institutional Nuclear-SMR, Uprate & Baseload Zero-Carbon Power-Plant Project-Finance Engine
 * (Constellation / TMI Crane Restart / BWRX-300 / Natrium / AP1000 / Sizewell C RAB / IRA §45U & §45Y PTC).
 *
 * Deterministic nuclear project-finance audit covering:
 *  - NUC-01A/B/C: Thermal-to-Electric Efficiency (MWe / MWth), Baseload Capacity Factor (>= 90%), Annual TWh Generation Tie
 *  - NUC-02A/B/C/D/E: Overnight CapEx Stack (Nuclear Island + Turbine/BoP + Licensing/Owner's/IDC), Unit $/kW Benchmark, Funding Stack Sum & Sources = Uses Tie
 *  - NUC-03A/B/C: 24/7 CFE PPA + IRA §45U/§45Y PTC Revenue Tie, Statutory PTC Ceiling Guard & Project CFADS Tie
 *  - NUC-04A/B/C/D: Contracted CFE Share, PPA Remaining Term, NRC Operating License Tail (>= PPA Term) & Decommissioning Trust Fund (NDTF) Adequacy
 *  - NUC-05A/B/C: Project DSCR Tie & Covenant (>= 1.40x) and Loan Life Coverage Ratio (LLCR >= 1.50x)
 *  - NUC-06A/B/C: 24/7 CFE Offtaker Schedule Sum Tie, IG Credit Mix (unrated in denominator) & Single Corporate Offtaker Concentration
 *  - NUC-ERR / NUC-NEG: Fail-closed Formula Error & Negative Physical/CapEx/NDTF/Coverage Integrity Gates
 */

import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parseFinancialNumber } from "./decimal.ts";

export type NuclearSmrCheckStatus = "PASS" | "WATCH" | "FAIL";
export type NuclearSmrOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface NuclearSmrCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface NuclearSmrCheck {
  id: string;
  category:
    | "Reactor Physics & Baseload Generation"
    | "Overnight CapEx, $/kW & DOE LPO Funding"
    | "24/7 CFE PPA, §45U/§45Y PTC & CFADS"
    | "PPA Tenor, NRC License & NDTF Adequacy"
    | "Project Debt Coverage (DSCR & LLCR)"
    | "CFE Offtaker Credit & Concentration"
    | "Formula & Integrity Gate";
  title: string;
  status: NuclearSmrCheckStatus;
  expected?: string;
  actual?: string;
  delta?: string;
  detail: string;
  refs: NuclearSmrCellRef[];
}

export interface NuclearSmrOfftakerRow {
  buyer: string;
  buyerGroup: string;
  creditRating?: string;
  isRegulatedOrSovereign: boolean;
  isInvestmentGrade?: boolean;
  allocatedMwe?: number;
  annualRevenue?: number;
  allocationSharePct?: number;
  remainingTermYrs?: number;
  refs: NuclearSmrCellRef[];
}

export interface NuclearSmrMetrics {
  reactorCount?: number;
  unitElectricMwe?: number;
  thermalCapacityMwth?: number;
  electricCapacityMwe?: number;
  thermalEfficiencyPct?: number;
  capacityFactorPct?: number;
  annualGenerationTwh?: number;
  nuclearIslandCapex?: number;
  turbineBopCapex?: number;
  ownersIdcLicensingCapex?: number;
  totalOvernightCapex?: number;
  unitCapexPerKw?: number;
  doeLpoSeniorDebt?: number;
  sponsorEquity?: number;
  itcGrantCoFunding?: number;
  totalFundingSources?: number;
  ppaStrikePricePerMwh?: number;
  ptc45uCreditPerMwh?: number;
  contractedPpaSharePct?: number;
  ppaRemainingTermYrs?: number;
  nrcLicenseRemainingYrs?: number;
  annualPowerRevenue?: number;
  nuclearFuelCostPerMwh?: number;
  annualOmFuelExpense?: number;
  projectCfads?: number;
  decommissioningFundBalance?: number;
  decommissioningLiability?: number;
  ndtfFundedRatioPct?: number;
  annualDebtService?: number;
  projectDscr?: number;
  llcr?: number;
  igOfftakerSharePct?: number;
  maxSingleBuyerSharePct?: number;
  maxSingleBuyerName?: string;
  maxSingleBuyerRegulated?: boolean;
  nuclearScore: number;
  nuclearGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface NuclearSmrAuditOptions {
  /** Minimum nuclear baseload capacity factor % (default 90.0%; distress < 82.0%) */
  minCapacityFactorPct?: number;
  /** Maximum overnight + IDC unit CapEx $/kW (default 7500; FOAK overrun > 10500; USD/EUR/GBP unless explicitly set) */
  maxCapexPerKw?: number;
  /** Minimum contracted 24/7 CFE PPA / RAB share % (default 80.0%; merchant breach < 65.0%) */
  minPpaSharePct?: number;
  /** Minimum PPA / RAB remaining term in years (default 15.0; debt-tail mismatch < 10.0) */
  minPpaTermYrs?: number;
  /** Minimum NRC operating license remaining term in years (default 20.0; breach < 15.0) */
  minLicenseTermYrs?: number;
  /** Minimum Nuclear Decommissioning Trust Fund (NDTF) funded ratio % (default 90.0%; underfunded < 75.0%) */
  minNdtfFundedPct?: number;
  /** Minimum Investment-Grade offtaker share % (default 80.0%; sub-IG breach < 60.0%) */
  minIgOfftakerPct?: number;
  /** Minimum nuclear project DSCR (default 1.40x; default breach < 1.15x) */
  minDscr?: number;
  /** Minimum LLCR (default 1.50x; hard breach < 1.20x) */
  minLlcr?: number;
  /** Maximum single corporate offtaker share % (default 50.0%; severe > 65.0%; regulated RAB/sovereign exempt) */
  maxSingleBuyerPct?: number;
  /** Monetary materiality tolerance in base currency units (default 10,000; 0 = exact) */
  materiality?: number;
  /** Currency override (ISO-4217) */
  currency?: string;
}

export interface NuclearSmrAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceKind: "XLSX" | "PDF";
  currency: string;
  periodLabel: string;
  overallStatus: NuclearSmrOverallStatus;
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: NuclearSmrMetrics;
  offtakers: NuclearSmrOfftakerRow[];
  checks: NuclearSmrCheck[];
  warnings: string[];
}

interface MetricPoint {
  value: number;
  ref?: NuclearSmrCellRef;
  label?: string;
}

interface ExtractedNuclearSmrData {
  sourceName: string;
  sourceKind: "XLSX" | "PDF";
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  formulaErrors: NuclearSmrCellRef[];
  metrics: {
    reactorCount?: MetricPoint;
    unitElectricMwe?: MetricPoint;
    thermalCapacityMwth?: MetricPoint;
    electricCapacityMwe?: MetricPoint;
    thermalEfficiencyPct?: MetricPoint;
    capacityFactorPct?: MetricPoint;
    annualGenerationTwh?: MetricPoint;
    nuclearIslandCapex?: MetricPoint;
    turbineBopCapex?: MetricPoint;
    ownersIdcLicensingCapex?: MetricPoint;
    totalOvernightCapex?: MetricPoint;
    unitCapexPerKw?: MetricPoint;
    doeLpoSeniorDebt?: MetricPoint;
    sponsorEquity?: MetricPoint;
    itcGrantCoFunding?: MetricPoint;
    totalFundingSources?: MetricPoint;
    ppaStrikePricePerMwh?: MetricPoint;
    ptc45uCreditPerMwh?: MetricPoint;
    contractedPpaSharePct?: MetricPoint;
    ppaRemainingTermYrs?: MetricPoint;
    nrcLicenseRemainingYrs?: MetricPoint;
    annualPowerRevenue?: MetricPoint;
    nuclearFuelCostPerMwh?: MetricPoint;
    annualOmFuelExpense?: MetricPoint;
    projectCfads?: MetricPoint;
    decommissioningFundBalance?: MetricPoint;
    decommissioningLiability?: MetricPoint;
    ndtfFundedRatioPct?: MetricPoint;
    annualDebtService?: MetricPoint;
    projectDscr?: MetricPoint;
    llcr?: MetricPoint;
    igOfftakerSharePct?: MetricPoint;
  };
  offtakers: NuclearSmrOfftakerRow[];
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
  BRL: "R$",
  MXN: "MX$",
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
  if (/\bGBP\b|£|\bsterling\b|\bpounds?\b/i.test(t)) return "GBP";
  if (/\bEUR\b|€|\beuros?\b/i.test(t)) return "EUR";
  if (/\bCHF\b|\bswiss\s+franc/i.test(t)) return "CHF";
  if (/\bCAD\b|\bC\$/i.test(t)) return "CAD";
  if (/\bAUD\b|\bA\$/i.test(t)) return "AUD";
  if (/\bNZD\b|\bNZ\$/i.test(t)) return "NZD";
  if (/\bHKD\b|\bHK\$/i.test(t)) return "HKD";
  if (/\bSGD\b|\bS\$/i.test(t)) return "SGD";
  if (/\bTWD\b|\bNT\$/i.test(t)) return "TWD";
  if (/\bBRL\b|\bR\$/i.test(t)) return "BRL";
  if (/\bMXN\b|\bMX\$/i.test(t)) return "MXN";
  if (/\bINR\b|₹|\brupees?\b/i.test(t)) return "INR";
  if (/\bCNY\b|\bRMB\b|CN¥/i.test(t)) return "CNY";
  if (/\bJPY\b|\byen\b|¥/i.test(t)) return "JPY";
  if (/\bKRW\b|₩|\bwon\b/i.test(t)) return "KRW";
  if (/\bSEK\b|\bNOK\b|\bDKK\b|\bPLN\b|\bZAR\b|\bAED\b|\bSAR\b/i.test(t)) {
    const m = t.match(/\b(SEK|NOK|DKK|PLN|ZAR|AED|SAR)\b/i);
    return m ? m[1]!.toUpperCase() : undefined;
  }
  if (/\bUSD\b|\bUS\$|\$/i.test(t)) return "USD";
  return undefined;
}

function detectPeriodLabel(text: string): string | undefined {
  const m = text.match(/\b(FY\s*20\d{2}[A-Z]?|CY\s*20\d{2}|20\d{2}E?|COD\s*20\d{2}|Q[1-4]\s*20\d{2})\b/i);
  return m ? m[1]!.replace(/\s+/g, "") : undefined;
}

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

function detectSheetBannerScale(sheet: XlsxSheetModel): number {
  const maxR = Math.min(sheet.rowCount, 6);
  const maxC = Math.min(sheet.colCount, 8);
  let headerText = sheet.name + " ";
  for (let r = 0; r < maxR; r++) {
    for (let c = 0; c < maxC; c++) {
      const v = getCellValue(sheet.cells.get(`${colLetter(c)}${r + 1}`));
      if (typeof v === "string") headerText += " " + v;
    }
  }
  return detectBannerScaleFromText(headerText);
}

function detectRowMonetaryScale(label: string, bannerScale: number): number {
  const explicit = detectBannerScaleFromText(label.toLowerCase());
  return explicit > 1 ? explicit : bannerScale;
}

function stripNuclearUnits(raw: string): string {
  return raw
    .replace(/(?:^|(?<=[\s\d(]))(?:(?:us|eu|ca|au|uk)?[$€£]?\s*)?(?:cents?|pence|[cp¢])\s*\/\s*kwh\b/gi, "")
    .replace(/\/\s*(?:kw[\s-]*yr|mw[\s-]*yr|mwe|mwth|kwe|kwth|mwh|kwh|kw|mw|yr|year|annum)\b/gi, "")
    .replace(/(?:^|(?<=[\s\d(]))per\s+(?:kw[\s-]*yr|mw[\s-]*yr|mwe|mwth|kwe|kwth|mwh|kwh|kw|mw|yr|year)\b/gi, "")
    .replace(/(?:^|(?<=[\s\d(]))(?:twh|gwh|mwh|kwh)\b/gi, "")
    .replace(/(?:^|(?<=[\s\d(]))(?:gwth|mwth|kwth|gwe|mwe|kwe|gw|mw|kw|reactors?|modules?|units?|years?|yrs?|mos?|months?)\b/gi, "")
    .replace(/\s*x\s*$/i, "")
    .trim();
}

function parseRawNumeric(
  raw: unknown,
  opts: { isPercent?: boolean; isPercentFmt?: boolean; isMoney?: boolean; moneyScale?: number } = {},
): number | undefined {
  if (typeof raw === "number") {
    if (!Number.isFinite(raw)) return undefined;
    if (opts.isPercent) {
      // RT186-03: Excel %-formatted cells (e.g. 1.05 formatted as 105.0%) ALWAYS multiply by 100 even when > 1!
      if (opts.isPercentFmt) return raw * 100;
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
  const stripped = stripNuclearUnits(trimmed);
  if (!stripped) return undefined;
  const m = stripped.match(/^\(?([+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\)?%?$/);
  if (m) {
    const isParenNeg = stripped.startsWith("(") && stripped.endsWith(")");
    let num = Number(m[1]!.replace(/,/g, ""));
    if (!Number.isFinite(num)) return undefined;
    if (isParenNeg) num = -Math.abs(num);
    if (opts.isPercent && !hasExplicitPct && (opts.isPercentFmt || (Math.abs(num) > 0 && Math.abs(num) <= 1))) num *= 100;
    return num;
  }
  const parsed = parseFinancialNumber(stripped, { bannerScale: 1n });
  if (!parsed) return undefined;
  let val = Number(parsed.valueMicro) / 1e6;
  if (opts.isPercent) {
    if (parsed.isPercent || opts.isPercentFmt) return val * 100;
    if (Math.abs(val) > 0 && Math.abs(val) <= 1) val *= 100;
  }
  return val;
}

function normalizePowerToMw(val: number, label: string, rawText: string): number {
  const combined = `${label} ${rawText}`.toLowerCase();
  const hasMwInRaw = /(?:^|[\s\d(])(?:mwth|mwe|mw)\b/i.test(rawText);
  if (/(?:^|[\s\d(])(?:gwth|gwe|gw)\b(?!h)/i.test(combined) && !hasMwInRaw) return val * 1000;
  // RT186-04: Support kWe / kWth / kW -> MW (/ 1000)!
  if (/(?:^|[\s\d(])(?:kwth|kwe|kw)\b(?!h)/i.test(combined) && !hasMwInRaw) return val / 1000;
  return val;
}

function normalizeGenerationToTwh(val: number, label: string, rawText: string): number {
  const combined = `${label} ${rawText}`.toLowerCase();
  const hasTwhInRaw = /(?:^|[\s\d(])twh\b/i.test(rawText);
  if (/(?:^|[\s\d(])gwh\b/i.test(combined) && !hasTwhInRaw) return val / 1000;
  if (/(?:^|[\s\d(])mwh\b/i.test(combined) && !hasTwhInRaw) return val / 1e6;
  if (/(?:^|[\s\d(])kwh\b/i.test(combined) && !hasTwhInRaw) return val / 1e9;
  return val;
}

function normalizeUnitCapexToPerKw(val: number, label: string, rawText: string): number {
  const combined = `${label} ${rawText}`.toLowerCase();
  const hasKwUnit = /\/\s*kwe?\b|\bper\s+kwe?\b/i.test(combined);
  const hasMwUnit = /\/\s*(?:mwe|mw)\b|\bper\s+(?:mwe|mw)\b/i.test(combined);
  const rawAlreadyScaled = /\d(?:\.\d+)?\s*(?:mm?|bn?|k)\s*(?:\/\s*(?:mwe|mw|kwe?)|\bper\s+(?:mwe|mw|kwe?)|$)/i.test(rawText);
  if (rawAlreadyScaled) return hasMwUnit && !hasKwUnit ? val / 1000 : val;
  // RT186-04: Support "$k/kW", "k$/kW" (* 1000), "$ Millions/MW", "M$/MW", "$M/MW" (* 1000)!
  if (
    hasKwUnit &&
    /(?:(?:[$€£¥₹₩]|usd|eur|gbp)\s*(?:k|thousands?)|(?:k|000s?)\s*[$€£¥₹₩])\s*\/\s*kwe?\b/i.test(label)
  ) {
    return val * 1000;
  }
  if (
    !hasKwUnit &&
    /(?:(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|chf|jpy|krw|cny|inr)\s*(?:mm?|millions?)|(?:mm?|millions?)\s*[$€£¥₹₩])\s*\/\s*(?:mwe|mw)\b/i.test(label)
  ) {
    return val * 1000;
  }
  if (hasMwUnit && !hasKwUnit) return val / 1000;
  return val;
}

function normalizeRateToPerMwh(val: number, label: string, rawText: string): number {
  // RT186-04: Check rawText unit independently BEFORE falling back to label so "$0.085/kWh" under "($/MWh)" converts cleanly!
  const checkUnit = (txt: string): "cents_kwh" | "ccy_kwh" | "mwh" | undefined => {
    const t = txt.toLowerCase();
    if (/(?:^|[\s\d(])(?:(?:us|eu|ca|au|uk)?[$€£]?\s*)?(?:cents?|pence|[cp¢])\s*\/\s*kwh\b/i.test(t)) return "cents_kwh";
    if (/\/\s*kwh\b|\bper\s+kwh\b/i.test(t)) return "ccy_kwh";
    if (/\/\s*mwh\b|\bper\s+mwh\b/i.test(t)) return "mwh";
    return undefined;
  };
  const unit = checkUnit(rawText) ?? checkUnit(label);
  if (unit === "cents_kwh") return val * 10;
  if (unit === "ccy_kwh") return val * 1000;
  return val;
}

function isRegulatedOrSovereignNuclearCounterparty(name: string): boolean {
  return /\b(?:lccc|low\s+carbon\s+contracts?\s+company|uk\s+rab|sizewell\s+c\s+rab|tva|tennessee\s+valley\s+authority|opg|ontario\s+power\s+generation|ieso|edf\s+sa|edf\s+regulated|kepco|khnp|doe\s+lpo|u\.?s\.?\s+government|federal\s+gsa|sovereign\s+(?:cfd|rab|treasury|ministry|guarantor))\b/i.test(
    name,
  );
}

function isInvestmentGradeRating(rating: string | undefined): boolean | undefined {
  if (!rating) return undefined;
  const cleaned = rating
    .replace(/\([^)]*\)/g, " ")
    .replace(/\b(?:stable|negative|positive|developing|watch|creditwatch|outlook|cw[\s-]*neg|cw[\s-]*pos)\b/gi, " ")
    .trim()
    .toUpperCase()
    .replace(/\s+/g, "");
  if (!cleaned || cleaned === "-" || cleaned === "—" || cleaned === "NR" || cleaned === "N/A" || cleaned === "UNRATED") {
    return undefined;
  }
  if (/^(?:SD|RD|D|BB[+-]?|B[+-]?|CCC[+-]?|CC|C|BA[123]|B[123]|CAA[123]?|CA)(?:\/|$)/.test(cleaned)) return false;
  if (/^(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?)(?:\/|$)/.test(cleaned)) return true;
  if (/^(?:AAA|AA[123]|A[123]|BAA[123])(?:\/|$)/.test(cleaned)) return true;
  return undefined;
}

function hasExplicitNuclearSmrSignal(corpus: string): boolean {
  // RT186-07: Normalize underscores in filenames/sheet names to spaces so "Nuclear_SMR_Model.xlsx" matches!
  const c = corpus.replace(/[_]+/g, " ").toLowerCase();
  const strongAnchor =
    /\b(?:nuclear\s+smr|small\s+modular\s+reactor|nuclear\s+power(?:\s+plant|\s+station|\s+project)?|nuclear\s+reactor|nuclear\s+uprate|reactor\s+restart|bwrx[\s-]*300|ap1000|natrium\s+reactor|xe[\s-]*100|epr\s+reactor|pressurized\s+water\s+reactor|boiling\s+water\s+reactor|molten\s+salt\s+reactor|haleu|enriched\s+uranium|nrc\s+(?:operating\s+)?license|nrc\s+col|decommissioning\s+trust\s+fund|\bndtf\b|45u\s+(?:nuclear|ptc)|section\s+45u|§\s*45u|zero[\s-]+emission\s+nuclear|spent\s+nuclear\s+fuel|hinkley\s+point|sizewell\s+c|crane\s+clean\s+energy|three\s+mile\s+island|susquehanna\s+nuclear|vogtle\s+nuclear|nuclear\s+island)\b/i.test(
      c,
    );
  if (!strongAnchor) return false;

  // RT186-07: Reject naval propulsion/submarines, uranium mining/ISR, nuclear medicine; allow coal-to-nuclear repowering!
  const isCoalToNuclear = /\b(?:coal[\s-]+to[\s-]+nuclear|(?:replac(?:e|ing)|repower(?:ing)?|retir(?:e|ing))\s+(?:a\s+|retiring\s+)?coal[\s-]+fired)\b/i.test(c);
  const nonNuclearExclusive =
    /\b(?:submarine|naval\s+nuclear|aircraft\s+carrier|nuclear\s+propulsion|uranium\s+mining|in[\s-]+situ\s+recovery|\bisr\b[\s\w]{0,20}uranium|nuclear\s+medicine|radiopharmaceutical|offshore\s+wind(?:\s+farm)?|onshore\s+wind|monopile|seabed\s+lease|lng\s+liquefaction|liquefaction\s+trains?|fsru\s+regasification|crude\s+oil\s+pipeline|upstream\s+e&p|lithium\s+brine|copper\s+smelter|solar\s+pv\s+utility|photovoltaic\s+module|telecom\s+tower\s+tenancy|toll\s+road\s+concession|aircraft\s+engine\s+lease)\b/i.test(
      c,
    ) || (!isCoalToNuclear && /\bcoal[\s-]+fired\b/i.test(c));
  if (nonNuclearExclusive) return false;
  return true;
}

type MetricKey = keyof ExtractedNuclearSmrData["metrics"];

function classifyMetricRow(label: string): MetricKey | undefined {
  const s = cleanLabel(label).toLowerCase();
  if (!s) return undefined;
  if (/^(?:total\s+offtakers?|total\s+buyers?|total\s+portfolio|grand\s+total|summary|notes?|assumptions?|covenant\s+minimum|target\s+threshold)$/i.test(s)) {
    return undefined;
  }

  // Reactor module / unit count
  if (/\b(?:(?:number\s+of\s+|total\s+)?(?:smr\s+|nuclear\s+)?(?:reactors?|reactor\s+modules?|reactor\s+units?)|smr\s+module\s+count|reactor\s+count)\b/.test(s) && !/\b(?:capacity|mwe|mwth|capex|cost|license|revenue)\b/.test(s)) {
    return "reactorCount";
  }

  // Unit electric capacity per reactor module (MWe)
  if (/\b(?:(?:unit|per[\s-]+(?:module|reactor|unit))\s+(?:net\s+)?(?:electric\s+)?(?:capacity|output|rating)|smr\s+module\s+(?:rating|capacity))\b/.test(s)) {
    return "unitElectricMwe";
  }

  // Thermal capacity (MWth)
  if (/\b(?:(?:total\s+|gross\s+|reactor\s+|nuclear\s+)?thermal\s+(?:capacity|output|power|rating))\b/.test(s) && !/\befficiency\b/.test(s)) {
    return "thermalCapacityMwth";
  }

  // Thermal-to-electric efficiency (%)
  if (/\b(?:thermal[\s-]+to[\s-]+electric\s+efficiency|(?:net\s+)?thermal\s+efficiency|plant\s+efficiency)\b/.test(s)) {
    return "thermalEfficiencyPct";
  }

  // Net electric nameplate capacity (MWe / MW / GWe)
  if (/\b(?:(?:total\s+|net\s+|installed\s+|baseload\s+|nuclear\s+|plant\s+)?(?:electric|nameplate|installed)\s+capacity|net\s+electric\s+output)\b/.test(s) && !/\b(?:factor|thermal|per\s+(?:module|reactor|unit)|capex|cost)\b/.test(s)) {
    return "electricCapacityMwe";
  }

  // Baseload capacity factor (%)
  if (/\b(?:(?:baseload\s+|nuclear\s+|plant\s+|net\s+|annual\s+)?(?:capacity\s+factor|ncf|availability\s+factor))\b/.test(s)) {
    return "capacityFactorPct";
  }

  // Annual net zero-carbon generation (TWh/GWh/MWh)
  if (/\b(?:annual\s+)?(?:net\s+)?(?:zero[\s-]+carbon\s+|baseload\s+|nuclear\s+|clean\s+)?(?:energy\s+)?(?:generation|output|production|electricity\s+output)\b/.test(s) && !/\b(?:revenue|price|tariff|credit|ptc|cost|share|%|mwe|mwth|electric\s+output$)\b/.test(s)) {
    return "annualGenerationTwh";
  }

  // Unit Overnight CapEx ($/kW or $/MWe)
  if (/\b(?:unit\s+(?:overnight\s+|nuclear\s+)?capex|(?:overnight\s+|nuclear\s+)?capex\s*(?:per|\/)\s*(?:kw|mwe|mw)|overnight\s+capital\s+cost\s*(?:per|\/)\s*(?:kw|mwe|mw))\b/.test(s)) {
    return "unitCapexPerKw";
  }

  // Total Overnight + IDC Project CapEx
  if (/\b(?:total\s+(?:overnight\s+|project\s+|nuclear\s+|all[\s-]+in\s+)?capex|total\s+overnight\s+(?:&|and|\+)\s*idc\s+costs?|total\s+project\s+costs?|total\s+uses(?:\s+of\s+funds)?|total\s+capital\s+cost)\b/.test(s) && !/\/\s*(?:kw|mwe|mw)|\bper\s+(?:kw|mwe|mw)\b/.test(s)) {
    return "totalOvernightCapex";
  }

  // CapEx stack components
  if (/\b(?:nuclear\s+island(?:\s*(?:&|and|\+)\s*(?:nsss|reactor))?|nsss\s*(?:&|and|\+)\s*nuclear\s+island|reactor\s+module\s+epc)\s*(?:capex|costs?)\b/.test(s) && !/\b(?:opex|o&m|operating)\b/.test(s)) {
    return "nuclearIslandCapex";
  }
  if (/\b(?:turbine\s+island(?:\s*(?:&|and|\+|\/)\s*bop)?|balance\s+of\s+plant|bop\s*(?:&|and|\+|\/)\s*(?:grid|switchyard|cooling))\s*(?:capex|costs?)\b/.test(s) && !/\b(?:opex|o&m|operating)\b/.test(s)) {
    return "turbineBopCapex";
  }
  if (/\b(?:(?:nrc\s+)?licensing(?:[\s,&+\/]+(?:owner'?s?'?|idc|contingency))+|(?:owner'?s?'?\s+costs?(?:[\s,&+\/]+(?:idc|licensing|contingency))?)|idc\s*(?:&|and|\+|\/)\s*(?:contingency|licensing)|(?:construction|project|epc)\s+contingency(?:\s*(?:&|and|\+|\/)\s*idc)?)\b/.test(s) && !/\b(?:opex|o&m|operating|insurance|debt\s+service)\b/.test(s)) {
    return "ownersIdcLicensingCapex";
  }

  // Sources of Funds
  if (/\b(?:total\s+(?:funding\s+)?sources(?:\s+of\s+funds)?|total\s+project\s+funding|total\s+financing\s+sources)\b/.test(s)) {
    return "totalFundingSources";
  }
  if (/\b(?:doe\s+lpo(?:\s+title\s*17)?\s+(?:senior\s+)?(?:debt|loan)|senior\s+(?:project\s+)?debt|project\s+(?:finance\s+)?debt|title\s*17\s+(?:loan|debt))\b/.test(s) && !/\b(?:service|dscr|llcr|coverage|ratio|rate|maturity|tenor|term|yrs?|years?)\b/.test(s)) {
    return "doeLpoSeniorDebt";
  }
  if (/\b(?:sponsor\s+equity(?:\s+commitment)?|shareholder\s+equity|common\s+equity|utility\s+equity)\b/.test(s) && !/\b(?:irr|return|multiple|tax\s+equity)\b/.test(s)) {
    return "sponsorEquity";
  }
  if (/\b(?:(?:48e|itc|tax)\s+equity|doe\s+(?:ardp\s+)?grant|government\s+(?:grant|co[\s-]+funding)|rab\s+construction\s+funding)\b/.test(s)) {
    return "itcGrantCoFunding";
  }

  // IRA §45U / §45Y PTC ($/MWh) — check BEFORE PPA strike price!
  if (/\b(?:(?:ira\s+)?(?:section\s+|§\s*)?(?:45u|45y)\s+(?:nuclear\s+|clean\s+electricity\s+)?(?:ptc|tax\s+credit|credit)|zero[\s-]+emission\s+nuclear\s+(?:ptc|credit)|nuclear\s+ptc)\b/.test(s) && !/\b(?:revenue|proceeds|total)\b/.test(s)) {
    return "ptc45uCreditPerMwh";
  }

  // 24/7 CFE PPA Strike Price / RAB Regulated Tariff ($/MWh)
  if (/\b(?:(?:24\/7\s+)?(?:cfe\s+|nuclear\s+|hyperscaler\s+)?ppa\s+(?:strike(?:\s+price)?|price|tariff|rate)|rab\s+(?:regulated\s+)?tariff|contracted\s+(?:baseload\s+|power\s+)?(?:strike\s+)?price)\b/.test(s) && !/\b(?:revenue|income|total|share|term|tenor)\b/.test(s)) {
    return "ppaStrikePricePerMwh";
  }

  // Contracted 24/7 CFE PPA / RAB Share (%)
  if (/\b(?:(?:contracted\s+)?(?:24\/7\s+)?(?:cfe\s+|nuclear\s+|rab\s+)?(?:ppa|offtake|regulated)\s+(?:share|coverage)|contracted\s+(?:generation|capacity|baseload)\s+(?:share|coverage))\b/.test(s) && !/\b(?:term|tenor|years?|yrs?)\b/.test(s)) {
    return "contractedPpaSharePct";
  }

  // NRC Operating License Remaining Term (check BEFORE PPA term!)
  if (/\b(?:nrc\s+(?:operating\s+)?license|operating\s+license|reactor\s+license)\s+(?:remaining\s+)?(?:term|tenor|life)\b/.test(s)) {
    return "nrcLicenseRemainingYrs";
  }

  // PPA / RAB Remaining Term (years)
  if (/\b(?:(?:24\/7\s+)?(?:cfe\s+|nuclear\s+|rab\s+)?(?:ppa|offtake|contract)\s+(?:remaining\s+|weighted[\s-]+average\s+)?(?:term|tenor|walt)|(?:weighted[\s-]+(?:average|avg\.?)|wa)\s+(?:remaining\s+)?ppa\s+(?:term|tenor))\b/.test(s)) {
    return "ppaRemainingTermYrs";
  }

  // Decommissioning Trust Fund (NDTF)
  if (/\b(?:(?:nuclear\s+)?decommissioning\s+trust\s+fund|ndtf)\s+(?:funded\s+)?(?:ratio|coverage|adequacy)\b/.test(s)) {
    return "ndtfFundedRatioPct";
  }
  if (/\b(?:(?:nuclear\s+)?decommissioning\s+trust\s+fund|ndtf)(?:\s+(?:balance|assets|value|fair\s+value))?\b/.test(s) && !/\b(?:liability|obligation|aro|cost\s+estimate|ratio|coverage|%)\b/.test(s)) {
    return "decommissioningFundBalance";
  }
  if (/\b(?:decommissioning\s+(?:liability|obligation|aro|cost\s+estimate)|nuclear\s+aro|asset\s+retirement\s+obligation)\b/.test(s)) {
    return "decommissioningLiability";
  }

  // Nuclear Fuel Cost ($/MWh)
  if (/\b(?:(?:nuclear\s+|uranium\s+|haleu\s+)?fuel(?:\s+cycle)?\s+cost)\b/.test(s) && /\/\s*(?:mwh|kwh)|\bper\s+(?:mwh|kwh)\b/i.test(s)) {
    return "nuclearFuelCostPerMwh";
  }

  // Annual Power + §45U/§45Y Revenue (RT186-02: require total/annual/nuclear/power/project/cfe/ppa qualifier & reject ancillary/deferred/ptc-only/$/MWh!)
  if (
    /\b(?:(?:total|annual)\s+(?:contracted\s+|nuclear\s+|project\s+|power\s+|cfe\s+|ppa\s+)?(?:power\s+)?revenue|total\s+power\s*(?:&|and|\+)\s*(?:45u|45y|ptc)\s+revenue|(?:contracted|nuclear|project|cfe|ppa)\s+(?:power\s+)?revenue)(?:\s*(?:&|and|\+)\s*(?:45u|45y|ptc))?\b/.test(s) &&
    !/\b(?:share|mix|%|pct|per\s+(?:mwh|kwh)|ancillary|capacity\s+market|steam|deferred|growth|tax\s+credit\s+revenue)\b|\/\s*(?:mwh|kwh)/i.test(s) &&
    !(/\bptc\s+revenue\b/i.test(s) && !/\bpower\s*(?:&|and|\+)\s*(?:45u|45y|ptc)\s+revenue\b/i.test(s))
  ) {
    return "annualPowerRevenue";
  }

  // Annual Nuclear O&M + Fuel + NRC Insurance Expense (RT186-02: require expense/costs noun on "operating" & reject income/cash flow/hours!)
  if (
    /\b(?:(?:total\s+)?(?:annual\s+)?(?:nuclear\s+)?(?:o&m|opex)(?:\s*(?:&|and|\+)\s*(?:fuel|insurance|nrc))?(?:\s+(?:expense|expenses|costs?))?|(?:total\s+)?(?:annual\s+)?(?:nuclear\s+)?operating\s+(?:expense|expenses|costs?))\b/.test(s) &&
    !/\/\s*(?:kw|mw|mwh|kwh)|\bper\s+(?:kw|mw|mwh|kwh)\b|\b(?:margin|ratio|%|income|profit|cash\s+flow|hours|days|license)\b/.test(s)
  ) {
    return "annualOmFuelExpense";
  }

  // Project CFADS
  if (/\b(?:(?:annual\s+)?(?:project\s+|nuclear\s+)?cfads|cash\s+flow\s+available\s+for\s+debt\s+service)\b/.test(s)) {
    return "projectCfads";
  }

  // Annual Senior Debt Service
  if (/\b(?:annual\s+(?:senior\s+)?debt\s+service|total\s+debt\s+service|scheduled\s+debt\s+service)\b/.test(s) && !/\b(?:reserve|dsra|coverage|ratio|dscr)\b/.test(s)) {
    return "annualDebtService";
  }

  // Project DSCR
  if (/\b(?:(?:project|nuclear|annual|min(?:imum)?|avg\.?|average)\s+)?(?:dscr|debt\s+service\s+coverage(?:\s+ratio)?)\b/.test(s) && !/\bcovenant\b|\block[\s-]*up\b|\bdefault\b|\btrigger\b/.test(s)) {
    return "projectDscr";
  }

  // LLCR
  if (/\b(?:(?:project|nuclear)\s+)?(?:llcr|loan\s+life\s+coverage(?:\s+ratio)?)\b/.test(s) && !/\bcovenant\b|\btrigger\b/.test(s)) {
    return "llcr";
  }

  // IG Offtaker Share (%)
  if (/\b(?:investment[\s-]*grade|\big\b)\s+(?:offtaker|buyer|counterparty|ppa)\s+(?:share|mix|coverage)\b/.test(s)) {
    return "igOfftakerSharePct";
  }

  return undefined;
}

const MONEY_KEYS = new Set<MetricKey>([
  "nuclearIslandCapex",
  "turbineBopCapex",
  "ownersIdcLicensingCapex",
  "totalOvernightCapex",
  "doeLpoSeniorDebt",
  "sponsorEquity",
  "itcGrantCoFunding",
  "totalFundingSources",
  "annualPowerRevenue",
  "annualOmFuelExpense",
  "projectCfads",
  "decommissioningFundBalance",
  "decommissioningLiability",
  "annualDebtService",
]);

const PCT_KEYS = new Set<MetricKey>([
  "thermalEfficiencyPct",
  "capacityFactorPct",
  "contractedPpaSharePct",
  "ndtfFundedRatioPct",
  "igOfftakerSharePct",
]);

function normalizeMetricValue(key: MetricKey, rawVal: number, label: string, rawText: string): number {
  if (key === "electricCapacityMwe" || key === "unitElectricMwe" || key === "thermalCapacityMwth") {
    return normalizePowerToMw(rawVal, label, rawText);
  }
  if (key === "annualGenerationTwh") {
    return normalizeGenerationToTwh(rawVal, label, rawText);
  }
  if (key === "unitCapexPerKw") {
    return normalizeUnitCapexToPerKw(rawVal, label, rawText);
  }
  if (key === "ppaStrikePricePerMwh" || key === "ptc45uCreditPerMwh" || key === "nuclearFuelCostPerMwh") {
    return normalizeRateToPerMwh(rawVal, label, rawText);
  }
  return rawVal;
}

function parseOfftakerScheduleSheet(
  sheet: XlsxSheetModel,
  bannerScale: number,
): { rows: NuclearSmrOfftakerRow[]; startRow: number; endRow: number } {
  const rows: NuclearSmrOfftakerRow[] = [];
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

  // RT186-10: Scan full sheet up to maxR (not capped at row 30) so single-sheet models with summary rows above find embedded offtaker tables!
  for (let r = 0; r < maxR; r++) {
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
      const cv = getCellValue(sheet.cells.get(`${colLetter(c)}${r + 1}`));
      const txt = typeof cv === "string" ? cleanLabel(cv) : "";
      const l = txt.toLowerCase();
      if (!l) continue;
      if (bCol < 0 && /\b(?:offtaker|counterparty|hyperscaler|power\s+buyer|buyer|customer|utility)\b/.test(l) && !/\bgroup\b/.test(l)) {
        bCol = c;
      } else if (gCol < 0 && /\b(?:buyer\s+group|parent|sponsor|group)\b/.test(l)) {
        gCol = c;
      } else if (rtCol < 0 && /\b(?:credit\s+rating|rating|s&p|moody|fitch)\b/.test(l)) {
        rtCol = c;
      } else if (mCol < 0 && /\b(?:allocated|contracted|capacity|volume)\b/.test(l) && /\b(?:mwe|gwe|mw|gw|kw)\b/.test(l)) {
        mCol = c;
        mTxt = txt;
      } else if (rvCol < 0 && /\b(?:annual\s+)?(?:ppa\s+|cfe\s+|contracted\s+)?revenue\b/.test(l)) {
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
    if (/^(?:total|combined\s+total|subtotal|grand\s+total|sum|portfolio\s+total|weighted\s+average|average|memo|notes?)\b/i.test(buyer)) {
      endRow = r;
      break;
    }

    const refs: NuclearSmrCellRef[] = [{ sheet: sheet.name, address: buyerAddr, label: buyer }];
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
    const isReg = isRegulatedOrSovereignNuclearCounterparty(`${buyer} ${buyerGroup}`);
    const parsedIg = isInvestmentGradeRating(creditRating);
    const isInvestmentGrade = parsedIg !== undefined ? parsedIg : isReg ? true : undefined;

    let allocatedMwe: number | undefined;
    if (mCell?.v !== undefined) {
      const n = parseRawNumeric(mCell.v);
      if (n !== undefined) {
        allocatedMwe = normalizePowerToMw(n, mwHeaderText, String(mCell.v));
        refs.push({ sheet: sheet.name, address: mCell.addr, label: `${buyer} MWe` });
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

    if (allocatedMwe === undefined && annualRevenue === undefined && allocationSharePct === undefined) {
      if (rows.length > 0) break;
      continue;
    }

    endRow = r;
    rows.push({
      buyer,
      buyerGroup,
      creditRating,
      isRegulatedOrSovereign: isReg,
      isInvestmentGrade,
      allocatedMwe,
      annualRevenue,
      allocationSharePct,
      remainingTermYrs,
      refs,
    });
  }

  return { rows, startRow: headerRow, endRow };
}

function parseWorkbookNuclearSmr(wb: XlsxWorkbookModel, currencyOverride?: string): ExtractedNuclearSmrData {
  let corpus = `${wb.fileName} `;
  let detectedCcy: string | undefined;
  let detectedPeriod: string | undefined;
  const formulaErrors: NuclearSmrCellRef[] = [];
  const metrics: ExtractedNuclearSmrData["metrics"] = {};
  const offtakers: NuclearSmrOfftakerRow[] = [];
  const warnings: string[] = [];

  for (const sheet of wb.sheets) {
    corpus += ` ${sheet.name} `;
    const maxR = Math.min(sheet.rowCount, 150);
    const maxC = Math.min(sheet.colCount, 16);
    for (let r = 0; r < maxR; r++) {
      for (let c = 0; c < maxC; c++) {
        const v = getCellValue(sheet.cells.get(`${colLetter(c)}${r + 1}`));
        if (typeof v === "string") {
          corpus += ` ${v}`;
          if (!detectedCcy) detectedCcy = detectCurrency(v);
          if (!detectedPeriod) detectedPeriod = detectPeriodLabel(v);
        }
      }
    }
  }

  if (!hasExplicitNuclearSmrSignal(corpus)) {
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
        "No explicit Nuclear-SMR, Reactor Uprate, NRC Operating License, or §45U/§45Y Nuclear PTC anchor detected in workbook.",
      ],
    };
  }

  const rankedSheets = [...wb.sheets].sort((a, b) => {
    const score = (n: string) => {
      const l = n.toLowerCase();
      if (/nuclear|smr|reactor|bwrx|ap1000|natrium|uprate/.test(l) && !/buyer|offtaker|counterpart/.test(l)) return 3;
      if (/model|summary|project|finance/.test(l)) return 2;
      return 1;
    };
    return score(b.name) - score(a.name);
  });

  for (const sheet of rankedSheets) {
    const bannerScale = detectSheetBannerScale(sheet);
    const maxR = Math.min(sheet.rowCount, 150);
    const maxC = Math.min(sheet.colCount, 16);

    for (let r = 0; r < maxR; r++) {
      for (let c = 0; c < maxC; c++) {
        const addr = `${colLetter(c)}${r + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const v = getCellValue(cell);
        if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR" || (typeof v === "string" && EXCEL_ERROR_RE.test(v))) {
          const rowLabelVal = getCellValue(sheet.cells.get(`A${r + 1}`));
          const lbl = typeof rowLabelVal === "string" ? cleanLabel(rowLabelVal) : addr;
          const errTag = typeof v === "string" && EXCEL_ERROR_RE.test(v) ? v : "EVAL_ERROR";
          formulaErrors.push({ sheet: sheet.name, address: addr, label: `${lbl} (${errTag})` });
        }
      }
    }

    const parsedSchedule = parseOfftakerScheduleSheet(sheet, bannerScale);
    let skipStart = -1;
    let skipEnd = -1;
    if (parsedSchedule.rows.length > 0 && offtakers.length === 0) {
      offtakers.push(...parsedSchedule.rows);
      skipStart = parsedSchedule.startRow;
      skipEnd = parsedSchedule.endRow;
    }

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

      for (let c = labelCol + 1; c < maxC; c++) {
        const addr = `${colLetter(c)}${r + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const v = getCellValue(cell);
        if (v === undefined || v === null || v === "") continue;
        if (typeof v === "string" && EXCEL_ERROR_RE.test(v.trim())) continue;
        const parsed = parseRawNumeric(v, { isPercent, isPercentFmt: cell.isPercentFmt, isMoney, moneyScale: rowScale });
        if (parsed === undefined) continue;
        metrics[key] = {
          value: normalizeMetricValue(key, parsed, labelText, String(v)),
          ref: { sheet: sheet.name, address: addr, label: labelText },
          label: labelText,
        };
        break;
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

function parsePdfNuclearSmr(pdf: PdfExtractionResult, currencyOverride?: string): ExtractedNuclearSmrData {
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

  if (!hasExplicitNuclearSmrSignal(corpus)) {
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
        "No explicit Nuclear-SMR, Reactor Uprate, NRC Operating License, or §45U/§45Y Nuclear PTC anchor detected in PDF.",
      ],
    };
  }

  const metrics: ExtractedNuclearSmrData["metrics"] = {};
  const offtakers: NuclearSmrOfftakerRow[] = [];
  const warnings: string[] = [];

  for (const tbl of pdf.tables) {
    const bannerScale = Number(tbl.bannerScale > 0n ? tbl.bannerScale : 1n);
    const firstHdr = (tbl.headers[0] ?? "").toLowerCase();
    const otherHdrs = tbl.headers.slice(1).map((h) => h.toLowerCase());
    if (
      offtakers.length === 0 &&
      /\b(?:offtaker|counterparty|hyperscaler|power\s+buyer|buyer)\b/.test(firstHdr) &&
      otherHdrs.some((h) => /\b(?:mwe|gwe|mw|gw|revenue|share|allocation)\b|%/.test(h))
    ) {
      for (const row of tbl.rows) {
        const buyer = cleanLabel(row.label);
        if (!buyer || /^(?:total|combined\s+total|subtotal|grand\s+total|sum)\b/i.test(buyer)) break;
        // RT186-06: Extract creditRating & buyerGroup from PDF offtaker tables too!
        let buyerGroup = buyer;
        let creditRating: string | undefined;
        let allocatedMwe: number | undefined;
        let annualRevenue: number | undefined;
        let allocationSharePct: number | undefined;
        let remainingTermYrs: number | undefined;
        for (const cell of row.cells) {
          const ch = (cell.colHeader ?? "").toLowerCase();
          if (/\b(?:buyer\s+group|parent|sponsor|group)\b/.test(ch)) {
            const g = cleanLabel(cell.rawText ?? "");
            if (g) buyerGroup = g;
          } else if (/\b(?:credit\s+rating|rating|s&p|moody|fitch)\b/.test(ch)) {
            const rt = cleanLabel(cell.rawText ?? "");
            if (rt) creditRating = rt;
          } else if (/\b(?:mwe|gwe|mw|gw|kw)\b/.test(ch) && allocatedMwe === undefined) {
            const n = parseRawNumeric(cell.rawText);
            if (n !== undefined) allocatedMwe = normalizePowerToMw(n, ch, cell.rawText);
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
        const isReg = isRegulatedOrSovereignNuclearCounterparty(`${buyer} ${buyerGroup}`);
        const parsedIg = isInvestmentGradeRating(creditRating);
        const isInvestmentGrade = parsedIg !== undefined ? parsedIg : isReg ? true : undefined;
        if (allocatedMwe !== undefined || annualRevenue !== undefined || allocationSharePct !== undefined) {
          offtakers.push({
            buyer,
            buyerGroup,
            creditRating,
            isRegulatedOrSovereign: isReg,
            isInvestmentGrade,
            allocatedMwe,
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
    const snipScale = detectBannerScaleFromText(nc.contextSnippet);
    const claimBannerScale = hasInlineSuffix || looksFullDollar ? 1 : snipScale > 1 ? snipScale : globalBannerScale;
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

function scoreToGrade(score: number): NuclearSmrMetrics["nuclearGrade"] {
  if (score >= 95) return "A+";
  if (score >= 85) return "A";
  if (score >= 75) return "B";
  if (score >= 65) return "C";
  if (score >= 50) return "D";
  return "F";
}

export function runNuclearSmrAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  options: NuclearSmrAuditOptions = {},
): NuclearSmrAuditReport {
  const isPdf = "tables" in source;
  const extracted = isPdf
    ? parsePdfNuclearSmr(source, options.currency)
    : parseWorkbookNuclearSmr(source, options.currency);

  const ccy = extracted.currency;
  const minCapacityFactorPct = options.minCapacityFactorPct ?? 90.0;
  const maxCapexPerKw = options.maxCapexPerKw ?? 7500;
  const explicitMaxCapexPerKw = options.maxCapexPerKw !== undefined;
  const minPpaSharePct = options.minPpaSharePct ?? 80.0;
  const minPpaTermYrs = options.minPpaTermYrs ?? 15.0;
  const minLicenseTermYrs = options.minLicenseTermYrs ?? 20.0;
  const minNdtfFundedPct = options.minNdtfFundedPct ?? 90.0;
  const minIgOfftakerPct = options.minIgOfftakerPct ?? 80.0;
  const minDscr = options.minDscr ?? 1.40;
  const minLlcr = options.minLlcr ?? 1.50;
  const maxSingleBuyerPct = options.maxSingleBuyerPct ?? 50.0;
  const mat = options.materiality ?? 10_000;
  const exactMode = options.materiality === 0;
  const moneyTol = (base: number, relPct: number): number =>
    exactMode ? 1e-6 : Math.max(mat, Math.abs(base) * relPct);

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
      metrics: { nuclearScore: 0, nuclearGrade: "F" },
      offtakers: [],
      checks: [],
      warnings: extracted.warnings,
    };
  }

  const m = extracted.metrics;
  const checks: NuclearSmrCheck[] = [];
  const warnings = [...extracted.warnings];
  let hardCap40 = false;

  const refList = (...pts: Array<MetricPoint | undefined>): NuclearSmrCellRef[] =>
    pts.flatMap((p) => (p?.ref ? [p.ref] : []));

  // 0A. Formula Error Gate (NUC-ERR)
  if (extracted.formulaErrors.length > 0) {
    hardCap40 = true;
    checks.push({
      id: "NUC-ERR",
      category: "Formula & Integrity Gate",
      title: "Zero Spreadsheet Formula Errors in Nuclear SMR / Power-Plant Model",
      status: "FAIL",
      expected: "0 errors",
      actual: `${extracted.formulaErrors.length} error(s)`,
      delta: `+${extracted.formulaErrors.length}`,
      detail: `Detected ${extracted.formulaErrors.length} formula error(s): ${extracted.formulaErrors.slice(0, 4).map((e) => `${e.sheet}!${e.address}`).join(", ")}.`,
      refs: extracted.formulaErrors.slice(0, 8),
    });
  }

  // 0B. Negative Physical / CapEx / NDTF / Coverage Gate (NUC-NEG)
  const negItems: Array<{ name: string; value: number; ref?: NuclearSmrCellRef }> = [];
  const nonNegKeys: Array<[MetricKey, string]> = [
    ["reactorCount", "Reactor Module Count"],
    ["unitElectricMwe", "Unit Electric Rating (MWe)"],
    ["thermalCapacityMwth", "Thermal Capacity (MWth)"],
    ["electricCapacityMwe", "Net Electric Capacity (MWe)"],
    ["thermalEfficiencyPct", "Thermal Efficiency (%)"],
    ["capacityFactorPct", "Baseload Capacity Factor (%)"],
    ["annualGenerationTwh", "Annual Net Generation (TWh)"],
    ["nuclearIslandCapex", "Nuclear Island CapEx"],
    ["turbineBopCapex", "Turbine / BoP CapEx"],
    ["ownersIdcLicensingCapex", "Owner's / Licensing / IDC CapEx"],
    ["totalOvernightCapex", "Total Overnight + IDC CapEx"],
    ["unitCapexPerKw", "Unit Overnight CapEx ($/kW)"],
    ["doeLpoSeniorDebt", "DOE LPO / Senior Debt"],
    ["sponsorEquity", "Sponsor Equity"],
    ["itcGrantCoFunding", "ITC / Grant Co-Funding"],
    ["totalFundingSources", "Total Funding Sources"],
    ["ptc45uCreditPerMwh", "IRA §45U/§45Y PTC ($/MWh)"],
    ["contractedPpaSharePct", "Contracted CFE PPA Share (%)"],
    ["ppaRemainingTermYrs", "PPA Remaining Term (Years)"],
    ["nrcLicenseRemainingYrs", "NRC Operating License Remaining Term (Years)"],
    ["annualPowerRevenue", "Annual Power + PTC Revenue"],
    ["nuclearFuelCostPerMwh", "Nuclear Fuel Cost ($/MWh)"],
    ["annualOmFuelExpense", "Annual O&M + Fuel Expense"],
    ["projectCfads", "Project CFADS"],
    ["decommissioningFundBalance", "NDTF Balance"],
    ["decommissioningLiability", "Decommissioning Liability (ARO)"],
    ["ndtfFundedRatioPct", "NDTF Funded Ratio (%)"],
    ["annualDebtService", "Annual Senior Debt Service"],
    ["projectDscr", "Project DSCR"],
    ["llcr", "LLCR"],
    ["igOfftakerSharePct", "IG Offtaker Share (%)"],
  ];
  for (const [k, label] of nonNegKeys) {
    const pt = m[k];
    if (pt && pt.value < 0) negItems.push({ name: label, value: pt.value, ref: pt.ref });
  }
  for (const row of extracted.offtakers) {
    if (row.allocatedMwe !== undefined && row.allocatedMwe < 0) {
      negItems.push({ name: `${row.buyer} Allocated MWe`, value: row.allocatedMwe, ref: row.refs[0] });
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
      id: "NUC-NEG",
      category: "Formula & Integrity Gate",
      title: "Non-Negative Reactor Physics, Overnight CapEx, NDTF, OpEx & Coverage Ratios",
      status: "FAIL",
      expected: ">= 0",
      actual: negItems.map((x) => `${x.name}: ${x.value}`).join("; "),
      detail: `Negative physical, CapEx, NDTF, offtaker, or coverage metric detected (${negItems.map((x) => x.name).join(", ")}).`,
      refs: negItems.flatMap((x) => (x.ref ? [x.ref] : [])),
    });
  }

  // 1. Reactor Physics & Baseload Generation (NUC-01A, NUC-01B, NUC-01C, NUC-01D)
  const electricMwe =
    m.electricCapacityMwe?.value ??
    (m.reactorCount && m.unitElectricMwe ? m.reactorCount.value * m.unitElectricMwe.value : undefined);

  if (m.reactorCount && m.unitElectricMwe && m.electricCapacityMwe) {
    const expMwe = m.reactorCount.value * m.unitElectricMwe.value;
    const actMwe = m.electricCapacityMwe.value;
    const tol = exactMode ? 1e-4 : Math.max(1.0, Math.abs(expMwe) * 0.005);
    const ok = Math.abs(actMwe - expMwe) <= tol;
    checks.push({
      id: "NUC-01D",
      category: "Reactor Physics & Baseload Generation",
      title: "Net Electric Capacity (MWe) = Reactor Modules × Unit Electric Rating (MWe)",
      status: ok ? "PASS" : "FAIL",
      expected: `${expMwe.toFixed(1)} MWe`,
      actual: `${actMwe.toFixed(1)} MWe`,
      delta: ok ? "0.0 MWe" : `${actMwe - expMwe >= 0 ? "+" : ""}${(actMwe - expMwe).toFixed(1)} MWe`,
      detail: ok
        ? `${m.reactorCount.value} module(s) × ${m.unitElectricMwe.value.toFixed(1)} MWe reconciles to ${actMwe.toFixed(1)} MWe.`
        : `Reported net electric capacity (${actMwe.toFixed(1)} MWe) breaks modules × rating (${expMwe.toFixed(1)} MWe).`,
      refs: refList(m.electricCapacityMwe, m.reactorCount, m.unitElectricMwe),
    });
  }

  const derivedThermEff =
    electricMwe !== undefined && m.thermalCapacityMwth && m.thermalCapacityMwth.value > 0
      ? (electricMwe / m.thermalCapacityMwth.value) * 100
      : undefined;
  const effectiveThermEff = m.thermalEfficiencyPct?.value ?? derivedThermEff;

  if (derivedThermEff !== undefined) {
    const repEff = m.thermalEfficiencyPct?.value;
    const tieOk = repEff === undefined || Math.abs(repEff - derivedThermEff) <= 0.5;
    const physOk = derivedThermEff >= 25.0 && derivedThermEff <= 55.0;
    const ok = tieOk && physOk;
    checks.push({
      id: "NUC-01A",
      category: "Reactor Physics & Baseload Generation",
      title: "Thermal-to-Electric Efficiency = Net MWe / Thermal MWth (25%–55% Carnot Band)",
      status: ok ? "PASS" : "FAIL",
      expected: repEff !== undefined ? `${derivedThermEff.toFixed(1)}%` : "25.0%–55.0%",
      actual: `${(repEff ?? derivedThermEff).toFixed(1)}%`,
      detail: !physOk
        ? `Derived thermal efficiency (${derivedThermEff.toFixed(1)}%) violates nuclear Rankine/Brayton physical bounds (25%–55%).`
        : !tieOk
          ? `Reported thermal efficiency (${repEff!.toFixed(1)}%) breaks MWe/MWth (${derivedThermEff.toFixed(1)}%).`
          : `Thermal-to-electric efficiency (${(repEff ?? derivedThermEff).toFixed(1)}%) reconciles within reactor thermodynamics.`,
      refs: refList(m.thermalEfficiencyPct, m.electricCapacityMwe, m.thermalCapacityMwth),
    });
  }

  const effectiveGenTwh =
    m.annualGenerationTwh?.value ??
    (electricMwe !== undefined && m.capacityFactorPct
      ? (electricMwe * 8.76 * (m.capacityFactorPct.value / 100)) / 1000
      : undefined);

  if (electricMwe !== undefined && electricMwe > 0 && m.capacityFactorPct && m.annualGenerationTwh) {
    const expTwh = (electricMwe * 8.76 * (m.capacityFactorPct.value / 100)) / 1000;
    const actTwh = m.annualGenerationTwh.value;
    const tol = exactMode ? 1e-3 : Math.max(0.05, Math.abs(expTwh) * 0.01);
    const ok = Math.abs(actTwh - expTwh) <= tol;
    checks.push({
      id: "NUC-01B",
      category: "Reactor Physics & Baseload Generation",
      title: "Annual Zero-Carbon Generation (TWh) = Net MWe × 8.760 hrs/yr × CF (%) / 1,000",
      status: ok ? "PASS" : "FAIL",
      expected: `${expTwh.toFixed(2)} TWh`,
      actual: `${actTwh.toFixed(2)} TWh`,
      delta: ok ? "0.00 TWh" : `${actTwh - expTwh >= 0 ? "+" : ""}${(actTwh - expTwh).toFixed(2)} TWh`,
      detail: ok
        ? `Annual generation (${actTwh.toFixed(2)} TWh) reconciles to ${electricMwe.toFixed(0)} MWe × 8.760 × ${m.capacityFactorPct.value.toFixed(1)}%.`
        : `Reported generation (${actTwh.toFixed(2)} TWh) breaks expected ${expTwh.toFixed(2)} TWh.`,
      refs: refList(m.annualGenerationTwh, m.electricCapacityMwe, m.capacityFactorPct),
    });
  }

  if (m.capacityFactorPct) {
    const cf = m.capacityFactorPct.value;
    const breach = Math.max(60, minCapacityFactorPct - 8.0);
    const status: NuclearSmrCheckStatus =
      cf > 100 || cf < breach ? "FAIL" : cf < minCapacityFactorPct ? "WATCH" : "PASS";
    checks.push({
      id: "NUC-01C",
      category: "Reactor Physics & Baseload Generation",
      title: `Baseload Nuclear Capacity Factor (>= ${minCapacityFactorPct.toFixed(1)}% / Outage Distress < ${breach.toFixed(1)}%)`,
      status,
      expected: `${minCapacityFactorPct.toFixed(1)}%–100.0%`,
      actual: `${cf.toFixed(1)}%`,
      detail:
        cf > 100
          ? `Invalid nuclear capacity factor (${cf.toFixed(1)}% > 100% physical maximum).`
          : status === "PASS"
            ? `Baseload capacity factor of ${cf.toFixed(1)}% meets institutional nuclear fleet standard (>= ${minCapacityFactorPct.toFixed(1)}%).`
            : `Baseload capacity factor (${cf.toFixed(1)}%) trails nuclear fleet benchmark (${minCapacityFactorPct.toFixed(1)}%).`,
      refs: refList(m.capacityFactorPct),
    });
  }

  // 2. Overnight CapEx Stack, $/kW & DOE LPO Funding (NUC-02A..E)
  const capexParts = [m.nuclearIslandCapex, m.turbineBopCapex, m.ownersIdcLicensingCapex].filter(
    (x): x is MetricPoint => x !== undefined,
  );
  if (capexParts.length >= 2 && m.totalOvernightCapex) {
    const sumCapex = capexParts.reduce((a, p) => a + p.value, 0);
    const repCapex = m.totalOvernightCapex.value;
    const ok = Math.abs(repCapex - sumCapex) <= moneyTol(sumCapex, 0.002);
    checks.push({
      id: "NUC-02A",
      category: "Overnight CapEx, $/kW & DOE LPO Funding",
      title: "Overnight CapEx Stack Sum (Nuclear Island + Turbine/BoP + Licensing/Owner's/IDC)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(sumCapex, ccy),
      actual: fmtMoney(repCapex, ccy),
      delta: ok ? fmtMoney(0, ccy) : fmtMoney(repCapex - sumCapex, ccy),
      detail: ok
        ? `CapEx components reconcile cleanly to Total Overnight + IDC CapEx (${fmtMoney(repCapex, ccy)}).`
        : `Total Overnight CapEx (${fmtMoney(repCapex, ccy)}) breaks component sum (${fmtMoney(sumCapex, ccy)}).`,
      refs: refList(m.totalOvernightCapex, ...capexParts),
    });
  }

  const derivedUnitCapexPerKw =
    m.totalOvernightCapex && electricMwe && electricMwe > 0
      ? m.totalOvernightCapex.value / (electricMwe * 1000)
      : undefined;
  const effectiveUnitCapexPerKw = m.unitCapexPerKw?.value ?? derivedUnitCapexPerKw;

  if (m.unitCapexPerKw && derivedUnitCapexPerKw !== undefined) {
    const tol = exactMode ? 1.0 : Math.max(25, Math.abs(derivedUnitCapexPerKw) * 0.01);
    const ok = Math.abs(m.unitCapexPerKw.value - derivedUnitCapexPerKw) <= tol;
    checks.push({
      id: "NUC-02D",
      category: "Overnight CapEx, $/kW & DOE LPO Funding",
      title: "Unit Overnight CapEx ($/kW) = Total Overnight CapEx / (Net MWe × 1,000)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtUnitRate(derivedUnitCapexPerKw, ccy, "kW"),
      actual: fmtUnitRate(m.unitCapexPerKw.value, ccy, "kW"),
      detail: ok
        ? `Reported unit CapEx (${fmtUnitRate(m.unitCapexPerKw.value, ccy, "kW")}) reconciles to Total Overnight CapEx / Net kWe.`
        : `Reported unit CapEx (${fmtUnitRate(m.unitCapexPerKw.value, ccy, "kW")}) breaks derived ${fmtUnitRate(derivedUnitCapexPerKw, ccy, "kW")}.`,
      refs: refList(m.unitCapexPerKw, m.totalOvernightCapex, m.electricCapacityMwe),
    });
  }

  if (effectiveUnitCapexPerKw !== undefined && effectiveUnitCapexPerKw > 0) {
    if (BENCHMARK_KW_CCY.has(ccy) || explicitMaxCapexPerKw) {
      const failCeiling = Math.max(maxCapexPerKw + 3000, maxCapexPerKw * 1.4);
      const status: NuclearSmrCheckStatus =
        effectiveUnitCapexPerKw > failCeiling ? "FAIL" : effectiveUnitCapexPerKw > maxCapexPerKw ? "WATCH" : "PASS";
      checks.push({
        id: "NUC-02C",
        category: "Overnight CapEx, $/kW & DOE LPO Funding",
        title: `Unit Nuclear Overnight CapEx (<= ${fmtUnitRate(maxCapexPerKw, ccy, "kW")} / FOAK Overrun > ${fmtUnitRate(failCeiling, ccy, "kW")})`,
        status,
        expected: `<= ${fmtUnitRate(maxCapexPerKw, ccy, "kW")}`,
        actual: fmtUnitRate(effectiveUnitCapexPerKw, ccy, "kW"),
        detail:
          status === "PASS"
            ? `Unit CapEx (${fmtUnitRate(effectiveUnitCapexPerKw, ccy, "kW")}) sits within bankable SMR/uprate benchmark.`
            : status === "WATCH"
              ? `Unit CapEx (${fmtUnitRate(effectiveUnitCapexPerKw, ccy, "kW")}) exceeds NOAK target (${fmtUnitRate(maxCapexPerKw, ccy, "kW")}); review FOAK contingency.`
              : `Severe nuclear FOAK CapEx overrun (${fmtUnitRate(effectiveUnitCapexPerKw, ccy, "kW")} > ${fmtUnitRate(failCeiling, ccy, "kW")}).`,
        refs: refList(m.unitCapexPerKw, m.totalOvernightCapex, m.electricCapacityMwe),
      });
    } else {
      warnings.push(
        `NUC-02C unit CapEx benchmark (${maxCapexPerKw}/kW) skipped for non-USD/EUR/GBP currency ${ccy}; pass --max-capex-kw to enforce in ${ccy}.`,
      );
    }
  }

  const fundParts = [m.doeLpoSeniorDebt, m.sponsorEquity, m.itcGrantCoFunding].filter(
    (x): x is MetricPoint => x !== undefined,
  );
  const derivedTotalFunding = fundParts.length >= 2 ? fundParts.reduce((a, b) => a + b.value, 0) : undefined;
  if (derivedTotalFunding !== undefined && m.totalFundingSources) {
    const repF = m.totalFundingSources.value;
    const ok = Math.abs(repF - derivedTotalFunding) <= moneyTol(derivedTotalFunding, 0.002);
    checks.push({
      id: "NUC-02E",
      category: "Overnight CapEx, $/kW & DOE LPO Funding",
      title: "Funding Stack Sum (DOE LPO Debt + Sponsor Equity + ITC/Grant) = Total Funding Sources",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(derivedTotalFunding, ccy),
      actual: fmtMoney(repF, ccy),
      delta: ok ? fmtMoney(0, ccy) : fmtMoney(repF - derivedTotalFunding, ccy),
      detail: ok
        ? `Funding stack components sum cleanly to Total Funding Sources (${fmtMoney(repF, ccy)}).`
        : `Sources & Uses funding plug: Total Funding Sources (${fmtMoney(repF, ccy)}) breaks component sum (${fmtMoney(derivedTotalFunding, ccy)}).`,
      refs: refList(m.totalFundingSources, ...fundParts),
    });
  }
  const totalFunding = m.totalFundingSources?.value ?? derivedTotalFunding;

  if (m.totalOvernightCapex && totalFunding !== undefined) {
    const capex = m.totalOvernightCapex.value;
    const tol = moneyTol(capex, 0.002);
    const ok = Math.abs(totalFunding - capex) <= tol && totalFunding >= capex - tol;
    checks.push({
      id: "NUC-02B",
      category: "Overnight CapEx, $/kW & DOE LPO Funding",
      title: "Sources & Uses Tie: Total Funding Sources Reconciles to Total Overnight CapEx",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(capex, ccy),
      actual: fmtMoney(totalFunding, ccy),
      delta: ok ? fmtMoney(0, ccy) : fmtMoney(totalFunding - capex, ccy),
      detail: ok
        ? `Total funding sources (${fmtMoney(totalFunding, ccy)}) fully cover Total Overnight CapEx (${fmtMoney(capex, ccy)}).`
        : `Unfunded nuclear CapEx gap: ${fmtMoney(totalFunding, ccy)} sources vs ${fmtMoney(capex, ccy)} CapEx.`,
      refs: refList(m.totalFundingSources, m.totalOvernightCapex, ...fundParts),
    });
  }

  // 3. 24/7 CFE PPA + IRA §45U/§45Y PTC Revenue & CFADS (NUC-03A, NUC-03B, NUC-03C, NUC-03D)
  if (m.ptc45uCreditPerMwh) {
    const ptc = m.ptc45uCreditPerMwh.value;
    if (ccy === "USD") {
      // RT186-05: Differentiate IRA §45U ($16.50/MWh inflation-adj ceiling + gross-receipts phase-out note > $45/MWh) vs §45Y ($35.00/MWh)!
      const is45uExplicit = /\b45u\b|zero[\s-]+emission\s+nuclear/i.test(m.ptc45uCreditPerMwh.label ?? "") && !/\b45y\b/i.test(m.ptc45uCreditPerMwh.label ?? "");
      const cap = is45uExplicit ? 16.5 : 35.0;
      const ok = ptc >= 0 && ptc <= cap;
      checks.push({
        id: "NUC-03C",
        category: "24/7 CFE PPA, §45U/§45Y PTC & CFADS",
        title: is45uExplicit
          ? "IRA §45U Zero-Emission Nuclear PTC Within Statutory Ceiling (<= $16.50/MWh)"
          : "IRA §45U / §45Y Nuclear PTC Rate Within Statutory Ceiling (<= $35.00/MWh)",
        status: ok ? "PASS" : "FAIL",
        expected: `<= $${cap.toFixed(2)}/MWh`,
        actual: fmtUnitRate(ptc, ccy, "MWh"),
        detail: ok
          ? `Modeled Nuclear PTC (${fmtUnitRate(ptc, ccy, "MWh")}) sits within statutory ${is45uExplicit ? "§45U" : "§45U/§45Y"} credit cap.`
          : `Modeled Nuclear PTC (${fmtUnitRate(ptc, ccy, "MWh")}) exceeds statutory ${is45uExplicit ? "§45U ($16.50/MWh)" : "§45Y ($35.00/MWh)"} ceiling.`,
        refs: refList(m.ptc45uCreditPerMwh),
      });
      if (is45uExplicit && ok && ptc > 0 && m.ppaStrikePricePerMwh && m.ppaStrikePricePerMwh.value > 45.0) {
        warnings.push(
          `IRA §45U phase-out note: modeled §45U credit (${fmtUnitRate(ptc, ccy, "MWh")}) with PPA strike ${fmtUnitRate(m.ppaStrikePricePerMwh.value, ccy, "MWh")} > $45/MWh gross-receipts phase-out threshold; verify §45U(b)(2) eligibility or §45Y classification.`,
        );
      }
    }
  }

  if (effectiveGenTwh !== undefined && m.ppaStrikePricePerMwh && m.annualPowerRevenue) {
    const share = (m.contractedPpaSharePct?.value ?? 100) / 100;
    const ptcRate = m.ptc45uCreditPerMwh?.value ?? 0;
    const expectedContractedRev = effectiveGenTwh * 1e6 * (m.ppaStrikePricePerMwh.value * share + ptcRate);
    const actualRev = m.annualPowerRevenue.value;
    const tol = exactMode ? Math.max(1e-6, Math.abs(expectedContractedRev) * 0.0001) : moneyTol(expectedContractedRev, 0.015);
    let ok = Math.abs(actualRev - expectedContractedRev) <= tol;
    let detailNote = "";
    // RT186-05: When share < 100%, uncontracted merchant output (1 - share) can earn positive merchant power revenue up to 100% PPA-equivalent!
    if (!ok && share < 0.999 && share > 0) {
      const maxWithMerchant = effectiveGenTwh * 1e6 * (m.ppaStrikePricePerMwh.value + ptcRate) + tol;
      if (actualRev >= expectedContractedRev - tol && actualRev <= maxWithMerchant) {
        ok = true;
        const impliedMerchantRev = actualRev - expectedContractedRev;
        detailNote = ` Includes ~${fmtMoney(impliedMerchantRev, ccy)} implied merchant revenue on ${((1 - share) * 100).toFixed(1)}% uncontracted output.`;
      }
    }
    checks.push({
      id: "NUC-03A",
      category: "24/7 CFE PPA, §45U/§45Y PTC & CFADS",
      title: "Annual Nuclear Power + PTC Revenue = TWh × 1M MWh × (PPA Strike × Share + §45U/Y PTC)",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(expectedContractedRev, ccy),
      actual: fmtMoney(actualRev, ccy),
      delta: ok ? fmtMoney(0, ccy) : fmtMoney(actualRev - expectedContractedRev, ccy),
      detail: ok
        ? `Annual nuclear revenue (${fmtMoney(actualRev, ccy)}) reconciles cleanly to TWh × (PPA strike × share + PTC).${detailNote}`
        : `Reported annual revenue (${fmtMoney(actualRev, ccy)}) breaks expected ${fmtMoney(expectedContractedRev, ccy)}.`,
      refs: refList(m.annualPowerRevenue, m.annualGenerationTwh, m.ppaStrikePricePerMwh, m.ptc45uCreditPerMwh, m.contractedPpaSharePct),
    });
  }

  // RT186-09: NUC-03D — Verify Annual O&M + Fuel Expense covers nuclear fuel cycle cost alone (TWh × 1M × $/MWh)
  if (effectiveGenTwh !== undefined && effectiveGenTwh > 0 && m.nuclearFuelCostPerMwh && m.nuclearFuelCostPerMwh.value > 0 && m.annualOmFuelExpense) {
    const minFuelExpense = effectiveGenTwh * 1e6 * m.nuclearFuelCostPerMwh.value;
    const actualOmFuel = m.annualOmFuelExpense.value;
    const ok = actualOmFuel + moneyTol(minFuelExpense, 0.01) >= minFuelExpense;
    checks.push({
      id: "NUC-03D",
      category: "24/7 CFE PPA, §45U/§45Y PTC & CFADS",
      title: "Annual Nuclear O&M + Fuel Expense >= Implied Uranium/HALEU Fuel Cost (TWh × 1M × $/MWh)",
      status: ok ? "PASS" : "FAIL",
      expected: `>= ${fmtMoney(minFuelExpense, ccy)}`,
      actual: fmtMoney(actualOmFuel, ccy),
      delta: ok ? fmtMoney(0, ccy) : fmtMoney(actualOmFuel - minFuelExpense, ccy),
      detail: ok
        ? `Annual O&M + Fuel (${fmtMoney(actualOmFuel, ccy)}) covers implied fuel-cycle cost (${fmtMoney(minFuelExpense, ccy)} at ${fmtUnitRate(m.nuclearFuelCostPerMwh.value, ccy, "MWh")}).`
        : `Understated nuclear OpEx: Annual O&M + Fuel (${fmtMoney(actualOmFuel, ccy)}) is BELOW fuel cost alone (${fmtMoney(minFuelExpense, ccy)}).`,
      refs: refList(m.annualOmFuelExpense, m.nuclearFuelCostPerMwh, m.annualGenerationTwh),
    });
  }

  if (m.annualPowerRevenue && m.annualOmFuelExpense && m.projectCfads) {
    const expectedCfads = m.annualPowerRevenue.value - m.annualOmFuelExpense.value;
    const actualCfads = m.projectCfads.value;
    const ok = Math.abs(actualCfads - expectedCfads) <= moneyTol(expectedCfads, 0.01);
    checks.push({
      id: "NUC-03B",
      category: "24/7 CFE PPA, §45U/§45Y PTC & CFADS",
      title: "Project CFADS = Annual Nuclear Power + PTC Revenue − Annual O&M & Fuel Expense",
      status: ok ? "PASS" : "FAIL",
      expected: fmtMoney(expectedCfads, ccy),
      actual: fmtMoney(actualCfads, ccy),
      delta: ok ? fmtMoney(0, ccy) : fmtMoney(actualCfads - expectedCfads, ccy),
      detail: ok
        ? `Project CFADS (${fmtMoney(actualCfads, ccy)}) reconciles cleanly to Power Revenue minus O&M/Fuel.`
        : `Project CFADS (${fmtMoney(actualCfads, ccy)}) breaks Power Revenue − O&M/Fuel (${fmtMoney(expectedCfads, ccy)}).`,
      refs: refList(m.projectCfads, m.annualPowerRevenue, m.annualOmFuelExpense),
    });
  }

  // 4. PPA Share, PPA Term, NRC License Tail & NDTF Adequacy (NUC-04A..D)
  if (m.contractedPpaSharePct) {
    const share = m.contractedPpaSharePct.value;
    const breach = Math.max(30, minPpaSharePct - 15.0);
    const status: NuclearSmrCheckStatus =
      share > 100 || share < breach ? "FAIL" : share < minPpaSharePct ? "WATCH" : "PASS";
    checks.push({
      id: "NUC-04D",
      category: "PPA Tenor, NRC License & NDTF Adequacy",
      title: `Contracted 24/7 CFE PPA / RAB Share (>= ${minPpaSharePct.toFixed(1)}% / Merchant Breach < ${breach.toFixed(1)}%)`,
      status,
      expected: `${minPpaSharePct.toFixed(1)}%–100.0%`,
      actual: `${share.toFixed(1)}%`,
      detail:
        share > 100
          ? `Invalid contracted PPA share (${share.toFixed(1)}% > 100%).`
          : status === "PASS"
            ? `${share.toFixed(1)}% of baseload output is contracted under 24/7 CFE PPA or regulated RAB.`
            : `Elevated merchant power price risk: only ${share.toFixed(1)}% contracted vs ${minPpaSharePct.toFixed(1)}% floor.`,
      refs: refList(m.contractedPpaSharePct),
    });
  }

  if (m.ppaRemainingTermYrs) {
    const term = m.ppaRemainingTermYrs.value;
    const breach = Math.max(5, minPpaTermYrs - 5.0);
    const status: NuclearSmrCheckStatus = term < breach ? "FAIL" : term < minPpaTermYrs ? "WATCH" : "PASS";
    checks.push({
      id: "NUC-04A",
      category: "PPA Tenor, NRC License & NDTF Adequacy",
      title: `24/7 CFE PPA / RAB Remaining Term (>= ${minPpaTermYrs.toFixed(1)} yrs / Debt-Tail Mismatch < ${breach.toFixed(1)} yrs)`,
      status,
      expected: `>= ${minPpaTermYrs.toFixed(1)} yrs`,
      actual: `${term.toFixed(1)} yrs`,
      detail:
        status === "PASS"
          ? `PPA remaining term (${term.toFixed(1)} yrs) covers project-finance debt amortization.`
          : `Short PPA remaining term (${term.toFixed(1)} yrs) creates merchant tail exposure.`,
      refs: refList(m.ppaRemainingTermYrs),
    });
  }

  if (m.nrcLicenseRemainingYrs) {
    const lic = m.nrcLicenseRemainingYrs.value;
    const breach = Math.max(10, minLicenseTermYrs - 5.0);
    const shorterThanPpa = m.ppaRemainingTermYrs !== undefined && lic < m.ppaRemainingTermYrs.value;
    const status: NuclearSmrCheckStatus =
      shorterThanPpa || lic < breach ? "FAIL" : lic < minLicenseTermYrs ? "WATCH" : "PASS";
    checks.push({
      id: "NUC-04B",
      category: "PPA Tenor, NRC License & NDTF Adequacy",
      title: `NRC Operating License Remaining Term (>= ${minLicenseTermYrs.toFixed(1)} yrs & >= PPA Term)`,
      status,
      expected: `>= ${minLicenseTermYrs.toFixed(1)} yrs`,
      actual: `${lic.toFixed(1)} yrs`,
      detail: shorterThanPpa
        ? `CRITICAL: NRC operating license (${lic.toFixed(1)} yrs) expires BEFORE PPA term (${m.ppaRemainingTermYrs!.value.toFixed(1)} yrs).`
        : status === "PASS"
          ? `NRC operating license (${lic.toFixed(1)} yrs) provides ample baseload asset-life runway.`
          : `NRC license remaining term (${lic.toFixed(1)} yrs) falls below ${minLicenseTermYrs.toFixed(1)}-yr benchmark.`,
      refs: refList(m.nrcLicenseRemainingYrs, m.ppaRemainingTermYrs),
    });
  }

  const derivedNdtfPct =
    m.decommissioningFundBalance && m.decommissioningLiability && m.decommissioningLiability.value > 0
      ? (m.decommissioningFundBalance.value / m.decommissioningLiability.value) * 100
      : undefined;
  // RT186-03: Normalize unformatted overfunded NDTF decimal ratio (e.g. 1.05 -> 105.0% when Fund/ARO confirms 105%)!
  const rawNdtfVal = m.ndtfFundedRatioPct?.value;
  const normalizedRepNdtf =
    rawNdtfVal !== undefined &&
    rawNdtfVal > 1 &&
    rawNdtfVal <= 2.5 &&
    (derivedNdtfPct === undefined || Math.abs(rawNdtfVal * 100 - derivedNdtfPct) <= 2.0)
      ? rawNdtfVal * 100
      : rawNdtfVal;
  const effectiveNdtfPct = normalizedRepNdtf ?? derivedNdtfPct;

  if (effectiveNdtfPct !== undefined) {
    const tieBroken = derivedNdtfPct !== undefined && normalizedRepNdtf !== undefined && Math.abs(normalizedRepNdtf - derivedNdtfPct) > 1.0;
    const breach = Math.max(50, minNdtfFundedPct - 15.0);
    const status: NuclearSmrCheckStatus =
      tieBroken || effectiveNdtfPct < breach ? "FAIL" : effectiveNdtfPct < minNdtfFundedPct ? "WATCH" : "PASS";
    checks.push({
      id: "NUC-04C",
      category: "PPA Tenor, NRC License & NDTF Adequacy",
      title: `Nuclear Decommissioning Trust Fund (NDTF) Adequacy (>= ${minNdtfFundedPct.toFixed(1)}% / Underfunded < ${breach.toFixed(1)}%)`,
      status,
      expected: tieBroken ? `${derivedNdtfPct!.toFixed(1)}%` : `>= ${minNdtfFundedPct.toFixed(1)}%`,
      actual: `${effectiveNdtfPct.toFixed(1)}%`,
      detail: tieBroken
        ? `Reported NDTF funded ratio (${effectiveNdtfPct.toFixed(1)}%) breaks Fund Balance / Decommissioning ARO (${derivedNdtfPct!.toFixed(1)}%).`
        : status === "PASS"
          ? `Nuclear Decommissioning Trust Fund is ${effectiveNdtfPct.toFixed(1)}% funded, clearing NRC 10 CFR 50.75 adequacy.`
          : `Underfunded NDTF (${effectiveNdtfPct.toFixed(1)}% vs ${minNdtfFundedPct.toFixed(1)}% floor) requires additional annual cash contributions.`,
      refs: refList(m.ndtfFundedRatioPct, m.decommissioningFundBalance, m.decommissioningLiability),
    });
  }

  // 5. Debt Coverage (DSCR & LLCR) (NUC-05A, NUC-05B, NUC-05C)
  const derivedDscr =
    m.projectCfads && m.annualDebtService && m.annualDebtService.value > 0
      ? m.projectCfads.value / m.annualDebtService.value
      : undefined;
  const effectiveDscr = m.projectDscr?.value ?? derivedDscr;

  if (m.projectDscr && derivedDscr !== undefined) {
    const ok = Math.abs(m.projectDscr.value - derivedDscr) <= 0.03;
    checks.push({
      id: "NUC-05A",
      category: "Project Debt Coverage (DSCR & LLCR)",
      title: "Project DSCR = Project CFADS / Annual Senior Debt Service",
      status: ok ? "PASS" : "FAIL",
      expected: `${derivedDscr.toFixed(2)}x`,
      actual: `${m.projectDscr.value.toFixed(2)}x`,
      delta: ok ? "0.00x" : `${m.projectDscr.value - derivedDscr >= 0 ? "+" : ""}${(m.projectDscr.value - derivedDscr).toFixed(2)}x`,
      detail: ok
        ? `Project DSCR (${m.projectDscr.value.toFixed(2)}x) reconciles to CFADS / Annual Debt Service.`
        : `Reported Project DSCR (${m.projectDscr.value.toFixed(2)}x) breaks CFADS / Annual Debt Service (${derivedDscr.toFixed(2)}x).`,
      refs: refList(m.projectDscr, m.projectCfads, m.annualDebtService),
    });
  }

  if (effectiveDscr !== undefined) {
    const breach = Math.max(1.0, minDscr - 0.25);
    const status: NuclearSmrCheckStatus = effectiveDscr < breach ? "FAIL" : effectiveDscr < minDscr ? "WATCH" : "PASS";
    checks.push({
      id: "NUC-05B",
      category: "Project Debt Coverage (DSCR & LLCR)",
      title: `Nuclear Project DSCR Covenant (>= ${minDscr.toFixed(2)}x / Default Breach < ${breach.toFixed(2)}x)`,
      status,
      expected: `>= ${minDscr.toFixed(2)}x`,
      actual: `${effectiveDscr.toFixed(2)}x`,
      detail:
        status === "PASS"
          ? `Project DSCR (${effectiveDscr.toFixed(2)}x) clears DOE LPO / project-finance covenant (>= ${minDscr.toFixed(2)}x).`
          : `Project DSCR (${effectiveDscr.toFixed(2)}x) falls below nuclear project-finance threshold (${minDscr.toFixed(2)}x).`,
      refs: refList(m.projectDscr, m.projectCfads, m.annualDebtService),
    });
  }

  if (m.llcr) {
    const llcr = m.llcr.value;
    const breach = Math.max(1.0, minLlcr - 0.30);
    const status: NuclearSmrCheckStatus = llcr < breach ? "FAIL" : llcr < minLlcr ? "WATCH" : "PASS";
    checks.push({
      id: "NUC-05C",
      category: "Project Debt Coverage (DSCR & LLCR)",
      title: `Loan Life Coverage Ratio (LLCR >= ${minLlcr.toFixed(2)}x / Hard Breach < ${breach.toFixed(2)}x)`,
      status,
      expected: `>= ${minLlcr.toFixed(2)}x`,
      actual: `${llcr.toFixed(2)}x`,
      detail:
        status === "PASS"
          ? `LLCR (${llcr.toFixed(2)}x) demonstrates strong NPV debt-life coverage.`
          : `LLCR (${llcr.toFixed(2)}x) falls below nuclear lender covenant (${minLlcr.toFixed(2)}x).`,
      refs: refList(m.llcr),
    });
  }

  // 6. CFE Offtaker Schedule (NUC-06A, NUC-06B, NUC-06C)
  let derivedIgSharePct: number | undefined;
  let maxSingleBuyerSharePct: number | undefined;
  let maxSingleBuyerName: string | undefined;
  let maxSingleBuyerRegulated: boolean | undefined;

  if (extracted.offtakers.length > 0) {
    const totalSchedMw = extracted.offtakers.reduce((a, r) => a + (r.allocatedMwe ?? 0), 0);
    const hasMw = extracted.offtakers.some((r) => r.allocatedMwe !== undefined);
    const totalSchedRev = extracted.offtakers.reduce((a, r) => a + (r.annualRevenue ?? 0), 0);
    const hasRev = extracted.offtakers.some((r) => r.annualRevenue !== undefined);
    const totalSchedShare = extracted.offtakers.reduce((a, r) => a + (r.allocationSharePct ?? 0), 0);
    const hasShare = extracted.offtakers.some((r) => r.allocationSharePct !== undefined);

    if (hasMw && electricMwe !== undefined && electricMwe > 0) {
      const expectedContractedMw = electricMwe * ((m.contractedPpaSharePct?.value ?? 100) / 100);
      const tol = exactMode ? 1e-6 : Math.max(5.0, expectedContractedMw * 0.02);
      const ok =
        Math.abs(totalSchedMw - expectedContractedMw) <= tol ||
        Math.abs(totalSchedMw - electricMwe) <= (exactMode ? 1e-6 : Math.max(5.0, electricMwe * 0.02));
      checks.push({
        id: "NUC-06A",
        category: "CFE Offtaker Credit & Concentration",
        title: "24/7 CFE Offtaker Schedule Allocated MWe Reconciles to Contracted Capacity",
        status: ok ? "PASS" : "FAIL",
        expected: `${expectedContractedMw.toFixed(1)} MWe`,
        actual: `${totalSchedMw.toFixed(1)} MWe`,
        delta: ok ? "0.0 MWe" : `${totalSchedMw - expectedContractedMw >= 0 ? "+" : ""}${(totalSchedMw - expectedContractedMw).toFixed(1)} MWe`,
        detail: ok
          ? `Offtaker schedule sums to ${totalSchedMw.toFixed(1)} MWe across ${extracted.offtakers.length} counterparties.`
          : `Offtaker MWe sum (${totalSchedMw.toFixed(1)} MWe) breaks contracted capacity (${expectedContractedMw.toFixed(1)} MWe).`,
        refs: extracted.offtakers.flatMap((o) => o.refs.slice(0, 1)).slice(0, 8),
      });
    } else if (hasRev && m.annualPowerRevenue) {
      const repRev = m.annualPowerRevenue.value;
      const ok = Math.abs(totalSchedRev - repRev) <= moneyTol(repRev, 0.02);
      checks.push({
        id: "NUC-06A",
        category: "CFE Offtaker Credit & Concentration",
        title: "24/7 CFE Offtaker Schedule Revenue Reconciles to Annual Power Revenue",
        status: ok ? "PASS" : "FAIL",
        expected: fmtMoney(repRev, ccy),
        actual: fmtMoney(totalSchedRev, ccy),
        detail: ok
          ? `Offtaker revenue schedule sums to ${fmtMoney(totalSchedRev, ccy)}.`
          : `Offtaker revenue sum (${fmtMoney(totalSchedRev, ccy)}) breaks annual power revenue (${fmtMoney(repRev, ccy)}).`,
        refs: extracted.offtakers.flatMap((o) => o.refs.slice(0, 1)).slice(0, 8),
      });
    } else if (hasShare) {
      const targetPct = m.contractedPpaSharePct?.value ?? 100;
      const tolPct = exactMode ? 1e-4 : 2.0;
      const ok = Math.abs(totalSchedShare - 100) <= tolPct || Math.abs(totalSchedShare - targetPct) <= tolPct;
      checks.push({
        id: "NUC-06A",
        category: "CFE Offtaker Credit & Concentration",
        title: "Offtaker Allocation Shares Reconcile to 100% / Contracted Share",
        status: ok ? "PASS" : "FAIL",
        expected: `${targetPct.toFixed(1)}%`,
        actual: `${totalSchedShare.toFixed(1)}%`,
        detail: ok
          ? `Offtaker share schedule sums to ${totalSchedShare.toFixed(1)}%.`
          : `Offtaker share sum (${totalSchedShare.toFixed(1)}%) fails to reconcile to 100% or contracted share.`,
        refs: extracted.offtakers.flatMap((o) => o.refs.slice(0, 1)).slice(0, 8),
      });
    }

    const byGroup = new Map<string, { weight: number; regulated: boolean; refs: NuclearSmrCellRef[] }>();
    let igWeight = 0;
    let totalWeight = 0;
    let anyRatingOrReg = false;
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
        const w = hasMw && totalSchedMw > 0 ? (row.allocatedMwe ?? 0) : hasRev && totalSchedRev > 0 ? (row.annualRevenue ?? 0) : (row.allocationSharePct ?? 0);
        if (w > 0) {
          totalWeight += w;
          if (row.isInvestmentGrade !== undefined || row.creditRating !== undefined || row.isRegulatedOrSovereign) {
            anyRatingOrReg = true;
          }
          if (row.isInvestmentGrade === true) igWeight += w;
        }
        const gKey = row.buyerGroup.toLowerCase();
        const prev = byGroup.get(gKey);
        if (prev) {
          prev.weight += w;
          prev.regulated = prev.regulated && row.isRegulatedOrSovereign;
          prev.refs.push(...row.refs.slice(0, 1));
        } else {
          byGroup.set(gKey, { weight: w, regulated: row.isRegulatedOrSovereign, refs: [...row.refs.slice(0, 1)] });
        }
      }
      if (anyRatingOrReg && totalWeight > 0) derivedIgSharePct = (igWeight / totalWeight) * 100;

      let topNonRegPct = 0;
      let topNonRegName = "";
      let topNonRegRefs: NuclearSmrCellRef[] = [];
      let topAllPct = 0;
      let topAllName = "";
      let topAllReg = false;
      let topAllRefs: NuclearSmrCellRef[] = [];

      for (const [gKey, info] of byGroup.entries()) {
        const pct = (info.weight / denom) * 100;
        const displayName = extracted.offtakers.find((o) => o.buyerGroup.toLowerCase() === gKey)?.buyerGroup ?? gKey;
        if (pct > topAllPct) {
          topAllPct = pct;
          topAllName = displayName;
          topAllReg = info.regulated;
          topAllRefs = info.refs;
        }
        if (!info.regulated && pct > topNonRegPct) {
          topNonRegPct = pct;
          topNonRegName = displayName;
          topNonRegRefs = info.refs;
        }
      }

      if (topNonRegPct > 0) {
        maxSingleBuyerSharePct = topNonRegPct;
        maxSingleBuyerName = topNonRegName;
        maxSingleBuyerRegulated = false;
        const severe = Math.max(maxSingleBuyerPct + 15, 65);
        const status: NuclearSmrCheckStatus =
          topNonRegPct > severe ? "FAIL" : topNonRegPct > maxSingleBuyerPct ? "WATCH" : "PASS";
        checks.push({
          id: "NUC-06C",
          category: "CFE Offtaker Credit & Concentration",
          title: `Max Single Corporate Offtaker Concentration (<= ${maxSingleBuyerPct.toFixed(1)}% / Severe > ${severe.toFixed(1)}%)`,
          status,
          expected: `<= ${maxSingleBuyerPct.toFixed(1)}%`,
          actual: `${topNonRegPct.toFixed(1)}% (${topNonRegName})`,
          detail:
            status === "PASS"
              ? `Largest corporate offtaker (${topNonRegName} at ${topNonRegPct.toFixed(1)}%) sits within single-buyer limit.`
              : `Elevated single-offtaker concentration: ${topNonRegName} accounts for ${topNonRegPct.toFixed(1)}% of allocation.`,
          refs: topNonRegRefs.slice(0, 4),
        });
      } else if (topAllPct > 0 && topAllReg) {
        maxSingleBuyerSharePct = topAllPct;
        maxSingleBuyerName = topAllName;
        maxSingleBuyerRegulated = true;
        checks.push({
          id: "NUC-06C",
          category: "CFE Offtaker Credit & Concentration",
          title: "Sovereign / Regulated RAB Nuclear Counterparty (Exempt from Corporate Cap)",
          status: "PASS",
          expected: "Regulated RAB / Sovereign",
          actual: `${topAllPct.toFixed(1)}% (${topAllName})`,
          detail: `${topAllName} (${topAllPct.toFixed(1)}%) is a regulated RAB or sovereign counterparty; corporate cap waived.`,
          refs: topAllRefs.slice(0, 4),
        });
      }
    }
  }

  const effectiveIgPct = m.igOfftakerSharePct?.value ?? derivedIgSharePct;
  if (effectiveIgPct !== undefined) {
    // RT186-08: Clamp breach <= minIgOfftakerPct so custom thresholds < 30% (e.g. --min-ig-buyer-pct 20) never invert!
    const breach = Math.min(minIgOfftakerPct, Math.max(0, minIgOfftakerPct - 20.0));
    const status: NuclearSmrCheckStatus =
      effectiveIgPct > 100 || effectiveIgPct < breach ? "FAIL" : effectiveIgPct < minIgOfftakerPct ? "WATCH" : "PASS";
    checks.push({
      id: "NUC-06B",
      category: "CFE Offtaker Credit & Concentration",
      title: `Investment-Grade (IG) Offtaker Mix (>= ${minIgOfftakerPct.toFixed(1)}% / Sub-IG Breach < ${breach.toFixed(1)}%)`,
      status,
      expected: `${minIgOfftakerPct.toFixed(1)}%–100.0%`,
      actual: `${effectiveIgPct.toFixed(1)}%`,
      detail:
        effectiveIgPct > 100
          ? `Invalid IG offtaker mix (${effectiveIgPct.toFixed(1)}% > 100%).`
          : status === "PASS"
            ? `Investment-grade & regulated offtakers represent ${effectiveIgPct.toFixed(1)}% of contracted nuclear output.`
            : `Sub-IG or unrated offtaker exposure: only ${effectiveIgPct.toFixed(1)}% IG vs ${minIgOfftakerPct.toFixed(1)}% floor.`,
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
      metrics: { nuclearScore: 0, nuclearGrade: "F" },
      offtakers: extracted.offtakers,
      checks: [],
      warnings: [...warnings, "Nuclear SMR anchor found, but no quantitative capacity, CapEx, PPA, NDTF, or DSCR rows could be verified."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  let score = 100 - failCount * 20 - warningCount * 8;
  if (hardCap40) score = Math.min(score, 40);
  score = Math.max(0, Math.min(100, score));

  const overallStatus: NuclearSmrOverallStatus = failCount > 0 ? "FAIL" : warningCount > 0 ? "WATCH" : "PASS";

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
      reactorCount: m.reactorCount?.value,
      unitElectricMwe: m.unitElectricMwe?.value,
      thermalCapacityMwth: m.thermalCapacityMwth?.value,
      electricCapacityMwe: electricMwe,
      thermalEfficiencyPct: effectiveThermEff,
      capacityFactorPct: m.capacityFactorPct?.value,
      annualGenerationTwh: effectiveGenTwh,
      nuclearIslandCapex: m.nuclearIslandCapex?.value,
      turbineBopCapex: m.turbineBopCapex?.value,
      ownersIdcLicensingCapex: m.ownersIdcLicensingCapex?.value,
      totalOvernightCapex: m.totalOvernightCapex?.value,
      unitCapexPerKw: effectiveUnitCapexPerKw,
      doeLpoSeniorDebt: m.doeLpoSeniorDebt?.value,
      sponsorEquity: m.sponsorEquity?.value,
      itcGrantCoFunding: m.itcGrantCoFunding?.value,
      totalFundingSources: totalFunding,
      ppaStrikePricePerMwh: m.ppaStrikePricePerMwh?.value,
      ptc45uCreditPerMwh: m.ptc45uCreditPerMwh?.value,
      contractedPpaSharePct: m.contractedPpaSharePct?.value,
      ppaRemainingTermYrs: m.ppaRemainingTermYrs?.value,
      nrcLicenseRemainingYrs: m.nrcLicenseRemainingYrs?.value,
      annualPowerRevenue: m.annualPowerRevenue?.value,
      nuclearFuelCostPerMwh: m.nuclearFuelCostPerMwh?.value,
      annualOmFuelExpense: m.annualOmFuelExpense?.value,
      projectCfads: m.projectCfads?.value,
      decommissioningFundBalance: m.decommissioningFundBalance?.value,
      decommissioningLiability: m.decommissioningLiability?.value,
      ndtfFundedRatioPct: effectiveNdtfPct,
      annualDebtService: m.annualDebtService?.value,
      projectDscr: effectiveDscr,
      llcr: m.llcr?.value,
      igOfftakerSharePct: effectiveIgPct,
      maxSingleBuyerSharePct,
      maxSingleBuyerName,
      maxSingleBuyerRegulated,
      nuclearScore: score,
      nuclearGrade: scoreToGrade(score),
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

export function renderNuclearSmrMarkdown(report: NuclearSmrAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot Institutional Nuclear-SMR, Uprate & Baseload Zero-Carbon Power-Plant Audit Memo",
    "",
    `- **Engine Version:** v${report.engineVersion}`,
    `- **Plant / Sponsor:** ${escapeMd(report.sourceName)}`,
    `- **Period / Currency:** ${escapeMd(report.periodLabel)} (${ccy})`,
    `- **Overall Verdict:** **${report.overallStatus}** — Nuclear SMR Integrity Score **${m.nuclearScore}/100 (${m.nuclearGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Reactor Physics, CapEx, §45U/Y PTC, NDTF & Debt-Coverage Metrics (${ccy})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Modules / Net MWe / Efficiency / CF / Output TWh | ${m.reactorCount ?? "—"} / ${m.electricCapacityMwe !== undefined ? `${m.electricCapacityMwe.toFixed(0)} MWe` : "—"} / ${m.thermalEfficiencyPct !== undefined ? `${m.thermalEfficiencyPct.toFixed(1)}%` : "—"} / ${m.capacityFactorPct !== undefined ? `${m.capacityFactorPct.toFixed(1)}%` : "—"} / ${m.annualGenerationTwh !== undefined ? `${m.annualGenerationTwh.toFixed(2)} TWh` : "—"} |`,
    `| Total Overnight CapEx / Unit CapEx (${ccySym(ccy).trim()}/kW) / Total Funding | ${m.totalOvernightCapex !== undefined ? fmtMoney(m.totalOvernightCapex, ccy) : "—"} / ${m.unitCapexPerKw !== undefined ? fmtUnitRate(m.unitCapexPerKw, ccy, "kW") : "—"} / ${m.totalFundingSources !== undefined ? fmtMoney(m.totalFundingSources, ccy) : "—"} |`,
    `| CFE PPA Strike / §45U-Y PTC / Annual Rev / CFADS | ${m.ppaStrikePricePerMwh !== undefined ? fmtUnitRate(m.ppaStrikePricePerMwh, ccy, "MWh") : "—"} / ${m.ptc45uCreditPerMwh !== undefined ? fmtUnitRate(m.ptc45uCreditPerMwh, ccy, "MWh") : "—"} / ${m.annualPowerRevenue !== undefined ? fmtMoney(m.annualPowerRevenue, ccy) : "—"} / ${m.projectCfads !== undefined ? fmtMoney(m.projectCfads, ccy) : "—"} |`,
    `| PPA Share / PPA Term / NRC License / NDTF Funded | ${m.contractedPpaSharePct !== undefined ? `${m.contractedPpaSharePct.toFixed(1)}%` : "—"} / ${m.ppaRemainingTermYrs !== undefined ? `${m.ppaRemainingTermYrs.toFixed(1)} yrs` : "—"} / ${m.nrcLicenseRemainingYrs !== undefined ? `${m.nrcLicenseRemainingYrs.toFixed(1)} yrs` : "—"} / ${m.ndtfFundedRatioPct !== undefined ? `${m.ndtfFundedRatioPct.toFixed(1)}%` : "—"} |`,
    `| Project DSCR / LLCR / IG Mix / Top Offtaker | ${m.projectDscr !== undefined ? `${m.projectDscr.toFixed(2)}x` : "—"} / ${m.llcr !== undefined ? `${m.llcr.toFixed(2)}x` : "—"} / ${m.igOfftakerSharePct !== undefined ? `${m.igOfftakerSharePct.toFixed(1)}%` : "—"} / ${m.maxSingleBuyerSharePct !== undefined ? `${m.maxSingleBuyerSharePct.toFixed(1)}% (${escapeMd(m.maxSingleBuyerName ?? "")})` : "—"} |`,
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
