/**
 * Crossfoot v6.2.0 — Institutional ASC 932 / SEC Reg S-X 4-10 / IFRS 6 Oil, Gas & Mining
 * Extractive Reserves (Proved Developed / Undeveloped), Unit-of-Production DD&A,
 * Standardized Measure of Discounted Future Net Cash Flows (SMOG / PV-10) & Full-Cost Ceiling Test Audit Engine!
 *
 * Deterministic zero-upload verification for E&P, Integrated Oil & Gas, Mining CFOs, Reserve Engineers
 * (Netherland Sewell, Ryder Scott), Big 4 Energy & Natural Resources auditors & Energy M&A Bankers:
 *  1. ASC 932-235 Proved Reserves Rollforward (`MMBoe` / `Boe` / `Mcf` / `koz` / `kt`):
 *     - Beg Proved Reserves + Revisions of Previous Estimates + Extensions & Discoveries + Improved Recovery
 *       + Purchases of Minerals in Place − Sales of Minerals in Place − Production === End Proved Reserves
 *     - Proved Developed Reserves (PDP/PDNP) + Proved Undeveloped Reserves (PUD) === Total End Proved Reserves
 *     - Chronological Consecutive-Period Opening Carryforward proof
 *  2. ASC 932-360 Unit-of-Production DD&A Proof:
 *     - Depletable Cost Pool / Proved (or Proved Developed) Reserves === DD&A Rate per BOE
 *     - Production × DD&A Rate per BOE === Total DD&A Expense
 *  3. ASC 932-235-50-31 Standardized Measure (SMOG) & PV-10 Proof:
 *     - Future Cash Inflows − Future Production Costs − Future Development Costs === Future Net Cash Flows (Pre-Tax)
 *     - Pre-Tax Future Net Cash Flows − Future Income Tax Expenses === Future Net Cash Flows (After-Tax)
 *     - After-Tax Future Net Cash Flows − 10% Annual Discount === Standardized Measure (SMOG)
 *     - Pre-Tax Future Net Cash Flows − Pre-Tax 10% Discount === PV-10 (when reported)
 *     - Chronological SMOG Carryforward proof
 *  4. SEC Reg S-X Rule 4-10 Full-Cost Ceiling Test Proof:
 *     - Full-Cost Ceiling Limit === After-Tax SMOG (PV-10) + Unevaluated Properties + Lower-of-Cost-or-FV Unproved − Tax Effects
 *     - Ceiling Cushion / (Write-Down) === Full-Cost Ceiling Limit − Net Capitalized Oil & Gas Properties
 *  5. Institutional Energy / Reserve Risk Watches (AMBER — all independent!):
 *     - Reserve Replacement Ratio Watch (`RRR < 100%`): `(Revisions + Extensions + Improved Recovery + Purchases) / Production < 100%`
 *     - High PUD Concentration Watch (`PUD / Total Proved > 45%`): SEC 5-year PUD development rule exposure
 *     - Short Reserve Life Watch (`R/P Ratio < 7.0 years`): `End Proved Reserves / Annual Production < 7.0`
 *     - Full-Cost Ceiling Cushion Compression Watch (`Cushion / Net Capitalized < 10%` or Impairment > 0)
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parsePureTemporalPeriod } from "./hedgeAudit.ts";

export interface ExtractiveCellRef {
  sheet: string;
  address: string;
  label: string;
}

export type ExtractiveCheckKind =
  | "EXT_RESERVE_ROLLFORWARD_PROOF"
  | "EXT_DDA_UOP_PROOF"
  | "EXT_SMOG_PV10_PROOF"
  | "EXT_CEILING_TEST_PROOF"
  | "EXT_RESERVE_RISK_WATCH"
  | "EXT_EVAL_ERROR";

export interface ExtractiveAuditCheck {
  id: string;
  kind: ExtractiveCheckKind;
  accountKey?: string;
  sheet: string;
  period?: string;
  priorPeriod?: string;
  title: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: ExtractiveCellRef[];
}

export interface ExtractivePeriodSchedule {
  sheet: string;
  currency: string;
  volumeUnit: string;
  period: string;
  periodIndex: number;
  // Proved Reserves Rollforward (in volume units)
  begProvedReserves?: number;
  revisions?: number;
  extensionsDiscoveries?: number;
  improvedRecovery?: number;
  purchasesInPlace?: number;
  salesInPlace?: number;
  production?: number;
  endProvedReserves?: number;
  provedDeveloped?: number;
  provedUndeveloped?: number;
  // Unit-of-Production DD&A
  depletableCostPool?: number;
  ddaRatePerUnit?: number;
  ddaRateUnitMultiplier?: number;
  ddaExpense?: number;
  // Standardized Measure (SMOG / PV-10)
  futureCashInflows?: number;
  futureProductionCosts?: number;
  futureDevelopmentCosts?: number;
  futureProdDevCosts?: number;
  futurePreTaxNetCashFlows?: number;
  futureIncomeTaxes?: number;
  futureAfterTaxNetCashFlows?: number;
  discount10Pct?: number;
  smogAfterTax?: number;
  pv10PreTax?: number;
  pv10TaxDiscount?: number;
  begSmog?: number;
  // SEC Reg S-X 4-10 Full-Cost Ceiling Test
  unevaluatedProperties?: number;
  ceilingTaxEffect?: number;
  ceilingLimit?: number;
  netCapitalizedProperties?: number;
  ceilingCushion?: number;
  ceilingImpairment?: number;
  refs: ExtractiveCellRef[];
}

export interface ExtractiveMetrics {
  standardLabel: string;
  periodCount: number;
  volumeUnit: string;
  hasReserveRollforward: boolean;
  hasDdaUop: boolean;
  hasSmogPv10: boolean;
  hasCeilingTest: boolean;
  latestEndProvedReserves?: number;
  latestReserveLifeYears?: number;
  latestRrrPct?: number;
  latestSmogAfterTax?: number;
  latestSmogCurrency?: string;
  latestCeilingCushion?: number;
  latestCeilingCurrency?: string;
}

export interface ExtractiveAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  volumeUnit: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: ExtractiveMetrics;
  schedule: ExtractivePeriodSchedule[];
  checks: ExtractiveAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface ExtractiveAuditOptions {
  materiality?: number;
  currency?: string;
}

type ExtKey =
  | "BEG_PROVED"
  | "REVISIONS"
  | "EXTENSIONS"
  | "IMPROVED_REC"
  | "PURCHASES"
  | "SALES"
  | "PRODUCTION"
  | "END_PROVED"
  | "PROVED_DEV"
  | "PROVED_UNDEV"
  | "DEPLETABLE_POOL"
  | "DDA_RATE"
  | "DDA_EXPENSE"
  | "FUT_INFLOWS"
  | "FUT_PROD_COSTS"
  | "FUT_DEV_COSTS"
  | "FUT_PROD_DEV_COSTS"
  | "FUT_PRETAX_NCF"
  | "FUT_TAXES"
  | "FUT_AFTERTAX_NCF"
  | "DISCOUNT_10PCT"
  | "SMOG"
  | "PV10"
  | "PV10_TAX_DISC"
  | "BEG_SMOG"
  | "UNEVAL_PROPS"
  | "CEILING_TAX"
  | "CEILING_LIMIT"
  | "NET_CAP_PROPS"
  | "CEILING_CUSHION"
  | "CEILING_IMPAIRMENT";

const VOLUME_KEYS = new Set<ExtKey>([
  "BEG_PROVED",
  "REVISIONS",
  "EXTENSIONS",
  "IMPROVED_REC",
  "PURCHASES",
  "SALES",
  "PRODUCTION",
  "END_PROVED",
  "PROVED_DEV",
  "PROVED_UNDEV",
]);
const UNIT_RATE_KEYS = new Set<ExtKey>(["DDA_RATE"]);
const EXCEL_ERROR_RE = /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CALC!|SPILL!|GETTING_DATA|ERROR!)$/i;

function detectCurrencyFromText(text: string): string | null {
  if (/\b(?:EUR|euros?|€)\b|€/i.test(text)) return "EUR";
  if (/\b(?:GBP|£)\b|£/i.test(text)) return "GBP";
  if (/\b(?:CNY|RMB)\b/i.test(text)) return "CNY";
  if (/\b(?:JPY|¥)\b|¥/i.test(text)) return "JPY";
  if (/\bKRW\b|₩/i.test(text)) return "KRW";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bZAR\b/i.test(text)) return "ZAR";
  if (/\bMXN\b/i.test(text)) return "MXN";
  if (/\bCLP\b/i.test(text)) return "CLP";
  if (/\bPEN\b/i.test(text)) return "PEN";
  if (/\bSEK\b/i.test(text)) return "SEK";
  if (/\bINR\b|₹/i.test(text)) return "INR";
  if (/\bNZD\b|(?<![A-Z&])NZ\$/i.test(text)) return "NZD";
  if (/\bHKD\b|(?<![A-Z&])HK\$/i.test(text)) return "HKD";
  if (/\bSGD\b|(?<![A-Z&])S\$/i.test(text)) return "SGD";
  if (/\bIDR\b/i.test(text)) return "IDR";
  if (/\bSAR\b/i.test(text)) return "SAR";
  if (/\bAED\b/i.test(text)) return "AED";
  if (/\bCAD\b|(?<![A-Z&])CA?\$|(?<![A-Z&])C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|(?<![A-Z&])A\$/i.test(text)) return "AUD";
  if (/\bNOK\b/i.test(text)) return "NOK";
  if (/\bBRL\b|(?<![A-Z&])R\$/i.test(text)) return "BRL";
  if (/\bUSD\b|(?<![A-Z&])US\$/i.test(text)) return "USD";
  if (/(?<![A-Z])\$/.test(text)) return "USD";
  return null;
}

export function volumeUnitToBase(unit: string): number {
  switch (unit) {
    case "Bcfe":
    case "Bcf":
      return 1e9;
    case "MMBoe":
    case "MMBbl":
    case "MMcfe":
    case "MMcf":
    case "Moz":
    case "Mt":
      return 1e6;
    case "MBoe":
    case "MBbl":
    case "Mcfe":
    case "Mcf":
    case "koz":
    case "kt":
      return 1e3;
    default:
      return 1;
  }
}

export function detectRateUnitMultiplier(label: string, sheetVolUnit: string): number {
  if (/(?:\/|\bper\s+)mmboe\b/i.test(label)) return 1e6;
  if (/(?:\/|\bper\s+)mboe\b/i.test(label)) return 1e3;
  if (/(?:\/|\bper\s+)boe\b/i.test(label)) return 1;
  if (/(?:\/|\bper\s+)mmbbls?\b/i.test(label)) return 1e6;
  if (/(?:\/|\bper\s+)mbbls?\b/i.test(label)) return 1e3;
  if (/(?:\/|\bper\s+)bbls?\b/i.test(label)) return 1;
  if (/(?:\/|\bper\s+)bcfe?\b/i.test(label)) return 1e9;
  if (/(?:\/|\bper\s+)mmcf[e]?\b/i.test(label)) return 1e6;
  if (/(?:\/|\bper\s+)mcf[e]?\b/i.test(label)) return 1e3;
  if (/(?:\/|\bper\s+)cf[e]?\b/i.test(label)) return 1;
  if (/(?:\/|\bper\s+)moz\b/i.test(label)) return 1e6;
  if (/(?:\/|\bper\s+)koz\b/i.test(label)) return 1e3;
  if (/(?:\/|\bper\s+)(?:oz|ounces?)\b/i.test(label)) return 1;
  if (/(?:\/|\bper\s+)mt\b/i.test(label)) return 1e6;
  if (/(?:\/|\bper\s+)kt\b/i.test(label)) return 1e3;
  if (/(?:\/|\bper\s+)(?:t|tonnes?|tons?)\b/i.test(label)) return 1;
  if (sheetVolUnit === "Mcfe" || sheetVolUnit === "Mcf") return 1e3;
  return 1;
}

function detectVolumeUnit(text: string): string {
  if (/\bmmboe\b|\bmillions?\s+of\s+boe\b/i.test(text)) return "MMBoe";
  if (/\bmboe\b|\bthousands?\s+of\s+boe\b/i.test(text)) return "MBoe";
  if (/\bboe\b/i.test(text)) return "BOE";
  if (/\bmmbbls?\b|\bmillions?\s+of\s+(?:bbls?|barrels?)\b/i.test(text)) return "MMBbl";
  if (/\bmbbls?\b|\bthousands?\s+of\s+(?:bbls?|barrels?)\b/i.test(text)) return "MBbl";
  if (/\bbbls?\b|\bbarrels?\b/i.test(text)) return "Bbl";
  if (/\bbcfe\b/i.test(text)) return "Bcfe";
  if (/\bbcf\b|\bbillions?\s+of\s+cubic\s+feet\b/i.test(text)) return "Bcf";
  if (/\bmmcfe\b/i.test(text)) return "MMcfe";
  if (/\bmmcf\b|\bmillions?\s+of\s+cubic\s+feet\b/i.test(text)) return "MMcf";
  if (/\bmcfe\b/i.test(text)) return "Mcfe";
  if (/\bmcf\b|\bthousands?\s+of\s+cubic\s+feet\b/i.test(text)) return "Mcf";
  if (/\bmoz\b|\bmillions?\s+of\s+(?:oz|ounces?)\b/i.test(text)) return "Moz";
  if (/\bkoz\b|\b000s?\s*oz\b|\bthousands?\s+of\s+(?:oz|ounces?)\b/i.test(text)) return "koz";
  if (/\boz\b|\bounces?\b/i.test(text)) return "oz";
  if (/\bmt\b|\bmillions?\s+of\s+tonnes?\b|\bmillion\s+tonnes?\b/i.test(text)) return "Mt";
  if (/\bkt\b|\bthousands?\s+of\s+tonnes?\b/i.test(text)) return "kt";
  if (/\btonnes?\b|\bmetric\s+tons?\b/i.test(text)) return "t";
  return "MMBoe";
}

function currencySymbol(code: string): string {
  switch (code.toUpperCase()) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY":
    case "CNY": return "¥";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "BRL": return "R$";
    case "CHF": return "CHF ";
    default: return `${code.toUpperCase()} `;
  }
}

function fmtCurrency(v: number, currency: string): string {
  const sym = currencySymbol(currency);
  const abs = Math.abs(v);
  if (abs < 0.005) return `${sym}0.00`;
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function fmtVol(v: number, unit: string): string {
  return `${v.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })} ${unit}`;
}

function fmtPct(v: number): string {
  return `${(v * 100).toFixed(2)}%`;
}

function inferMoneyScaleFromText(text: string): number {
  // RT52-04: Strip volume scale phrases ("in millions of BOE", "000s oz", "in thousands of tonnes") BEFORE checking monetary scale!
  const cleaned = text
    .replace(/\b(?:class|series|tranche|share|tier|annex|exhibit|schedule|block|field|basin)\s*\(\s*[a-zA-Z]\s*\)/gi, " ")
    .replace(/\b(?:in\s+)?(?:billions?|millions?|thousands?)\s+of\s+(?:boe|bbls?|barrels?|cubic\s+feet|cf[e]?|oz|ounces?|tonnes?|tons?|grams?|lbs?|pounds?)\b/gi, " ")
    .replace(/\b(?:billions?|millions?|thousands?)\s+(?:boe|bbls?|barrels?|oz|ounces?|tonnes?|tons?)\b/gi, " ")
    .replace(/\b000s?\s*(?:oz|boe|bbls?|tonnes?)\b/gi, " ");
  const CCY_TOK = `(?:USD|EUR|GBP|CHF|CAD|AUD|NOK|BRL|ZAR|MXN|CLP|PEN|SEK|INR|NZD|HKD|SGD|IDR|SAR|AED|JPY|CNY|euros?)`;
  if (
    new RegExp(`(?:[\\$€£¥₹]|\\b${CCY_TOK}\\b)\\s*(?:in\\s+)?(?:billions?|bn\\b|[bB]\\b)|\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s+|[\\$€£¥₹])\\s*(?:billions?|bn|[bB])\\s*\\)`, "i").test(
      cleaned,
    )
  ) {
    return 1e9;
  }
  if (
    new RegExp(`(?:[\\$€£¥₹]|\\b${CCY_TOK}\\b)\\s*(?:in\\s+)?(?:millions?|mn\\b|mm\\b|[mM]\\b)|\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s+|[\\$€£¥₹])\\s*(?:millions?|mn|mm|[mM])\\s*\\)`, "i").test(
      cleaned,
    )
  ) {
    return 1e6;
  }
  if (
    new RegExp(`(?:[\\$€£¥₹]|\\b${CCY_TOK}\\b)\\s*(?:in\\s+)?(?:thousands?|000s?\\b|[kK]\\b)|\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s+|[\\$€£¥₹])\\s*(?:thousands?|000s?|[kK])\\s*\\)`, "i").test(
      cleaned,
    )
  ) {
    return 1e3;
  }
  if (/\b(?:in\s+)?billions?\b|\(\s*bn\s*\)/i.test(cleaned)) return 1e9;
  if (/\b(?:in\s+)?millions?\b|\(\s*(?:mn|mm)\s*\)/i.test(cleaned)) return 1e6;
  if (/\b(?:in\s+)?thousands?\b|\(\s*(?:in\s+)?000s?\s*\)/i.test(cleaned)) return 1e3;
  return 1;
}

function colIdxToLetters(col0: number): string {
  let n = col0 + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function cellNumericValue(cell: XlsxCellModel | undefined): number | null {
  if (!cell) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return v;
  if (typeof v === "string") {
    const s = v.trim();
    if (!s || s === "-" || s === "—" || s === "–" || /^n\/a$/i.test(s) || EXCEL_ERROR_RE.test(s)) return null;
    const isParen = /^(?:(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|NOK|BRL|US|CA)?\s*[$€£¥₹]?\s*)?\([^)]*\)\s*%?$/i.test(s);
    const isPct = s.endsWith("%") || /\(\s*[\d.,]+%\s*\)/.test(s) || /\(\s*[\d.,]+\s*\)\s*%$/.test(s);
    const cleaned = s
      .replace(/[(),$€£¥₹%\s,]/g, "")
      .replace(/^(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|NOK|BRL|US|CA)/i, "");
    if (!cleaned || !/^[+-]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(cleaned)) return null;
    const n = Number(cleaned);
    if (!Number.isFinite(n)) return null;
    const signed = isParen ? -Math.abs(n) : n;
    return isPct ? signed / 100 : signed;
  }
  return null;
}

function cellErrorCode(cell: XlsxCellModel | undefined): string | null {
  if (!cell) return null;
  if (typeof cell.evaluatedValue === "string" && EXCEL_ERROR_RE.test(cell.evaluatedValue.trim())) {
    return cell.evaluatedValue.trim().toUpperCase();
  }
  if (typeof cell.cachedValue === "string" && EXCEL_ERROR_RE.test(cell.cachedValue.trim())) {
    return cell.cachedValue.trim().toUpperCase();
  }
  if (cell.rawType === "error") {
    const raw = typeof cell.cachedValue === "string" ? cell.cachedValue.trim().toUpperCase() : "";
    return raw || "#ERROR!";
  }
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
  return null;
}

function normalizeLabel(s: string): string {
  return s.replace(/[\u2010-\u2015\u2212]/g, "-").replace(/\s+/g, " ").trim();
}

function stripOnlyUnitParens(s: string): string {
  return s
    .replace(/\(\s*(?:in\s+(?:thousands?|millions?|billions?)|note\s+\d+|usd|eur|gbp|cad|aud|chf|nok|brl|\$[kmb]|000s?|mmboe|mboe|boe|mmbbls?|bbls?|bcfe?|mmcf[e]?|koz|moz|mt|kt|\/boe|\/bbl|\/mcf)\s*\)/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function isExtractiveContext(text: string): boolean {
  return /\b(?:asc\s*932|reg\s*s-x\s*4-10|rule\s*4-10|s-k\s*1300|ifrs\s*6|jorc|ni\s*43-101|successful\s+efforts|full[\s-]*cost|proved\s+reserves?|proved\s+developed|proved\s+undeveloped|proven\s+(?:and|&)\s+probable|2p\s+reserves?|standardized\s+measure|\bsmog\b|\bpv[\s-]*10\b|depletable\s+cost|unit[\s-]*of[\s-]*production|\bmmboe\b|oil\s+(?:and|&)\s+gas\s+reserves?|mineral\s+reserves?)\b/i.test(
    text,
  );
}

function isIfrsExtContext(text: string): boolean {
  return /\b(?:ifrs\s*6|ifrs\b|jorc\b|ni\s*43-101)\b/i.test(text);
}

function isUsGaapExtContext(text: string): boolean {
  return /\b(?:asc\s*932|sec\b|reg\s*s-x|rule\s*4-10|us\s*gaap|u\.s\.\s*gaap|s-k\s*1300)\b/i.test(text);
}

interface ParsedExtPeriod {
  granularity: string;
  seq: number;
  endSortKey: number;
  periodsPerYear: number;
  dateMonthIndex?: number;
}

function parseExtPeriodOrder(label: string): ParsedExtPeriod | null {
  const stripped = label.trim().replace(/\s*\(\s*(?:est\.?|e|p|a|act\.?|actual|audited|unaudited)\s*\)\s*$/i, "").trim();
  const pure = parsePureTemporalPeriod(stripped);
  if (pure) {
    if (pure.granularity === "YEAR") return { granularity: "YEAR", seq: pure.seq, endSortKey: pure.seq * 10000 + 1231, periodsPerYear: 1 };
    if (pure.granularity === "HALF") {
      const yr = Math.floor(pure.seq / 2);
      const h = (pure.seq % 2) + 1;
      return { granularity: "HALF", seq: pure.seq, endSortKey: yr * 10000 + (h === 1 ? 630 : 1231), periodsPerYear: 2 };
    }
    if (pure.granularity === "QUARTER") {
      const yr = Math.floor(pure.seq / 4);
      const q = (pure.seq % 4) + 1;
      const md = q === 1 ? 331 : q === 2 ? 630 : q === 3 ? 930 : 1231;
      return { granularity: "QUARTER", seq: pure.seq, endSortKey: yr * 10000 + md, periodsPerYear: 4 };
    }
    return { granularity: pure.granularity, seq: pure.seq, endSortKey: pure.seq * 10000 + 1231, periodsPerYear: 1 };
  }
  const monMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
  };
  const ym = /^((?:19|20)\d{2})-(\d{2})$/.exec(stripped);
  if (ym) {
    const yr = Number(ym[1]), mo = Number(ym[2]);
    if (mo >= 1 && mo <= 12) {
      return { granularity: "MONTH", seq: yr * 12 + (mo - 1), endSortKey: yr * 10000 + mo * 100 + 28, periodsPerYear: 12 };
    }
  }
  const monYr = /^(?:(?:month\s+ended)\s+)?(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+((?:19|20)\d{2})$/i.exec(stripped);
  if (monYr) {
    const mo = monMap[monYr[1]!.slice(0, 3).toLowerCase()] ?? 12;
    const yr = Number(monYr[2]);
    return { granularity: "MONTH", seq: yr * 12 + (mo - 1), endSortKey: yr * 10000 + mo * 100 + 28, periodsPerYear: 12 };
  }
  const explicitPrefix = /^(three\s+months?\s+ended|six\s+months?\s+ended|nine\s+months?\s+ended|month\s+ended|year\s+ended|twelve\s+months?\s+ended|fiscal\s+year\s+ended)\s+/i.exec(stripped);
  const explicitPpy = explicitPrefix
    ? /three/i.test(explicitPrefix[1]!)
      ? 4
      : /six/i.test(explicitPrefix[1]!)
        ? 2
        : /nine/i.test(explicitPrefix[1]!)
          ? 4 / 3
          : /month\s+ended/i.test(explicitPrefix[1]!) && !/months/i.test(explicitPrefix[1]!)
            ? 12
            : 1
    : undefined;
  const datePart = explicitPrefix ? stripped.slice(explicitPrefix[0].length).trim() : stripped.replace(/^(?:as\s+of|as\s+at)\s+/i, "").trim();

  const buildDatePeriod = (yr: number, mo: number, day: number): ParsedExtPeriod => {
    const mIdx = yr * 12 + (mo - 1);
    const endSortKey = yr * 10000 + mo * 100 + day;
    if (explicitPpy === 4) return { granularity: "QUARTER", seq: yr * 4 + Math.floor((mo - 1) / 3), endSortKey, periodsPerYear: 4 };
    if (explicitPpy === 2) return { granularity: "HALF", seq: yr * 2 + (mo <= 6 ? 0 : 1), endSortKey, periodsPerYear: 2 };
    if (explicitPpy === 12) return { granularity: "MONTH", seq: mIdx, endSortKey, periodsPerYear: 12 };
    if (explicitPpy !== undefined) return { granularity: `DATE_${mo}_${day}`, seq: yr, endSortKey, periodsPerYear: explicitPpy };
    return { granularity: "DATE_AUTO", seq: mIdx, endSortKey, periodsPerYear: 1, dateMonthIndex: mIdx };
  };

  const iso = /^((?:19|20)\d{2})-(\d{2})-(\d{2})$/.exec(datePart);
  if (iso) return buildDatePeriod(Number(iso[1]), Number(iso[2]), Number(iso[3]));
  const usSlash = /^(\d{1,2})\/(\d{1,2})\/((?:19|20)\d{2})$/.exec(datePart);
  if (usSlash) {
    const p1 = Number(usSlash[1]), p2 = Number(usSlash[2]), yr = Number(usSlash[3]);
    const mo = p1 <= 12 ? p1 : p2;
    const day = p1 <= 12 ? p2 : p1;
    if (mo >= 1 && mo <= 12 && day >= 1 && day <= 31) return buildDatePeriod(yr, mo, day);
  }
  const euDot = /^(\d{1,2})\.(\d{1,2})\.((?:19|20)\d{2})$/.exec(datePart);
  if (euDot) return buildDatePeriod(Number(euDot[3]), Number(euDot[2]), Number(euDot[1]));
  const euDayMon = /^(\d{1,2})\s+(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?),?\s+((?:19|20)\d{2})$/i.exec(
    datePart,
  );
  if (euDayMon) {
    const mo = monMap[euDayMon[2]!.slice(0, 3).toLowerCase()] ?? 12;
    return buildDatePeriod(Number(euDayMon[3]), mo, Number(euDayMon[1]));
  }
  const m = /^(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i.exec(
    datePart,
  );
  if (m) {
    const mo = monMap[m[1]!.slice(0, 3).toLowerCase()] ?? 12;
    return buildDatePeriod(Number(m[3]), mo, Number(m[2]));
  }
  return null;
}

type ActiveExtSection = "RESERVES" | "DDA" | "SMOG" | "CEILING" | undefined;

const EXT_BEG_RE = /\b(?:beginning|opening|start\s+of\s+(?:the\s+)?(?:period|year)|(?:at\s+)?jan(?:uary)?\s*1\b)/i;
const EXT_END_RE = /\b(?:ending|closing|end\s+of\s+(?:the\s+)?(?:period|year)|year[\s-]*end|(?:at\s+)?dec(?:ember)?\s*31\b)/i;

function classifyExtractiveRow(rawLabel: string, activeSection?: ActiveExtSection): ExtKey | null {
  const l = normalizeLabel(rawLabel);
  if (!l || l.length > 180) return null;
  if (/^(?:note|memo|total\s+assets|total\s+liabilities|total\s+equity|revenue|total\s+revenue|ebitda|net\s+income|operating\s+income)\b/i.test(l)) {
    return null;
  }
  const lClean = stripOnlyUnitParens(l);
  const lNoParen = lClean.replace(/[()]/g, " ").replace(/\s+/g, " ").trim();

  // 1. DD&A Unit-of-Production Rate (check BEFORE blocklist so "DD&A Rate per BOE" / "DD&A Rate ($/Mcfe)" passes!)
  if (/\b(?:dd&a|depletion(?:\s+(?:and|&)\s+depreciation)?|uop)\s+rate\b/i.test(lNoParen)) {
    return "DDA_RATE";
  }

  // Allow "10% Annual Discount" / "10% Discount Factor" before `%` blocklist!
  if (/\b(?:10%\s+(?:annual\s+)?discount|annual\s+discount(?:\s+(?:at\s+)?10%)?|discount\s+to\s+present\s+value)\b/i.test(lNoParen)) {
    return "DISCOUNT_10PCT";
  }

  // RT52-01: Block plural "years" (e.g. "Reserve Life (Years)") but NOT singular "year" ("Beginning of Year", "End of Year", "Year-End")!
  if (/%|\b(?:ratio|margin|pct|percent|multiple|rate|yield|bps|count|shares?|years)\b/i.test(lNoParen)) {
    return null;
  }

  // 2. SEC Reg S-X 4-10 Full-Cost Ceiling Test
  if (/\b(?:unevaluated\s+(?:oil\s+(?:and|&)\s+gas\s+)?propert(?:y|ies)|unproved\s+propert(?:y|ies)(?:\s+cost)?)\b/i.test(lNoParen)) {
    return "UNEVAL_PROPS";
  }
  if (/\b(?:ceiling\s+(?:test\s+)?tax\s+(?:effect|benefit|credit|expense)|income\s+tax\s+effects?\s+related\s+to\s+unevaluated)\b/i.test(lNoParen)) {
    return "CEILING_TAX";
  }
  if (/\b(?:full[\s-]*cost\s+ceiling(?:\s+limit)?|ceiling\s+test\s+limit|total\s+ceiling\s+limit)\b/i.test(lNoParen)) {
    return "CEILING_LIMIT";
  }
  if (/\b(?:net\s+capitalized\s+(?:oil\s+(?:and|&)\s+gas\s+)?(?:costs?|propert(?:y|ies))|capitalized\s+costs?\s+subject\s+to\s+ceiling)\b/i.test(lNoParen)) {
    return "NET_CAP_PROPS";
  }
  // RT52-03: Separate Ceiling Impairment/Write-Down from Ceiling Cushion/Headroom!
  if (/\b(?:ceiling\s+(?:test\s+)?(?:impairment|write[\s-]*down|charge)|full[\s-]*cost\s+(?:ceiling\s+)?(?:impairment|write[\s-]*down))\b/i.test(lNoParen) && !/\b(?:cushion|headroom|excess)\b/i.test(lNoParen)) {
    return "CEILING_IMPAIRMENT";
  }
  if (/\b(?:ceiling\s+(?:test\s+)?(?:cushion|headroom|excess)(?:\s*\/?\s*(?:impairment|write[\s-]*down))?)\b/i.test(lNoParen)) {
    return "CEILING_CUSHION";
  }

  // 3. Standardized Measure (SMOG) & PV-10 (ASC 932-235-50-31)
  // RT52-02: Classify SMOG / BEG_SMOG & PV-10 BEFORE FUT_AFTERTAX_NCF so "Standardized measure of discounted future net cash flows" is NEVER stolen!
  if (/\b(?:present\s+value\s+of\s+future\s+income\s+tax(?:es)?|pv[\s-]*10\s+(?:of\s+)?(?:future\s+)?(?:income\s+)?tax(?:es)?|discounted\s+future\s+income\s+tax(?:es)?)\b/i.test(lNoParen)) {
    return "PV10_TAX_DISC";
  }
  if (/\b(?:pre[\s-]*tax\s+pv[\s-]*10|\bpv[\s-]*10\b(?!\s*after[\s-]*tax))\b/i.test(lNoParen)) return "PV10";
  if (/\b(?:standardized\s+measure|\bsmog\b|after[\s-]*tax\s+pv[\s-]*10|discounted\s+future\s+net\s+cash\s+flows?)\b/i.test(lNoParen)) {
    if (EXT_BEG_RE.test(lNoParen)) return "BEG_SMOG";
    return "SMOG";
  }
  if (/\b(?:future\s+cash\s+inflows?|future\s+gross\s+revenues?)\b/i.test(lNoParen)) return "FUT_INFLOWS";
  if (/\b(?:future\s+production\s+(?:and|&)\s+development\s+(?:and\s+abandonment\s+)?costs?)\b/i.test(lNoParen)) {
    return "FUT_PROD_DEV_COSTS";
  }
  if (/\b(?:future\s+production\s+costs?|future\s+lifting\s+costs?)\b/i.test(lNoParen)) return "FUT_PROD_COSTS";
  if (/\b(?:future\s+development\s+(?:and\s+abandonment\s+)?costs?)\b/i.test(lNoParen)) return "FUT_DEV_COSTS";
  if (/\b(?:future\s+pre[\s-]*tax\s+net\s+cash\s+flows?|future\s+net\s+cash\s+flows?\s+(?:before\s+(?:income\s+)?tax(?:es)?|pre[\s-]*tax)|pre[\s-]*tax\s+future\s+net\s+cash\s+flows?)\b/i.test(lNoParen)) {
    return "FUT_PRETAX_NCF";
  }
  if (/\b(?:future\s+income\s+tax(?:es|\s+expenses?)?)\b/i.test(lNoParen)) return "FUT_TAXES";
  if (!/\bdiscounted\b/i.test(lNoParen) && /\b(?:future\s+after[\s-]*tax\s+net\s+cash\s+flows?|future\s+net\s+cash\s+flows?(?:\s+after\s+(?:income\s+)?tax(?:es)?)?|after[\s-]*tax\s+future\s+net\s+cash\s+flows?)\b/i.test(lNoParen)) {
    return "FUT_AFTERTAX_NCF";
  }

  // 4. Unit-of-Production DD&A
  if (/\b(?:depletable\s+(?:cost\s+)?(?:pool|base|propert(?:y|ies))|amortizable\s+cost\s+base)\b/i.test(lNoParen)) {
    return "DEPLETABLE_POOL";
  }
  if (
    /\b(?:(?:total\s+)?(?:dd&a|depletion(?:\s+(?:and|&)\s+depreciation)?|depreciation,?\s+depletion\s+(?:and|&)\s+amortization)(?:\s+expense)?)\b/i.test(lNoParen) &&
    !/\b(?:accumulated|rate|per)\b/i.test(lNoParen)
  ) {
    return "DDA_EXPENSE";
  }

  // 5. Proved Reserves Rollforward (ASC 932-235 / IFRS 6 / JORC / NI 43-101)
  if (/\b(?:proved\s+developed(?:\s+(?:producing|reserves?))?|\bpdp\b)\b/i.test(lNoParen) && !/\bundeveloped\b/i.test(lNoParen)) {
    return EXT_BEG_RE.test(lNoParen) ? null : "PROVED_DEV";
  }
  if (/\b(?:proved\s+undeveloped(?:\s+reserves?)?|\bpud\b)\b/i.test(lNoParen)) {
    return EXT_BEG_RE.test(lNoParen) ? null : "PROVED_UNDEV";
  }
  if (activeSection !== "SMOG") {
    if (/\b(?:revisions?\s+of\s+(?:previous|prior|quantity)\s+estimates?|reserve\s+revisions?)\b/i.test(lNoParen)) return "REVISIONS";
    if (/\b(?:extensions?\s*(?:and|&)\s*discover(?:y|ies)|discover(?:y|ies)\s*(?:and|&)\s*extensions?)\b/i.test(lNoParen)) return "EXTENSIONS";
    if (/\b(?:improved\s+recovery|enhanced\s+recovery)\b/i.test(lNoParen)) return "IMPROVED_REC";
    if (/\b(?:purchases?\s+of\s+(?:minerals?\s+in\s+place|(?:proved\s+)?reserves?)|acquisitions?\s+of\s+(?:proved\s+)?(?:minerals?|reserves?)|reserve\s+acquisitions?)\b/i.test(lNoParen)) return "PURCHASES";
    if (/\b(?:sales?\s+of\s+(?:minerals?\s+in\s+place|(?:proved\s+)?reserves?)|(?:dispositions?|divestments?|divestitures?)\s+of\s+(?:proved\s+)?(?:minerals?|reserves?))\b/i.test(lNoParen)) return "SALES";
    if (/^(?:less\s*:?\s*)?(?:annual\s+|total\s+|net\s+)?production(?:\s+volumes?)?$/i.test(lNoParen)) return "PRODUCTION";
  }

  const mentionsProved = /\b(?:(?:total\s+)?proved\s+(?:oil\s+(?:and|&)\s+gas\s+)?reserves?|proven\s+(?:and|&)\s+probable\s+(?:mineral\s+)?reserves?|2p\s+reserves?|mineral\s+reserves?)\b/i.test(lNoParen);
  if (mentionsProved || activeSection === "RESERVES") {
    if (EXT_BEG_RE.test(lNoParen) && (mentionsProved || activeSection === "RESERVES" || /\bbalance|reserves?\b/i.test(lNoParen))) return "BEG_PROVED";
    if (EXT_END_RE.test(lNoParen) && (mentionsProved || activeSection === "RESERVES" || /\bbalance|reserves?\b/i.test(lNoParen))) return "END_PROVED";
  }
  if (/^total\s+(?:proved|proven\s+(?:and|&)\s+probable|2p)\s+(?:mineral\s+)?reserves?$/i.test(lNoParen)) return "END_PROVED";

  return null;
}

interface ExtractedCell {
  value: number;
  rawValue: number;
  label: string;
  ref: ExtractiveCellRef;
}

function findHeaderRowAndPeriods(sheet: XlsxSheetModel): {
  headerRow: number;
  periodCols: Array<{ col: number; label: string }>;
  labelCol: number;
} | null {
  const maxScanRows = Math.min(sheet.rowCount, 12);
  let bestRow = -1;
  let bestPeriods: Array<{ col: number; label: string }> = [];
  let bestLabelCol = 0;

  for (let r = 0; r < maxScanRows; r++) {
    const periods: Array<{ col: number; label: string }> = [];
    for (let c = 0; c < Math.min(sheet.colCount, 48); c++) {
      const cell = sheet.cells.get(`${colIdxToLetters(c)}${r + 1}`);
      if (!cell) continue;
      const raw = cell.evaluatedValue ?? cell.cachedValue;
      const text =
        typeof raw === "string"
          ? raw.trim()
          : typeof raw === "number" && Number.isInteger(raw) && raw >= 1990 && raw <= 2099
            ? String(raw)
            : "";
      if (!text) continue;
      if (parseExtPeriodOrder(text)) {
        periods.push({ col: c, label: text });
      }
    }
    if (periods.length > bestPeriods.length) {
      bestRow = r;
      bestPeriods = periods;
      const firstPeriodCol = periods[0]!.col;
      if (firstPeriodCol <= 0) {
        bestLabelCol = 1;
      } else {
        let bestCol = 0;
        let bestCount = -1;
        for (let lc = 0; lc < firstPeriodCol; lc++) {
          let cnt = 0;
          for (let rr = r + 1; rr < Math.min(sheet.rowCount, r + 50); rr++) {
            const c = sheet.cells.get(`${colIdxToLetters(lc)}${rr + 1}`);
            const v = c?.evaluatedValue ?? c?.cachedValue;
            if (typeof v === "string" && v.trim().length > 1) cnt++;
          }
          if (cnt > bestCount) {
            bestCount = cnt;
            bestCol = lc;
          }
        }
        bestLabelCol = bestCol;
      }
    }
  }
  if (bestRow < 0 || bestPeriods.length === 0) return null;
  return { headerRow: bestRow, periodCols: bestPeriods, labelCol: bestLabelCol };
}

function emptyReport(sourceName: string, currency: string, warnings: string[]): ExtractiveAuditReport {
  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency,
    volumeUnit: "MMBoe",
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 932 / SEC 4-10",
      periodCount: 0,
      volumeUnit: "MMBoe",
      hasReserveRollforward: false,
      hasDdaUop: false,
      hasSmogPv10: false,
      hasCeilingTest: false,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  };
}

export function runExtractiveAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: ExtractiveAuditOptions,
): ExtractiveAuditReport {
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "unknown";
  const warnings: string[] = [];
  const safeMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const wbCurrency = opts?.currency?.toUpperCase() ?? "USD";

  if (!wb || wb.sheets.length === 0) {
    return emptyReport(sourceName, wbCurrency, warnings);
  }

  const checks: ExtractiveAuditCheck[] = [];
  const schedule: ExtractivePeriodSchedule[] = [];
  let checkSeq = 1;
  const pushCheck = (c: Omit<ExtractiveAuditCheck, "id">) => {
    checks.push({ id: `EXT-${checkSeq++}`, ...c });
  };

  let anySheetMatched = false;
  let hasReserveRollforward = false;
  let hasDdaUop = false;
  let hasSmogPv10 = false;
  let hasCeilingTest = false;
  let hasAnyIfrs = false;
  let hasAnyGaap = false;
  let primaryCurrency: string | null = opts?.currency?.toUpperCase() ?? null;
  let primaryVolumeUnit = "MMBoe";
  let primarySheetName: string | null = null;
  const seenCurrencies = new Set<string>();

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    const headerInfo = findHeaderRowAndPeriods(sheet);
    if (!headerInfo) continue;

    const bannerParts: string[] = [sheet.name];
    for (let r = 0; r <= Math.min(sheet.rowCount - 1, headerInfo.headerRow); r++) {
      for (let c = 0; c < Math.min(sheet.colCount, 12); c++) {
        const cell = sheet.cells.get(`${colIdxToLetters(c)}${r + 1}`);
        if (!cell) continue;
        const v = cell.evaluatedValue ?? cell.cachedValue;
        if (typeof v === "string" && v.trim()) bannerParts.push(v.trim());
      }
    }
    const bannerText = bannerParts.join(" ");
    const sheetContext = isExtractiveContext(bannerText);

    const seenPeriodLabels = new Set<string>();
    const periodCols: Array<{ col: number; label: string }> = [];
    for (const pc of headerInfo.periodCols) {
      const normP = pc.label.toUpperCase();
      if (seenPeriodLabels.has(normP)) {
        warnings.push(`Sheet "${sheet.name}" has duplicate period column "${pc.label}" — keeping first occurrence.`);
        continue;
      }
      seenPeriodLabels.add(normP);
      periodCols.push(pc);
    }

    const matchedRows: Array<{ row: number; label: string; key: ExtKey; sectionMoneyScale?: number }> = [];
    const distinctKeys = new Set<ExtKey>();
    let activeSection: ActiveExtSection = undefined;
    let activeSectionMoneyScale: number | undefined = undefined;
    let consecutiveBlanks = 0;

    for (let r = headerInfo.headerRow + 1; r < sheet.rowCount; r++) {
      const lblCell = sheet.cells.get(`${colIdxToLetters(headerInfo.labelCol)}${r + 1}`);
      const lbl = lblCell ? String(lblCell.evaluatedValue ?? lblCell.cachedValue ?? "").trim() : "";
      if (!lbl) {
        consecutiveBlanks++;
        if (consecutiveBlanks >= 2) {
          activeSection = undefined;
          activeSectionMoneyScale = undefined;
        }
        continue;
      }
      consecutiveBlanks = 0;

      const rowHasNumericData = periodCols.some((pc) => {
        const c = sheet.cells.get(`${colIdxToLetters(pc.col)}${r + 1}`);
        return cellNumericValue(c) !== null || cellErrorCode(c) !== null;
      });
      if (!rowHasNumericData) {
        if (/\b(?:standardized\s+measure|\bsmog\b|pv[\s-]*10)\b/i.test(lbl)) activeSection = "SMOG";
        else if (/\b(?:full[\s-]*cost\s+ceiling|ceiling\s+test)\b/i.test(lbl)) activeSection = "CEILING";
        else if (/\b(?:dd&a|unit[\s-]*of[\s-]*production)\b/i.test(lbl)) activeSection = "DDA";
        else if (/\b(?:proved\s+(?:developed\s+(?:and|&)\s+undeveloped\s+)?reserves?|proven\s+(?:and|&)\s+probable\s+(?:mineral\s+)?reserves?|mineral\s+reserves?|reserve\s+rollforward)\b/i.test(lbl)) {
          activeSection = "RESERVES";
        }
        const secScale = inferMoneyScaleFromText(lbl);
        if (secScale !== 1) activeSectionMoneyScale = secScale;
      }

      const key = classifyExtractiveRow(lbl, activeSection);
      if (key) {
        if (key === "BEG_PROVED" || key === "END_PROVED") activeSection = "RESERVES";
        else if (key === "FUT_INFLOWS" || key === "SMOG") activeSection = "SMOG";
        else if (key === "CEILING_LIMIT") activeSection = "CEILING";
        matchedRows.push({ row: r, label: lbl, key, sectionMoneyScale: activeSectionMoneyScale });
        distinctKeys.add(key);
      }
    }

    const minKeys = sheetContext ? 2 : 3;
    const hasCoreAnchor =
      distinctKeys.has("BEG_PROVED") ||
      distinctKeys.has("END_PROVED") ||
      distinctKeys.has("SMOG") ||
      distinctKeys.has("PV10") ||
      distinctKeys.has("CEILING_LIMIT") ||
      distinctKeys.has("DEPLETABLE_POOL") ||
      distinctKeys.has("DDA_RATE");
    if (distinctKeys.size < minKeys || !hasCoreAnchor) continue;

    anySheetMatched = true;
    const sheetMoneyScale = inferMoneyScaleFromText(bannerText);
    const effectiveMaxMoneyScale = Math.max(sheetMoneyScale, ...matchedRows.map((mr) => mr.sectionMoneyScale ?? 1));
    const sheetCurrency = opts?.currency?.toUpperCase() ?? detectCurrencyFromText(bannerText) ?? wbCurrency;
    const sheetVolUnit = detectVolumeUnit(bannerText);
    seenCurrencies.add(sheetCurrency);
    if (!primaryCurrency) primaryCurrency = sheetCurrency;
    if (!primarySheetName) {
      primarySheetName = sheet.name;
      primaryVolumeUnit = sheetVolUnit;
    }

    const sheetIfrs = isIfrsExtContext(bannerText);
    const sheetGaap = isUsGaapExtContext(bannerText);
    if (sheetIfrs && !sheetGaap) hasAnyIfrs = true;
    else if (sheetIfrs && sheetGaap) {
      hasAnyIfrs = true;
      hasAnyGaap = true;
    } else {
      hasAnyGaap = true;
    }
    const stdTag = sheetIfrs && !sheetGaap ? "IFRS 6" : "ASC 932";

    const moneyTol = safeMat !== undefined ? safeMat : Math.max(0.01 * effectiveMaxMoneyScale, 1);
    const tolMoney = (exp: number, act: number) => Math.max(moneyTol, 1e-9 * Math.max(1, effectiveMaxMoneyScale, Math.abs(exp), Math.abs(act)));
    // RT52-14: Respect materiality=0 on volume checks (prevents suppressing ~$24M gold breaks in Moz!)
    const tolVol = (exp: number, act: number) =>
      safeMat === 0 ? 1e-6 * Math.max(1, Math.abs(exp), Math.abs(act)) : Math.max(0.01, 1e-6 * Math.max(1, Math.abs(exp), Math.abs(act)));
    // RT52-05: Magnitude-scaled rate tolerance so 10x errors on small $/cf rates never falsely pass!
    const tolRateFor = (expectedRate: number) =>
      safeMat === 0
        ? Math.max(1e-6, Math.abs(expectedRate) * 1e-6)
        : Math.min(0.02, Math.max(1e-4, Math.abs(expectedRate) * 0.005));
    const zeroCcy = fmtCurrency(0, sheetCurrency);

    const periodSnapshots: Array<{ period: string; colIdx: number; m: Map<ExtKey, ExtractedCell>; errKeys: Set<ExtKey> }> = [];
    for (let pcIdx = 0; pcIdx < periodCols.length; pcIdx++) {
      const pc = periodCols[pcIdx]!;
      const period = pc.label;
      const colLet = colIdxToLetters(pc.col);
      const m = new Map<ExtKey, ExtractedCell>();
      const errKeys = new Set<ExtKey>();

      for (const mr of matchedRows) {
        const addr = `${colLet}${mr.row + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const err = cellErrorCode(cell);
        if (err) {
          errKeys.add(mr.key);
          pushCheck({
            kind: "EXT_EVAL_ERROR",
            accountKey: `${mr.key}_ERR`,
            sheet: sheet.name,
            period,
            title: `Formula Error (${err}) on ${mr.label} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: "Finite numeric value",
            formattedActual: err,
            detail: `Cell ${sheet.name}!${addr} (${mr.label}) evaluated to ${err} — halts affected reserve/SMOG checks.`,
            refs: [{ sheet: sheet.name, address: addr, label: mr.label }],
          });
          continue;
        }
        const rawNum = cellNumericValue(cell);
        if (rawNum === null) continue;
        let val: number;
        if (VOLUME_KEYS.has(mr.key) || UNIT_RATE_KEYS.has(mr.key)) {
          val = rawNum; // Keep volumes in sheet's native volume unit (e.g. MMBoe) and DD&A rate in $/unit!
        } else {
          const localScale = inferMoneyScaleFromText(mr.label);
          const appliedScale = localScale !== 1 ? localScale : mr.sectionMoneyScale ?? sheetMoneyScale;
          val = rawNum * appliedScale;
        }
        if (m.has(mr.key)) {
          warnings.push(`Sheet "${sheet.name}" (${period}) has duplicate row matching ${mr.key} ("${mr.label}") — keeping first occurrence.`);
          continue;
        }
        m.set(mr.key, {
          value: val,
          rawValue: rawNum,
          label: mr.label,
          ref: { sheet: sheet.name, address: addr, label: mr.label },
        });
      }
      periodSnapshots.push({ period, colIdx: pcIdx, m, errKeys });
    }

    // RT52-06: Infer bare-date spacing (3m = quarterly, 6m = semi-annual, 1m = monthly, 12m = annual) across sheet periods!
    const dateMonthVals = periodSnapshots
      .map((s) => parseExtPeriodOrder(s.period)?.dateMonthIndex)
      .filter((v): v is number => v !== undefined)
      .sort((a, b) => a - b);
    let inferredDateStepMonths = 12;
    if (dateMonthVals.length >= 2) {
      let minPosDiff = Infinity;
      for (let i = 1; i < dateMonthVals.length; i++) {
        const diff = dateMonthVals[i]! - dateMonthVals[i - 1]!;
        if (diff > 0 && diff < minPosDiff) minPosDiff = diff;
      }
      if (minPosDiff === 1 || minPosDiff === 3 || minPosDiff === 6 || minPosDiff === 12) {
        inferredDateStepMonths = minPosDiff;
      }
    }
    const resolvePeriod = (label: string): ParsedExtPeriod | null => {
      const p = parseExtPeriodOrder(label);
      if (!p) return null;
      if (p.granularity === "DATE_AUTO" && p.dateMonthIndex !== undefined) {
        if (inferredDateStepMonths === 3) {
          return { granularity: "QUARTER", seq: Math.floor(p.dateMonthIndex / 3), endSortKey: p.endSortKey, periodsPerYear: 4 };
        }
        if (inferredDateStepMonths === 6) {
          return { granularity: "HALF", seq: Math.floor(p.dateMonthIndex / 6), endSortKey: p.endSortKey, periodsPerYear: 2 };
        }
        if (inferredDateStepMonths === 1) {
          return { granularity: "MONTH", seq: p.dateMonthIndex, endSortKey: p.endSortKey, periodsPerYear: 12 };
        }
        return { granularity: `YEAR_M${p.dateMonthIndex % 12}`, seq: Math.floor(p.dateMonthIndex / 12), endSortKey: p.endSortKey, periodsPerYear: 1 };
      }
      return p;
    };

    // Total-order chronological carryforwards (End Proved Reserves & SMOG)
    const chronoSnapshots = [...periodSnapshots].sort((a, b) => {
      const pa = resolvePeriod(a.period);
      const pb = resolvePeriod(b.period);
      const ga = pa?.granularity ?? "";
      const gb = pb?.granularity ?? "";
      if (ga !== gb) return ga < gb ? -1 : 1;
      if (pa && pb && pa.seq !== pb.seq) return pa.seq - pb.seq;
      return a.colIdx - b.colIdx;
    });
    const prevProvedByPeriod = new Map<string, { period: string; val: number; ref: ExtractiveCellRef }>();
    const prevSmogByPeriod = new Map<string, { period: string; val: number; ref: ExtractiveCellRef }>();
    for (let i = 1; i < chronoSnapshots.length; i++) {
      const prev = chronoSnapshots[i - 1]!;
      const cur = chronoSnapshots[i]!;
      const pp = resolvePeriod(prev.period);
      const cp = resolvePeriod(cur.period);
      if (pp && cp && pp.granularity === cp.granularity && cp.seq === pp.seq + 1) {
        const pRes = prev.m.get("END_PROVED");
        if (pRes && !prev.errKeys.has("END_PROVED")) prevProvedByPeriod.set(cur.period, { period: prev.period, val: pRes.value, ref: pRes.ref });
        const pSmog = prev.m.get("SMOG");
        if (pSmog && !prev.errKeys.has("SMOG")) prevSmogByPeriod.set(cur.period, { period: prev.period, val: pSmog.value, ref: pSmog.ref });
      }
    }

    // Shared volume unit base multiplier (RT52-04)
    const volUnitMultiplier = volumeUnitToBase(sheetVolUnit);

    for (const { period, m, errKeys } of periodSnapshots) {
      if (m.size === 0 && errKeys.size === 0) continue;
      const hasErr = (...keys: ExtKey[]) => keys.some((k) => errKeys.has(k));
      const periodMeta = resolvePeriod(period);
      const periodsPerYear = periodMeta?.periodsPerYear ?? 1;

      const begProved = m.get("BEG_PROVED");
      const revisions = m.get("REVISIONS");
      const extensions = m.get("EXTENSIONS");
      const improvedRec = m.get("IMPROVED_REC");
      const purchases = m.get("PURCHASES");
      const sales = m.get("SALES");
      const production = m.get("PRODUCTION");
      const endProved = m.get("END_PROVED");
      const provedDev = m.get("PROVED_DEV");
      const provedUndev = m.get("PROVED_UNDEV");

      const deplPool = m.get("DEPLETABLE_POOL");
      const ddaRate = m.get("DDA_RATE");
      const ddaRateUnitMult = ddaRate ? detectRateUnitMultiplier(ddaRate.label, sheetVolUnit) : 1;
      const effectiveVolPerRateUnit = volUnitMultiplier / ddaRateUnitMult;
      const ddaExp = m.get("DDA_EXPENSE");

      const futInflows = m.get("FUT_INFLOWS");
      const futProdCosts = m.get("FUT_PROD_COSTS");
      const futDevCosts = m.get("FUT_DEV_COSTS");
      const futProdDevCosts = m.get("FUT_PROD_DEV_COSTS");
      const futPreTax = m.get("FUT_PRETAX_NCF");
      const futTaxes = m.get("FUT_TAXES");
      const futAfterTax = m.get("FUT_AFTERTAX_NCF");
      const disc10 = m.get("DISCOUNT_10PCT");
      const smog = m.get("SMOG");
      const pv10 = m.get("PV10");
      const pv10TaxDisc = m.get("PV10_TAX_DISC");
      const begSmog = m.get("BEG_SMOG");

      const unevalProps = m.get("UNEVAL_PROPS");
      const ceilTax = m.get("CEILING_TAX");
      const ceilLimit = m.get("CEILING_LIMIT");
      const netCapProps = m.get("NET_CAP_PROPS");
      const ceilCushion = m.get("CEILING_CUSHION");
      const ceilImpairment = m.get("CEILING_IMPAIRMENT");

      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        volumeUnit: sheetVolUnit,
        period,
        periodIndex: schedule.length,
        begProvedReserves: begProved?.value,
        revisions: revisions?.value,
        extensionsDiscoveries: extensions?.value,
        improvedRecovery: improvedRec?.value,
        purchasesInPlace: purchases?.value,
        salesInPlace: sales?.value,
        production: production?.value,
        endProvedReserves: endProved?.value,
        provedDeveloped: provedDev?.value,
        provedUndeveloped: provedUndev?.value,
        depletableCostPool: deplPool?.value,
        ddaRatePerUnit: ddaRate?.value,
        ddaRateUnitMultiplier: ddaRateUnitMult,
        ddaExpense: ddaExp?.value,
        futureCashInflows: futInflows?.value,
        futureProductionCosts: futProdCosts?.value,
        futureDevelopmentCosts: futDevCosts?.value,
        futureProdDevCosts: futProdDevCosts?.value,
        futurePreTaxNetCashFlows: futPreTax?.value,
        futureIncomeTaxes: futTaxes?.value,
        futureAfterTaxNetCashFlows: futAfterTax?.value,
        discount10Pct: disc10?.value,
        smogAfterTax: smog?.value,
        pv10PreTax: pv10?.value,
        pv10TaxDiscount: pv10TaxDisc?.value,
        begSmog: begSmog?.value,
        unevaluatedProperties: unevalProps?.value,
        ceilingTaxEffect: ceilTax?.value,
        ceilingLimit: ceilLimit?.value,
        netCapitalizedProperties: netCapProps?.value,
        ceilingCushion: ceilCushion?.value,
        ceilingImpairment: ceilImpairment?.value,
        refs: Array.from(m.values()).map((v) => v.ref),
      });

      // Domain-Bound Guards (RT52-10: include DEPLETABLE_POOL, DDA_RATE, FUT_INFLOWS, UNEVAL_PROPS, NET_CAP_PROPS!)
      const checkNonNegVol = (cell: ExtractedCell | undefined, key: ExtKey, name: string) => {
        if (!hasErr(key) && cell && cell.value < -1e-6) {
          pushCheck({
            kind: "EXT_RESERVE_ROLLFORWARD_PROOF",
            accountKey: `${key}_DOMAIN`,
            sheet: sheet.name,
            period,
            title: `Invalid Negative ${name} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: `>= 0.00 ${sheetVolUnit}`,
            formattedActual: fmtVol(cell.value, sheetVolUnit),
            detail: `${name} (${fmtVol(cell.value, sheetVolUnit)}) cannot be negative.`,
            refs: [cell.ref],
          });
        }
      };
      const checkNonNegMoney = (cell: ExtractedCell | undefined, key: ExtKey, name: string, kind: ExtractiveAuditCheck["kind"]) => {
        if (!hasErr(key) && cell && cell.value < -1e-6) {
          pushCheck({
            kind,
            accountKey: `${key}_DOMAIN`,
            sheet: sheet.name,
            period,
            title: `Invalid Negative ${name} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: `>= ${zeroCcy}`,
            formattedActual: fmtCurrency(cell.value, sheetCurrency),
            detail: `${name} (${fmtCurrency(cell.value, sheetCurrency)}) cannot be negative.`,
            refs: [cell.ref],
          });
        }
      };
      checkNonNegVol(begProved, "BEG_PROVED", "Beginning Proved Reserves");
      checkNonNegVol(endProved, "END_PROVED", "Ending Proved Reserves");
      checkNonNegVol(provedDev, "PROVED_DEV", "Proved Developed Reserves");
      checkNonNegVol(provedUndev, "PROVED_UNDEV", "Proved Undeveloped Reserves");
      checkNonNegMoney(deplPool, "DEPLETABLE_POOL", "Depletable Cost Pool", "EXT_DDA_UOP_PROOF");
      checkNonNegMoney(ddaRate, "DDA_RATE", "DD&A Rate", "EXT_DDA_UOP_PROOF");
      checkNonNegMoney(futInflows, "FUT_INFLOWS", "Future Cash Inflows", "EXT_SMOG_PV10_PROOF");
      checkNonNegMoney(unevalProps, "UNEVAL_PROPS", "Unevaluated Properties", "EXT_CEILING_TEST_PROOF");
      checkNonNegMoney(netCapProps, "NET_CAP_PROPS", "Net Capitalized Oil & Gas Properties", "EXT_CEILING_TEST_PROOF");

      // ── CHECK 1A: ASC 932-235 Proved Reserves Rollforward Proof ──
      if (
        !hasErr("BEG_PROVED", "REVISIONS", "EXTENSIONS", "IMPROVED_REC", "PURCHASES", "SALES", "PRODUCTION", "END_PROVED") &&
        begProved &&
        endProved &&
        begProved.value >= 0 &&
        endProved.value >= 0 &&
        (revisions || extensions || improvedRec || purchases || sales || production)
      ) {
        hasReserveRollforward = true;
        // Production & Sales of minerals in place reduce reserves regardless of positive/negative presentation!
        const expEnd =
          begProved.value +
          (revisions?.value ?? 0) +
          (extensions?.value ?? 0) +
          (improvedRec?.value ?? 0) +
          (purchases?.value ?? 0) -
          Math.abs(sales?.value ?? 0) -
          Math.abs(production?.value ?? 0);
        const ok = Math.abs(endProved.value - expEnd) <= tolVol(expEnd, endProved.value);
        pushCheck({
          kind: "EXT_RESERVE_ROLLFORWARD_PROOF",
          accountKey: "EXT_PROVED_RESERVE_RF",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Proved Reserves Rollforward Proof (${period})` : `${stdTag} Proved Reserves Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEnd,
          actualValue: endProved.value,
          formattedExpected: fmtVol(expEnd, sheetVolUnit),
          formattedActual: fmtVol(endProved.value, sheetVolUnit),
          detail: ok
            ? `Beg Proved (${fmtVol(begProved.value, sheetVolUnit)}) + Additions/Revisions − Sales/Production ties to End Proved (${fmtVol(endProved.value, sheetVolUnit)}).`
            : `Expected Ending Proved Reserves ${fmtVol(expEnd, sheetVolUnit)}, but schedule reports ${fmtVol(endProved.value, sheetVolUnit)}.`,
          refs: [begProved.ref, revisions?.ref, extensions?.ref, improvedRec?.ref, purchases?.ref, sales?.ref, production?.ref, endProved.ref].filter(
            (x): x is ExtractiveCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 1B: Proved Developed + Proved Undeveloped === Total End Proved Reserves ──
      if (!hasErr("PROVED_DEV", "PROVED_UNDEV", "END_PROVED") && provedDev && provedUndev && endProved && provedDev.value >= 0 && provedUndev.value >= 0 && endProved.value >= 0) {
        hasReserveRollforward = true;
        const expTotal = provedDev.value + provedUndev.value;
        const ok = Math.abs(endProved.value - expTotal) <= tolVol(expTotal, endProved.value);
        pushCheck({
          kind: "EXT_RESERVE_ROLLFORWARD_PROOF",
          accountKey: "EXT_PDP_PUD_SUM",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Proved Developed + Undeveloped Sum Proof (${period})` : `${stdTag} Proved Developed + Undeveloped Sum Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expTotal,
          actualValue: endProved.value,
          formattedExpected: fmtVol(expTotal, sheetVolUnit),
          formattedActual: fmtVol(endProved.value, sheetVolUnit),
          detail: ok
            ? `Proved Developed (${fmtVol(provedDev.value, sheetVolUnit)}) + Proved Undeveloped (${fmtVol(provedUndev.value, sheetVolUnit)}) ties to Total Proved (${fmtVol(endProved.value, sheetVolUnit)}).`
            : `PDP + PUD (${fmtVol(expTotal, sheetVolUnit)}) does not tie to Total Proved Reserves (${fmtVol(endProved.value, sheetVolUnit)}).`,
          refs: [provedDev.ref, provedUndev.ref, endProved.ref],
        });
      }

      // ── CHECK 2: ASC 932-360 Unit-of-Production DD&A Proofs (RT52-04, RT52-05, RT52-10, RT52-15) ──
      const prodMag = production ? Math.abs(production.value) : undefined;
      if (!hasErr("DEPLETABLE_POOL", "DDA_RATE", "PRODUCTION") && deplPool && ddaRate && deplPool.value >= 0 && ddaRate.value >= 0) {
        // Build denominator candidates scoped strictly to error-free reserve anchors!
        // RT52-10: GAAP requires (Reserves + Production) when Production > 0; only allow raw End Proved when Production is absent or 0!
        const rateCands: Array<{ rate: number; label: string; refs: ExtractiveCellRef[] }> = [];
        if (!hasErr("END_PROVED") && endProved && endProved.value >= 0) {
          if (prodMag !== undefined && prodMag > 1e-6) {
            const denom = endProved.value + prodMag;
            rateCands.push({
              rate: deplPool.value / (denom * effectiveVolPerRateUnit),
              label: "End Proved + Production",
              refs: [deplPool.ref, endProved.ref, production!.ref, ddaRate.ref],
            });
            // SEC Reg S-X 4-10(c)(3) Full-Cost pool adds Future Development Costs!
            if (!hasErr("FUT_DEV_COSTS") && futDevCosts) {
              rateCands.push({
                rate: (deplPool.value + Math.abs(futDevCosts.value)) / (denom * effectiveVolPerRateUnit),
                label: "Full-Cost (Pool + Future Dev Costs) ÷ (End Proved + Production)",
                refs: [deplPool.ref, futDevCosts.ref, endProved.ref, production!.ref, ddaRate.ref],
              });
            }
          } else if (endProved.value > 1e-6) {
            rateCands.push({
              rate: deplPool.value / (endProved.value * effectiveVolPerRateUnit),
              label: "End Proved Reserves",
              refs: [deplPool.ref, endProved.ref, ddaRate.ref],
            });
          }
        }
        if (!hasErr("PROVED_DEV") && provedDev && provedDev.value >= 0 && prodMag !== undefined && prodMag > 1e-6) {
          const denom = provedDev.value + prodMag;
          rateCands.push({
            rate: deplPool.value / (denom * effectiveVolPerRateUnit),
            label: "Proved Developed + Production",
            refs: [deplPool.ref, provedDev.ref, production!.ref, ddaRate.ref],
          });
        }
        if (rateCands.length > 0) {
          hasDdaUop = true;
          const matched = rateCands.find((rc) => Math.abs(ddaRate.value - rc.rate) <= tolRateFor(rc.rate));
          const chosen = matched ?? rateCands[0]!;
          const ok = Boolean(matched);
          pushCheck({
            kind: "EXT_DDA_UOP_PROOF",
            accountKey: "EXT_DDA_RATE_PROOF",
            sheet: sheet.name,
            period,
            title: ok ? `ASC 932-360 UOP DD&A Rate Proof (${period})` : `ASC 932-360 UOP DD&A Rate Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: chosen.rate,
            actualValue: ddaRate.value,
            formattedExpected: `${fmtCurrency(chosen.rate, sheetCurrency)}/unit`,
            formattedActual: `${fmtCurrency(ddaRate.value, sheetCurrency)}/unit`,
            detail: ok
              ? `Depletable Pool (${fmtCurrency(deplPool.value, sheetCurrency)}) ÷ ${chosen.label} ties to DD&A Rate (${fmtCurrency(ddaRate.value, sheetCurrency)}/unit).`
              : `Expected DD&A Rate ${fmtCurrency(chosen.rate, sheetCurrency)}/unit (${chosen.label}), but schedule reports ${fmtCurrency(ddaRate.value, sheetCurrency)}/unit.`,
            refs: chosen.refs,
          });
        }
      }
      if (!hasErr("PRODUCTION", "DDA_RATE", "DDA_EXPENSE") && prodMag !== undefined && ddaRate && ddaRate.value >= 0 && ddaExp) {
        hasDdaUop = true;
        const expDda = prodMag * effectiveVolPerRateUnit * ddaRate.value;
        const actDda = Math.abs(ddaExp.value);
        const ok = Math.abs(actDda - expDda) <= tolMoney(expDda, actDda);
        pushCheck({
          kind: "EXT_DDA_UOP_PROOF",
          accountKey: "EXT_DDA_EXPENSE_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Unit-of-Production DD&A Expense Proof (${period})` : `Unit-of-Production DD&A Expense Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expDda,
          actualValue: actDda,
          formattedExpected: fmtCurrency(expDda, sheetCurrency),
          formattedActual: fmtCurrency(actDda, sheetCurrency),
          detail: ok
            ? `Production (${fmtVol(prodMag, sheetVolUnit)}) × DD&A Rate (${fmtCurrency(ddaRate.value, sheetCurrency)}/unit) ties to DD&A Expense (${fmtCurrency(actDda, sheetCurrency)}).`
            : `Expected DD&A Expense ${fmtCurrency(expDda, sheetCurrency)}, but schedule reports ${fmtCurrency(actDda, sheetCurrency)}.`,
          refs: [production!.ref, ddaRate.ref, ddaExp.ref],
        });
      }

      // ── CHECK 3: ASC 932-235-50-31 Standardized Measure (SMOG) & PV-10 Proofs ──
      const futTotalOpDevCosts = futProdDevCosts
        ? Math.abs(futProdDevCosts.value)
        : futProdCosts || futDevCosts
          ? Math.abs(futProdCosts?.value ?? 0) + Math.abs(futDevCosts?.value ?? 0)
          : undefined;
      const futCostErr = futProdDevCosts ? hasErr("FUT_PROD_DEV_COSTS") : hasErr("FUT_PROD_COSTS", "FUT_DEV_COSTS");
      if (!hasErr("FUT_INFLOWS", "FUT_PRETAX_NCF") && !futCostErr && futInflows && futInflows.value >= 0 && futPreTax && futTotalOpDevCosts !== undefined) {
        hasSmogPv10 = true;
        const expPreTax = futInflows.value - futTotalOpDevCosts;
        const ok = Math.abs(futPreTax.value - expPreTax) <= tolMoney(expPreTax, futPreTax.value);
        pushCheck({
          kind: "EXT_SMOG_PV10_PROOF",
          accountKey: "EXT_SMOG_PRETAX_NCF",
          sheet: sheet.name,
          period,
          title: ok ? `SMOG Pre-Tax Future Net Cash Flows Proof (${period})` : `SMOG Pre-Tax Future Net Cash Flows Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expPreTax,
          actualValue: futPreTax.value,
          formattedExpected: fmtCurrency(expPreTax, sheetCurrency),
          formattedActual: fmtCurrency(futPreTax.value, sheetCurrency),
          detail: ok
            ? `Future Inflows (${fmtCurrency(futInflows.value, sheetCurrency)}) − Production & Development Costs ties to Pre-Tax Net Cash Flows (${fmtCurrency(futPreTax.value, sheetCurrency)}).`
            : `Expected Pre-Tax Future Net Cash Flows ${fmtCurrency(expPreTax, sheetCurrency)}, but schedule reports ${fmtCurrency(futPreTax.value, sheetCurrency)}.`,
          refs: [futInflows.ref, futProdDevCosts?.ref, futProdCosts?.ref, futDevCosts?.ref, futPreTax.ref].filter((x): x is ExtractiveCellRef => Boolean(x)),
        });
      }
      if (!hasErr("FUT_PRETAX_NCF", "FUT_TAXES", "FUT_AFTERTAX_NCF") && futPreTax && futTaxes && futAfterTax) {
        hasSmogPv10 = true;
        const expAfterTax = futPreTax.value - Math.abs(futTaxes.value);
        const ok = Math.abs(futAfterTax.value - expAfterTax) <= tolMoney(expAfterTax, futAfterTax.value);
        pushCheck({
          kind: "EXT_SMOG_PV10_PROOF",
          accountKey: "EXT_SMOG_AFTERTAX_NCF",
          sheet: sheet.name,
          period,
          title: ok ? `SMOG After-Tax Future Net Cash Flows Proof (${period})` : `SMOG After-Tax Future Net Cash Flows Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expAfterTax,
          actualValue: futAfterTax.value,
          formattedExpected: fmtCurrency(expAfterTax, sheetCurrency),
          formattedActual: fmtCurrency(futAfterTax.value, sheetCurrency),
          detail: ok
            ? `Pre-Tax Future Net Cash Flows (${fmtCurrency(futPreTax.value, sheetCurrency)}) − Future Income Taxes (${fmtCurrency(Math.abs(futTaxes.value), sheetCurrency)}) ties to After-Tax Net Cash Flows (${fmtCurrency(futAfterTax.value, sheetCurrency)}).`
            : `Expected After-Tax Future Net Cash Flows ${fmtCurrency(expAfterTax, sheetCurrency)}, but schedule reports ${fmtCurrency(futAfterTax.value, sheetCurrency)}.`,
          refs: [futPreTax.ref, futTaxes.ref, futAfterTax.ref],
        });
      }
      // SMOG = After-Tax NCF - 10% Discount (or Inflows - Prod/Dev - Taxes - 10% Discount when subtotals omitted!)
      const ncfForSmog = futAfterTax
        ? futAfterTax.value
        : futPreTax && futTaxes
          ? futPreTax.value - Math.abs(futTaxes.value)
          : futInflows && futInflows.value >= 0 && futTotalOpDevCosts !== undefined
            ? futInflows.value - futTotalOpDevCosts - Math.abs(futTaxes?.value ?? 0)
            : undefined;
      const smogSrcErr = futAfterTax
        ? hasErr("FUT_AFTERTAX_NCF")
        : futPreTax
          ? hasErr("FUT_PRETAX_NCF", "FUT_TAXES")
          : hasErr("FUT_INFLOWS", "FUT_TAXES") || futCostErr;
      if (!hasErr("DISCOUNT_10PCT", "SMOG") && !smogSrcErr && ncfForSmog !== undefined && disc10 && smog) {
        hasSmogPv10 = true;
        const expSmog = ncfForSmog - Math.abs(disc10.value);
        const ok = Math.abs(smog.value - expSmog) <= tolMoney(expSmog, smog.value);
        pushCheck({
          kind: "EXT_SMOG_PV10_PROOF",
          accountKey: "EXT_SMOG_FINAL_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `ASC 932 Standardized Measure (SMOG) Proof (${period})` : `ASC 932 Standardized Measure (SMOG) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expSmog,
          actualValue: smog.value,
          formattedExpected: fmtCurrency(expSmog, sheetCurrency),
          formattedActual: fmtCurrency(smog.value, sheetCurrency),
          detail: ok
            ? `After-Tax Future Net Cash Flows (${fmtCurrency(ncfForSmog, sheetCurrency)}) − 10% Annual Discount (${fmtCurrency(Math.abs(disc10.value), sheetCurrency)}) ties to Standardized Measure (${fmtCurrency(smog.value, sheetCurrency)}).`
            : `Expected Standardized Measure ${fmtCurrency(expSmog, sheetCurrency)}, but schedule reports ${fmtCurrency(smog.value, sheetCurrency)}.`,
          refs: [futAfterTax?.ref, futPreTax?.ref, futInflows?.ref, disc10.ref, smog.ref].filter((x): x is ExtractiveCellRef => Boolean(x)),
        });
      }

      // RT52-09: Pre-Tax PV-10 Audit Proof (exact PV-10 - PV(Taxes) = SMOG, or Pre-Tax PV-10 vs SMOG & Future Taxes bounds!)
      if (!hasErr("PV10", "PV10_TAX_DISC", "SMOG") && pv10 && pv10TaxDisc && smog) {
        hasSmogPv10 = true;
        const expSmogFromPv10 = pv10.value - Math.abs(pv10TaxDisc.value);
        const ok = Math.abs(smog.value - expSmogFromPv10) <= tolMoney(expSmogFromPv10, smog.value);
        pushCheck({
          kind: "EXT_SMOG_PV10_PROOF",
          accountKey: "EXT_PV10_SMOG_BRIDGE",
          sheet: sheet.name,
          period,
          title: ok ? `Pre-Tax PV-10 to SMOG Tax Bridge Proof (${period})` : `Pre-Tax PV-10 to SMOG Tax Bridge Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expSmogFromPv10,
          actualValue: smog.value,
          formattedExpected: fmtCurrency(expSmogFromPv10, sheetCurrency),
          formattedActual: fmtCurrency(smog.value, sheetCurrency),
          detail: ok
            ? `Pre-Tax PV-10 (${fmtCurrency(pv10.value, sheetCurrency)}) − PV of Future Taxes (${fmtCurrency(Math.abs(pv10TaxDisc.value), sheetCurrency)}) ties to SMOG (${fmtCurrency(smog.value, sheetCurrency)}).`
            : `Expected SMOG ${fmtCurrency(expSmogFromPv10, sheetCurrency)} from PV-10 bridge, but schedule reports ${fmtCurrency(smog.value, sheetCurrency)}.`,
          refs: [pv10.ref, pv10TaxDisc.ref, smog.ref],
        });
      } else if (!hasErr("PV10", "SMOG", "FUT_TAXES") && pv10 && smog) {
        // Mathematical identity: SMOG = PV-10 - PV(Future Income Taxes) => when undiscounted Future Taxes >= 0:
        //   0 <= (PV-10 - SMOG) <= Undiscounted Future Income Taxes (and PV-10 <= Pre-Tax NCF when pre-tax NCF > 0)!
        const impliedTaxPv = pv10.value - smog.value;
        const maxTaxBound = futTaxes ? Math.abs(futTaxes.value) : futPreTax ? Math.max(0, futPreTax.value - smog.value) : undefined;
        const t = tolMoney(pv10.value, smog.value);
        const belowSmog = impliedTaxPv < -t;
        const aboveMaxTax = maxTaxBound !== undefined && impliedTaxPv > maxTaxBound + t;
        const abovePreTaxNcf = futPreTax && futPreTax.value > 0 && pv10.value > futPreTax.value + t;
        if (belowSmog || aboveMaxTax || abovePreTaxNcf) {
          hasSmogPv10 = true;
          pushCheck({
            kind: "EXT_SMOG_PV10_PROOF",
            accountKey: "EXT_PV10_BOUNDS_PROOF",
            sheet: sheet.name,
            period,
            title: `Pre-Tax PV-10 vs SMOG Reconciliation Break (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: maxTaxBound !== undefined ? smog.value + maxTaxBound : smog.value,
            actualValue: pv10.value,
            formattedExpected:
              maxTaxBound !== undefined
                ? `[${fmtCurrency(smog.value, sheetCurrency)}, ${fmtCurrency(smog.value + maxTaxBound, sheetCurrency)}]`
                : `>= ${fmtCurrency(smog.value, sheetCurrency)}`,
            formattedActual: fmtCurrency(pv10.value, sheetCurrency),
            detail: belowSmog
              ? `Pre-Tax PV-10 (${fmtCurrency(pv10.value, sheetCurrency)}) is below After-Tax SMOG (${fmtCurrency(smog.value, sheetCurrency)}).`
              : `Implied PV of future income taxes (${fmtCurrency(impliedTaxPv, sheetCurrency)}) exceeds undiscounted Future Income Taxes / Pre-Tax NCF bounds.`,
            refs: [pv10.ref, smog.ref, futTaxes?.ref, futPreTax?.ref].filter((x): x is ExtractiveCellRef => Boolean(x)),
          });
        } else {
          hasSmogPv10 = true;
          pushCheck({
            kind: "EXT_SMOG_PV10_PROOF",
            accountKey: "EXT_PV10_BOUNDS_PROOF",
            sheet: sheet.name,
            period,
            title: `Pre-Tax PV-10 vs SMOG Consistency Proof (${period})`,
            status: "PASS",
            severity: "GREEN",
            expectedValue: pv10.value,
            actualValue: pv10.value,
            formattedExpected: fmtCurrency(pv10.value, sheetCurrency),
            formattedActual: fmtCurrency(pv10.value, sheetCurrency),
            detail: `Pre-Tax PV-10 (${fmtCurrency(pv10.value, sheetCurrency)}) reconciles consistently above After-Tax SMOG (${fmtCurrency(smog.value, sheetCurrency)}) within undiscounted tax bounds.`,
            refs: [pv10.ref, smog.ref, futTaxes?.ref].filter((x): x is ExtractiveCellRef => Boolean(x)),
          });
        }
      }

      // ── CHECK 4: SEC Reg S-X Rule 4-10 Full-Cost Ceiling Test Proofs (RT52-03, RT52-09) ──
      const ceilBase = smog ?? pv10;
      const ceilBaseErr = smog ? hasErr("SMOG") : hasErr("PV10");
      if (!ceilBaseErr && !hasErr("UNEVAL_PROPS", "CEILING_TAX", "CEILING_LIMIT") && ceilBase && ceilLimit && (unevalProps || ceilTax) && (!unevalProps || unevalProps.value >= 0)) {
        hasCeilingTest = true;
        const basePlusUneval = ceilBase.value + (unevalProps?.value ?? 0);
        // RT52-09: Support both tax deduction (positive or parenthesized outflow) AND tax benefit (negative or labeled benefit/credit)!
        const isTaxBenefitLabel = ceilTax ? /\b(?:benefit|credit)\b/i.test(ceilTax.label) : false;
        const expCeilCandidates: number[] = [];
        if (!ceilTax) {
          expCeilCandidates.push(basePlusUneval);
        } else if (isTaxBenefitLabel) {
          expCeilCandidates.push(basePlusUneval + Math.abs(ceilTax.value));
        } else if (ceilTax.value < 0) {
          // Negative value could be either a tax benefit (+|tax|) or parenthesized tax deduction (-|tax|)
          expCeilCandidates.push(basePlusUneval - ceilTax.value, basePlusUneval - Math.abs(ceilTax.value));
        } else {
          expCeilCandidates.push(basePlusUneval - ceilTax.value);
        }
        const matchedCeil = expCeilCandidates.find((cand) => Math.abs(ceilLimit.value - cand) <= tolMoney(cand, ceilLimit.value));
        const expCeil = matchedCeil ?? expCeilCandidates[0]!;
        const ok = matchedCeil !== undefined;
        pushCheck({
          kind: "EXT_CEILING_TEST_PROOF",
          accountKey: "EXT_CEILING_LIMIT_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `SEC Rule 4-10 Full-Cost Ceiling Limit Proof (${period})` : `SEC Rule 4-10 Full-Cost Ceiling Limit Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expCeil,
          actualValue: ceilLimit.value,
          formattedExpected: fmtCurrency(expCeil, sheetCurrency),
          formattedActual: fmtCurrency(ceilLimit.value, sheetCurrency),
          detail: ok
            ? `${smog ? "SMOG" : "PV-10"} (${fmtCurrency(ceilBase.value, sheetCurrency)}) + Unevaluated Properties (${fmtCurrency(unevalProps?.value ?? 0, sheetCurrency)})${ceilTax ? ` ± Tax Effect (${fmtCurrency(ceilTax.value, sheetCurrency)})` : ""} ties to Full-Cost Ceiling Limit (${fmtCurrency(ceilLimit.value, sheetCurrency)}).`
            : `Expected Full-Cost Ceiling Limit ${fmtCurrency(expCeil, sheetCurrency)}, but schedule reports ${fmtCurrency(ceilLimit.value, sheetCurrency)}.`,
          refs: [ceilBase.ref, unevalProps?.ref, ceilTax?.ref, ceilLimit.ref].filter((x): x is ExtractiveCellRef => Boolean(x)),
        });
      }
      if (!hasErr("CEILING_LIMIT", "NET_CAP_PROPS", "CEILING_CUSHION") && ceilLimit && netCapProps && netCapProps.value >= 0 && ceilCushion) {
        hasCeilingTest = true;
        const expCush = ceilLimit.value - netCapProps.value;
        const ok = Math.abs(ceilCushion.value - expCush) <= tolMoney(expCush, ceilCushion.value);
        pushCheck({
          kind: "EXT_CEILING_TEST_PROOF",
          accountKey: "EXT_CEILING_CUSHION_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Full-Cost Ceiling Cushion/(Impairment) Proof (${period})` : `Full-Cost Ceiling Cushion/(Impairment) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expCush,
          actualValue: ceilCushion.value,
          formattedExpected: fmtCurrency(expCush, sheetCurrency),
          formattedActual: fmtCurrency(ceilCushion.value, sheetCurrency),
          detail: ok
            ? `Ceiling Limit (${fmtCurrency(ceilLimit.value, sheetCurrency)}) − Net Capitalized Properties (${fmtCurrency(netCapProps.value, sheetCurrency)}) ties to Ceiling Cushion (${fmtCurrency(ceilCushion.value, sheetCurrency)}).`
            : `Expected Ceiling Cushion ${fmtCurrency(expCush, sheetCurrency)}, but schedule reports ${fmtCurrency(ceilCushion.value, sheetCurrency)}.`,
          refs: [ceilLimit.ref, netCapProps.ref, ceilCushion.ref],
        });
      }
      // RT52-03: Separate SEC Rule 4-10 Ceiling Impairment / Write-Down proof!
      if (!hasErr("CEILING_LIMIT", "NET_CAP_PROPS", "CEILING_IMPAIRMENT") && ceilLimit && netCapProps && netCapProps.value >= 0 && ceilImpairment) {
        hasCeilingTest = true;
        const expImp = Math.max(0, netCapProps.value - ceilLimit.value);
        const actImp = Math.abs(ceilImpairment.value);
        const ok = Math.abs(actImp - expImp) <= tolMoney(expImp, actImp);
        pushCheck({
          kind: "EXT_CEILING_TEST_PROOF",
          accountKey: "EXT_CEILING_IMPAIRMENT_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `SEC Rule 4-10 Ceiling Impairment Proof (${period})` : `SEC Rule 4-10 Ceiling Impairment Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expImp,
          actualValue: actImp,
          formattedExpected: fmtCurrency(expImp, sheetCurrency),
          formattedActual: fmtCurrency(actImp, sheetCurrency),
          detail: ok
            ? `MAX(0, Net Capitalized Properties ${fmtCurrency(netCapProps.value, sheetCurrency)} − Ceiling Limit ${fmtCurrency(ceilLimit.value, sheetCurrency)}) ties to Ceiling Impairment (${fmtCurrency(actImp, sheetCurrency)}).`
            : `Expected SEC Rule 4-10 Ceiling Impairment ${fmtCurrency(expImp, sheetCurrency)}, but schedule reports ${fmtCurrency(actImp, sheetCurrency)}.`,
          refs: [ceilLimit.ref, netCapProps.ref, ceilImpairment.ref],
        });
      }

      // ── CHECK 5: Chronological Opening Carryforwards (Proved Reserves & SMOG) ──
      const prevProved = prevProvedByPeriod.get(period);
      if (prevProved && begProved && !hasErr("BEG_PROVED")) {
        hasReserveRollforward = true;
        const ok = Math.abs(begProved.value - prevProved.val) <= tolVol(prevProved.val, begProved.value);
        pushCheck({
          kind: "EXT_RESERVE_ROLLFORWARD_PROOF",
          accountKey: "EXT_PROVED_CARRYFORWARD",
          sheet: sheet.name,
          period,
          priorPeriod: prevProved.period,
          title: ok ? `Proved Reserves Carryforward Proof (${prevProved.period} -> ${period})` : `Proved Reserves Carryforward Break (${prevProved.period} -> ${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevProved.val,
          actualValue: begProved.value,
          formattedExpected: fmtVol(prevProved.val, sheetVolUnit),
          formattedActual: fmtVol(begProved.value, sheetVolUnit),
          detail: ok
            ? `Beginning Proved Reserves (${fmtVol(begProved.value, sheetVolUnit)}) ties to prior Ending Reserves (${prevProved.period}).`
            : `Beginning Proved Reserves (${fmtVol(begProved.value, sheetVolUnit)}) does not match prior Ending Reserves (${fmtVol(prevProved.val, sheetVolUnit)}).`,
          refs: [prevProved.ref, begProved.ref],
        });
      }
      const prevSmog = prevSmogByPeriod.get(period);
      if (prevSmog && begSmog && !hasErr("BEG_SMOG")) {
        hasSmogPv10 = true;
        const ok = Math.abs(begSmog.value - prevSmog.val) <= tolMoney(prevSmog.val, begSmog.value);
        pushCheck({
          kind: "EXT_SMOG_PV10_PROOF",
          accountKey: "EXT_SMOG_CARRYFORWARD",
          sheet: sheet.name,
          period,
          priorPeriod: prevSmog.period,
          title: ok ? `Standardized Measure (SMOG) Carryforward Proof (${prevSmog.period} -> ${period})` : `Standardized Measure (SMOG) Carryforward Break (${prevSmog.period} -> ${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevSmog.val,
          actualValue: begSmog.value,
          formattedExpected: fmtCurrency(prevSmog.val, sheetCurrency),
          formattedActual: fmtCurrency(begSmog.value, sheetCurrency),
          detail: ok
            ? `Beginning SMOG (${fmtCurrency(begSmog.value, sheetCurrency)}) ties to prior Ending SMOG (${prevSmog.period}).`
            : `Beginning SMOG (${fmtCurrency(begSmog.value, sheetCurrency)}) does not match prior Ending SMOG (${fmtCurrency(prevSmog.val, sheetCurrency)}).`,
          refs: [prevSmog.ref, begSmog.ref],
        });
      }

      // ── CHECK 6: Institutional Energy & Reserve Risk Watches (AMBER — all independent!) ──
      // 6A. Reserve Replacement Ratio Watch (RRR < 100%)
      if (
        !hasErr("PRODUCTION", "REVISIONS", "EXTENSIONS", "IMPROVED_REC", "PURCHASES") &&
        prodMag !== undefined &&
        prodMag > 1e-6 &&
        (revisions || extensions || improvedRec || purchases)
      ) {
        const netAdditions = (revisions?.value ?? 0) + (extensions?.value ?? 0) + (improvedRec?.value ?? 0) + (purchases?.value ?? 0);
        const rrr = netAdditions / prodMag;
        if (rrr < 1.0 - 1e-6) {
          hasReserveRollforward = true;
          pushCheck({
            kind: "EXT_RESERVE_RISK_WATCH",
            accountKey: "EXT_LOW_RRR_WATCH",
            sheet: sheet.name,
            period,
            title: `Low Reserve Replacement Ratio Watch (${fmtPct(rrr)} < 100%) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 1.0,
            actualValue: rrr,
            formattedExpected: ">= 100.00% RRR",
            formattedActual: fmtPct(rrr),
            detail: `Organic + acquired reserve additions (${fmtVol(netAdditions, sheetVolUnit)}) replaced only ${fmtPct(rrr)} of ${periodsPerYear > 1 ? "period" : "annual"} production (${fmtVol(prodMag, sheetVolUnit)}).`,
            refs: [production!.ref, extensions?.ref, revisions?.ref].filter((x): x is ExtractiveCellRef => Boolean(x)),
          });
        }
      }

      // 6B. High PUD Concentration Watch (PUD / Total Proved > 45%)
      if (!hasErr("PROVED_UNDEV", "END_PROVED") && provedUndev && endProved && endProved.value > 1e-6) {
        const pudShare = provedUndev.value / endProved.value;
        if (pudShare > 0.45 + 1e-6) {
          hasReserveRollforward = true;
          pushCheck({
            kind: "EXT_RESERVE_RISK_WATCH",
            accountKey: "EXT_HIGH_PUD_WATCH",
            sheet: sheet.name,
            period,
            title: `High PUD Concentration Watch (${fmtPct(pudShare)} > 45%) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.45,
            actualValue: pudShare,
            formattedExpected: "<= 45.00% PUD Share",
            formattedActual: fmtPct(pudShare),
            detail: `Proved Undeveloped Reserves (${fmtVol(provedUndev.value, sheetVolUnit)}) represent ${fmtPct(pudShare)} of Total Proved — review SEC 5-year development rule compliance and future CapEx funding.`,
            refs: [provedUndev.ref, endProved.ref],
          });
        }
      }

      // 6C. Short Reserve Life Index Watch (R/P Ratio < 7.0 years — RT52-06: annualize sub-annual production!)
      if (!hasErr("END_PROVED", "PRODUCTION") && endProved && endProved.value >= 0 && prodMag !== undefined && prodMag > 1e-6) {
        const annualizedProd = prodMag * periodsPerYear;
        const rpYears = endProved.value / annualizedProd;
        if (rpYears < 7.0 - 1e-6) {
          hasReserveRollforward = true;
          pushCheck({
            kind: "EXT_RESERVE_RISK_WATCH",
            accountKey: "EXT_SHORT_RESERVE_LIFE_WATCH",
            sheet: sheet.name,
            period,
            title: `Short Reserve Life Watch (R/P ${rpYears.toFixed(1)} yrs < 7.0 yrs) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 7.0,
            actualValue: rpYears,
            formattedExpected: ">= 7.0 years",
            formattedActual: `${rpYears.toFixed(1)} years`,
            detail: `Implied Reserve Life Index (End Proved / ${periodsPerYear > 1 ? "Annualized" : "Annual"} Production) is ${rpYears.toFixed(1)} years — below 7-year institutional E&P benchmark.`,
            refs: [endProved.ref, production!.ref],
          });
        }
      }

      // 6D. Full-Cost Ceiling Cushion Compression / Write-Down Watch (RT52-03 & RT52-15: compute from Ceiling Limit - Net Cap Props first, then Cushion, then -|Impairment|!)
      const hasLimitNetPair = !hasErr("CEILING_LIMIT", "NET_CAP_PROPS") && ceilLimit !== undefined && netCapProps !== undefined;
      const effCushion = hasLimitNetPair
        ? ceilLimit!.value - netCapProps!.value
        : !hasErr("CEILING_CUSHION") && ceilCushion
          ? ceilCushion.value
          : !hasErr("CEILING_IMPAIRMENT") && ceilImpairment && Math.abs(ceilImpairment.value) > 1e-6
            ? -Math.abs(ceilImpairment.value)
            : undefined;
      if (!hasErr("NET_CAP_PROPS") && effCushion !== undefined && netCapProps && netCapProps.value > moneyTol) {
        const cushionPct = effCushion / netCapProps.value;
        if (cushionPct < 0.1 - 1e-6) {
          hasCeilingTest = true;
          pushCheck({
            kind: "EXT_RESERVE_RISK_WATCH",
            accountKey: "EXT_CEILING_COMPRESSION_WATCH",
            sheet: sheet.name,
            period,
            title:
              effCushion < 0
                ? `SEC Rule 4-10 Full-Cost Ceiling Impairment Triggered (${fmtCurrency(effCushion, sheetCurrency)}) (${period})`
                : `Full-Cost Ceiling Cushion Compression Watch (${fmtPct(cushionPct)} < 10%) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.1,
            actualValue: cushionPct,
            formattedExpected: ">= 10.00% Cushion",
            formattedActual: fmtPct(cushionPct),
            detail:
              effCushion < 0
                ? `Net Capitalized Properties exceed Full-Cost Ceiling by ${fmtCurrency(Math.abs(effCushion), sheetCurrency)} — mandatory SEC Reg S-X 4-10 ceiling write-down required.`
                : `Ceiling Cushion (${fmtCurrency(effCushion, sheetCurrency)}) is only ${fmtPct(cushionPct)} of Net Capitalized Properties — vulnerable to 12-month trailing commodity price declines.`,
            refs: [ceilCushion?.ref, ceilImpairment?.ref, ceilLimit?.ref, netCapProps.ref].filter((x): x is ExtractiveCellRef => Boolean(x)),
          });
        }
      }
    }
  }

  if (!anySheetMatched || checks.length === 0) {
    return emptyReport(sourceName, primaryCurrency ?? wbCurrency, warnings);
  }

  if (seenCurrencies.size > 1) {
    warnings.push(
      `Multiple currencies detected across extractive sheets (${Array.from(seenCurrencies).join(", ")}) — each sheet is audited in its native currency.`,
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: ExtractiveAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const standardLabel =
    hasAnyIfrs && !hasAnyGaap
      ? "IFRS 6 / JORC"
      : hasAnyIfrs && hasAnyGaap
        ? "ASC 932 / IFRS 6"
        : "ASC 932 / SEC 4-10";

  // Infer per-sheet date cadence for latestReserveLifeYears annualization (RT52-06)
  const sheetPpyBySheet = new Map<string, number>();
  for (const s of schedule) {
    if (sheetPpyBySheet.has(s.sheet)) continue;
    const sheetDates = schedule
      .filter((x) => x.sheet === s.sheet)
      .map((x) => parseExtPeriodOrder(x.period)?.dateMonthIndex)
      .filter((v): v is number => v !== undefined)
      .sort((a, b) => a - b);
    let step = 12;
    if (sheetDates.length >= 2) {
      let minD = Infinity;
      for (let i = 1; i < sheetDates.length; i++) {
        const d = sheetDates[i]! - sheetDates[i - 1]!;
        if (d > 0 && d < minD) minD = d;
      }
      if (minD === 1 || minD === 3 || minD === 6 || minD === 12) step = minD;
    }
    sheetPpyBySheet.set(s.sheet, step === 3 ? 4 : step === 6 ? 2 : step === 1 ? 12 : 1);
  }

  const primarySched = primarySheetName ? schedule.filter((s) => s.sheet === primarySheetName) : schedule;
  const pickLatest = <T,>(getter: (s: ExtractivePeriodSchedule) => T | undefined): { item: ExtractivePeriodSchedule; val: T } | undefined => {
    const scan = (rows: ExtractivePeriodSchedule[]) => {
      const candidates = rows
        .map((s, idx) => ({ s, idx, val: getter(s), parsed: parseExtPeriodOrder(s.period) }))
        .filter((x): x is { s: ExtractivePeriodSchedule; idx: number; val: T; parsed: ReturnType<typeof parseExtPeriodOrder> } => x.val !== undefined);
      if (candidates.length === 0) return undefined;
      candidates.sort((a, b) => {
        const ka = a.parsed?.endSortKey ?? -1;
        const kb = b.parsed?.endSortKey ?? -1;
        if (ka !== kb) return kb - ka;
        return b.idx - a.idx;
      });
      return { item: candidates[0]!.s, val: candidates[0]!.val };
    };
    return scan(primarySched) ?? scan(schedule);
  };

  const latestProved = pickLatest((s) => s.endProvedReserves);
  const latestRp = pickLatest((s) => {
    if (s.endProvedReserves === undefined || s.production === undefined || Math.abs(s.production) <= 1e-6) return undefined;
    const p = parseExtPeriodOrder(s.period);
    const ppy = p?.granularity === "DATE_AUTO" ? (sheetPpyBySheet.get(s.sheet) ?? 1) : (p?.periodsPerYear ?? 1);
    return s.endProvedReserves / (Math.abs(s.production) * ppy);
  });
  const latestRrr = pickLatest((s) => {
    if (s.production === undefined || Math.abs(s.production) <= 1e-6) return undefined;
    if (s.revisions === undefined && s.extensionsDiscoveries === undefined && s.improvedRecovery === undefined && s.purchasesInPlace === undefined) return undefined;
    return ((s.revisions ?? 0) + (s.extensionsDiscoveries ?? 0) + (s.improvedRecovery ?? 0) + (s.purchasesInPlace ?? 0)) / Math.abs(s.production);
  });
  const latestSmog = pickLatest((s) => s.smogAfterTax);
  const latestCushion = pickLatest((s) =>
    s.ceilingLimit !== undefined && s.netCapitalizedProperties !== undefined
      ? s.ceilingLimit - s.netCapitalizedProperties
      : s.ceilingCushion !== undefined
        ? s.ceilingCushion
        : s.ceilingImpairment !== undefined && Math.abs(s.ceilingImpairment) > 1e-6
          ? -Math.abs(s.ceilingImpairment)
          : undefined,
  );

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: primaryCurrency ?? wbCurrency,
    volumeUnit: primaryVolumeUnit,
    overallStatus,
    metrics: {
      standardLabel,
      periodCount: schedule.length,
      volumeUnit: primaryVolumeUnit,
      hasReserveRollforward,
      hasDdaUop,
      hasSmogPv10,
      hasCeilingTest,
      latestEndProvedReserves: latestProved?.val,
      latestReserveLifeYears: latestRp?.val,
      latestRrrPct: latestRrr?.val,
      latestSmogAfterTax: latestSmog?.val,
      latestSmogCurrency: latestSmog?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestCeilingCushion: latestCushion?.val,
      latestCeilingCurrency: latestCushion?.item.currency ?? primaryCurrency ?? wbCurrency,
    },
    schedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

function mdCell(s: string): string {
  return s
    .replace(/[\r\n]+/g, " ")
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ")
    .replace(/\|/g, "\\|");
}

export function buildExtractiveAuditMemoMarkdown(
  report: ExtractiveAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot ASC 932 / SEC Reg S-X 4-10 Oil, Gas & Mining Reserves, DD&A & SMOG Audit Memo");
  lines.push("");
  lines.push(`- **Client / Issuer:** ${mdCell(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Preparer:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push(`- **Standard:** ${report.metrics.standardLabel}`);
  lines.push(`- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`);
  lines.push(`- **Currency:** ${report.currency} · **Volume Unit:** ${report.volumeUnit} · **Periods Audited:** ${report.metrics.periodCount}`);
  if (report.metrics.latestEndProvedReserves !== undefined) {
    lines.push(
      `- **Ending Proved Reserves:** ${fmtVol(report.metrics.latestEndProvedReserves, report.volumeUnit)}${report.metrics.latestReserveLifeYears !== undefined ? ` (R/P ${report.metrics.latestReserveLifeYears.toFixed(1)} yrs)` : ""}`,
    );
  }
  if (report.metrics.latestRrrPct !== undefined) {
    lines.push(`- **Reserve Replacement Ratio (RRR):** ${fmtPct(report.metrics.latestRrrPct)}`);
  }
  if (report.metrics.latestSmogAfterTax !== undefined) {
    lines.push(
      `- **Standardized Measure (SMOG After-Tax PV-10):** ${fmtCurrency(report.metrics.latestSmogAfterTax, report.metrics.latestSmogCurrency ?? report.currency)}`,
    );
  }
  if (report.metrics.latestCeilingCushion !== undefined) {
    lines.push(
      `- **Full-Cost Ceiling Cushion/(Impairment):** ${fmtCurrency(report.metrics.latestCeilingCushion, report.metrics.latestCeilingCurrency ?? report.currency)}`,
    );
  }
  lines.push("");
  lines.push("## Audit Checks");
  lines.push("| ID | Period | Check | Expected | Actual | Cells | Status | Detail |");
  lines.push("| --- | --- | --- | --- | --- | --- | --- | --- |");
  for (const c of report.checks) {
    const cellsStr = c.refs.length > 0 ? c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") : "—";
    lines.push(
      `| ${mdCell(c.id)} | ${mdCell(c.period ?? "—")} | ${mdCell(c.title)} | ${mdCell(c.formattedExpected ?? "—")} | ${mdCell(c.formattedActual ?? "—")} | ${mdCell(cellsStr)} | **${c.status}** | ${mdCell(c.detail)} |`,
    );
  }
  if (report.warnings.length > 0) {
    lines.push("");
    lines.push("## Warnings");
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
  }
  lines.push("");
  lines.push(
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 932 / SEC 4-10 / IFRS 6 extractive reserves, DD&A & SMOG verifier)._`,
  );
  return lines.join("\n");
}
