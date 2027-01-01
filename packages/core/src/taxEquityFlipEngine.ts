/**
 * Crossfoot Institutional Renewable Energy & Tax-Equity Partnership Flip (IRS Rev. Proc. 2007-65),
 * IRA ITC/PTC Tax Credit, HLBV Capital Account, DRO & Back-Leverage DSCR Engine
 * (v16.6.0 — Enterprise Super-Engine #44 · 1,790 Canonical Functions!)
 *
 * Deterministic, zero-LLM audit of Renewable Energy Tax-Equity Partnership Flip Models:
 *   1. IRS Rev. Proc. 2007-65 Safe Harbor & Partnership Flip Allocations (`TAXEQ_REVPROC_FLIP`):
 *      - Pre-Flip Tax Allocation Sum Proof (TE Pre-Flip % + Sponsor Pre-Flip % == 100.0%)
 *      - Pre-Flip Safe Harbor Cap Gate (TE <= 99.0%, Sponsor >= 1.0% — non-overridable FAIL)
 *      - Post-Flip Tax Allocation Sum Proof (TE Post-Flip % + Sponsor Post-Flip % == 100.0%)
 *      - Post-Flip Safe Harbor Floor Gate (TE >= 5.0% — non-overridable FAIL)
 *      - Sponsor Unconditional Equity Share Gate (Sponsor Equity / Total CapEx >= 20.0% PASS, WATCH 10..20%, FAIL < 10.0%)
 *      - Tax-Equity Target Flip IRR Gate (>= 7.5% PASS, WATCH 5.0..7.5%, non-overridable FAIL < 5.0%)
 *      - Expected Flip Year Horizon Gate (<= 8.0 yrs PASS, WATCH 8.0..12.0 yrs, non-overridable FAIL > 12.0 yrs)
 *   2. IRA / IRC §48 ITC & §45 PTC Tax Credits, §50(c) Basis Reduction & Capital Stack (`TAXEQ_CREDITS_BASIS`):
 *      - Total ITC Credit Proof (Eligible ITC Basis × ITC Rate % == Total ITC)
 *      - IRC §50(c) MACRS Depreciable Basis Proof (Eligible ITC Basis − 0.50 × Total ITC == Depreciable MACRS Basis)
 *      - Annual PTC Production Credit Proof (Annual Generation MWh × PTC Rate $/MWh == Annual PTC)
 *      - Tax-Equity Contribution-to-Credit Multiple Proof & Institutional Pricing Gate (TE Contribution / Total ITC)
 *      - Capital Stack Sources-Equals-Uses Proof (TE Contribution + Sponsor Equity + Back-Leverage Debt == Total Project CapEx)
 *   3. HLBV Capital Account Roll-Forward, DRO Cap & Back-Leverage DSCR (`TAXEQ_HLBV_DSCR`):
 *      - HLBV Ending Capital Account Bridge (Beg Capital + Contribution + Tax Income/Loss − Cash Distributions == End Capital)
 *      - Deficit Restoration Obligation (DRO) Cap Gate (DRO Cap / TE Contribution <= 25.0% PASS, WATCH 25..40%, non-overridable FAIL > 40.0%)
 *      - Back-Leverage DSCR Proof & Gate (Sponsor Distributable CF / Back-Leverage Debt Service >= 1.30x PASS, WATCH 1.10..1.30x, non-overridable FAIL < 1.10x)
 *      - P99 Downside Generation DSCR Gate (>= 1.00x PASS, non-overridable FAIL < 1.00x)
 *   4. Multi-Project Tax-Equity Portfolio Schedule (`TAXEQ_PROJECT_SCHEDULE`):
 *      - Per-project negative/range guards, duplicate project guard, capital stack check (TE + Sponsor <= CapEx), footings & headline reconciliations
 *   5. Fail-Closed Formula Integrity Gate (`TAXEQ_EVAL_ERROR`) on active contributing sheets.
 */

import { CROSSFOOT_VERSION, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export type TaxEquityCheckKind =
  | "TAXEQ_REVPROC_FLIP"
  | "TAXEQ_CREDITS_BASIS"
  | "TAXEQ_HLBV_DSCR"
  | "TAXEQ_PROJECT_SCHEDULE"
  | "TAXEQ_EVAL_ERROR";

export type TaxEquityCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface TaxEquityCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind: "xlsx" | "pdf";
}

export interface TaxEquityAuditCheck {
  id: string;
  kind: TaxEquityCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "X" | "YRS" | "MWH" | "RATE_MWH";
  currency: string;
  status: TaxEquityCheckStatus;
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: TaxEquityCellRef[];
}

export interface TaxEquityProjectRow {
  projectName: string;
  row: number;
  tableIdx: number;
  technology?: string;
  capacityMw?: number;
  projectCapex?: number;
  itcAmount?: number;
  teContribution?: number;
  sponsorEquity?: number;
  flipIrrPct?: number;
  flipYears?: number;
  refs: {
    projectCapex?: TaxEquityCellRef;
    itcAmount?: TaxEquityCellRef;
    teContribution?: TaxEquityCellRef;
    sponsorEquity?: TaxEquityCellRef;
  };
}

export interface TaxEquityFlipMetrics {
  currency: string;
  tePreFlipTaxPct?: number;
  sponsorPreFlipTaxPct?: number;
  tePostFlipTaxPct?: number;
  sponsorPostFlipTaxPct?: number;
  tePreFlipCashPct?: number;
  tePostFlipCashPct?: number;
  targetFlipIrrPct?: number;
  expectedFlipYears?: number;
  totalProjectCapex?: number;
  eligibleItcBasis?: number;
  itcRatePct?: number;
  totalItcAmount?: number;
  macrsDepreciableBasis?: number;
  annualGenerationMwh?: number;
  ptcRatePerMwh?: number;
  annualPtcAmount?: number;
  teContribution?: number;
  teContributionPerCreditX?: number;
  sponsorEquity?: number;
  sponsorEquitySharePct?: number;
  backLeverageDebt?: number;
  hlbvBegCapital?: number;
  hlbvTaxAlloc?: number;
  hlbvCashDist?: number;
  hlbvEndCapital?: number;
  droCapAmount?: number;
  droCapPct?: number;
  sponsorDistributableCf?: number;
  backLeverageDebtService?: number;
  backLeverageDscrX?: number;
  p99DscrX?: number;
  projectCount: number;
  scheduleTotalCapex?: number;
  scheduleTotalItc?: number;
  scheduleTotalTeContribution?: number;
  scheduleTotalSponsorEquity?: number;
  taxEqScore: number;
  taxEqGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface TaxEquityFlipAuditOptions {
  currency?: string;
  materiality?: number;
  minFlipIrrPct?: number; // default 7.5% (non-overridable FAIL < 5.0%)
  maxFlipYears?: number; // default 8.0 yrs (non-overridable FAIL > 12.0 yrs)
  maxDroPct?: number; // default 25.0% (non-overridable FAIL > 40.0%)
  minBackLevDscrX?: number; // default 1.30x (non-overridable FAIL < 1.10x)
  minP99DscrX?: number; // default 1.00x (non-overridable FAIL < 1.00x)
}

export interface TaxEquityFlipAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "combined";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: TaxEquityFlipMetrics;
  checks: TaxEquityAuditCheck[];
  projects: TaxEquityProjectRow[];
  warnings: string[];
}

export interface TaxEquityFlipAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  sourceName?: string;
  options?: TaxEquityFlipAuditOptions;
}

type FieldKey =
  | "tePreFlipTaxPct"
  | "sponsorPreFlipTaxPct"
  | "tePostFlipTaxPct"
  | "sponsorPostFlipTaxPct"
  | "tePreFlipCashPct"
  | "tePostFlipCashPct"
  | "targetFlipIrrPct"
  | "expectedFlipYears"
  | "totalProjectCapex"
  | "eligibleItcBasis"
  | "itcRatePct"
  | "totalItcAmount"
  | "macrsDepreciableBasis"
  | "annualGenerationMwh"
  | "ptcRatePerMwh"
  | "annualPtcAmount"
  | "teContribution"
  | "teContributionPerCreditX"
  | "sponsorEquity"
  | "sponsorEquitySharePct"
  | "backLeverageDebt"
  | "hlbvBegCapital"
  | "hlbvTaxAlloc"
  | "hlbvCashDist"
  | "hlbvEndCapital"
  | "droCapAmount"
  | "droCapPct"
  | "sponsorDistributableCf"
  | "backLeverageDebtService"
  | "backLeverageDscrX"
  | "p99DscrX";

interface ExtractedField {
  value: number;
  ref: TaxEquityCellRef;
  score: number;
}

const PCT_FIELDS = new Set<FieldKey>([
  "tePreFlipTaxPct",
  "sponsorPreFlipTaxPct",
  "tePostFlipTaxPct",
  "sponsorPostFlipTaxPct",
  "tePreFlipCashPct",
  "tePostFlipCashPct",
  "targetFlipIrrPct",
  "itcRatePct",
  "sponsorEquitySharePct",
  "droCapPct",
]);

const MULT_FIELDS = new Set<FieldKey>(["teContributionPerCreditX", "backLeverageDscrX", "p99DscrX"]);
const DURATION_FIELDS = new Set<FieldKey>(["expectedFlipYears"]);
const QTY_FIELDS = new Set<FieldKey>(["annualGenerationMwh", "ptcRatePerMwh"]);

const DISTINCTIVE_TAXEQ_ANCHORS = new Set<FieldKey>([
  "tePreFlipTaxPct",
  "tePostFlipTaxPct",
  "targetFlipIrrPct",
  "expectedFlipYears",
  "eligibleItcBasis",
  "itcRatePct",
  "totalItcAmount",
  "macrsDepreciableBasis",
  "ptcRatePerMwh",
  "annualPtcAmount",
  "teContribution",
  "teContributionPerCreditX",
  "backLeverageDebt",
  "hlbvBegCapital",
  "hlbvEndCapital",
  "droCapAmount",
  "droCapPct",
  "backLeverageDscrX",
  "p99DscrX",
]);

const CORE_TAXEQ_ANCHORS = new Set<FieldKey>([
  ...DISTINCTIVE_TAXEQ_ANCHORS,
  "sponsorPreFlipTaxPct",
  "sponsorPostFlipTaxPct",
  "totalProjectCapex",
  "sponsorEquity",
  "sponsorDistributableCf",
  "backLeverageDebtService",
]);

const PARTNERSHIP_FLIP_SPECIFIC_ANCHORS = new Set<FieldKey>([
  "tePreFlipTaxPct",
  "sponsorPreFlipTaxPct",
  "tePostFlipTaxPct",
  "sponsorPostFlipTaxPct",
  "tePreFlipCashPct",
  "tePostFlipCashPct",
  "targetFlipIrrPct",
  "expectedFlipYears",
  "teContribution",
  "teContributionPerCreditX",
  "hlbvBegCapital",
  "hlbvTaxAlloc",
  "hlbvCashDist",
  "hlbvEndCapital",
  "droCapAmount",
  "droCapPct",
  "backLeverageDebt",
  "backLeverageDebtService",
  "backLeverageDscrX",
  "p99DscrX",
  "eligibleItcBasis",
  "macrsDepreciableBasis",
]);

const EXPLICIT_TAXEQ_SHEET_RE =
  /(?:^|[_\s\-/])(?:tax[\s_-]*eq(?:uity)?|partnership[\s_-]*flip|flip[\s_-]*model|hlbv|itc[\s_-]*ptc|rev[\s_-]*proc[\s_-]*2007|back[\s_-]*lev(?:erage)?|ira[\s_-]*tax[\s_-]*credit)(?:$|[_\s\-/])/i;

const NON_TAXEQ_EXCLUSION_RE =
  /(?:^|[\s_\-/(\[])(?:saas|arr|pharma|biotech|clinical[\s_-]*pos|rnpv|patent[\s_-]*cliff|shipping|maritime|vessel|fleet|cre[\s_-]*debt|construction[\s_-]*loan|eu[\s_-]*ets|cbam|sbti|eetc|aircraft[\s_-]*abs|railcar|ppp[\s_-]*concession|sub[\s_-]*line|trade[\s_-]*finance|factoring|basel|cet1|solvency|asc[\s_-]*715|clo[\s_-]*waterfall|income[\s_-]*statement|p&l|lbo)(?:$|[\s_\-/)\]])/i;

const CURRENCY_SYM_MAP: Record<string, string> = {
  $: "USD", "US$": "USD", USD: "USD", "€": "EUR", EUR: "EUR", "£": "GBP", GBP: "GBP", "¥": "JPY", JPY: "JPY",
  CHF: "CHF", "C$": "CAD", CAD: "CAD", "A$": "AUD", AUD: "AUD", "NZ$": "NZD", NZD: "NZD", "S$": "SGD", SGD: "SGD",
  "HK$": "HKD", HKD: "HKD", "₹": "INR", INR: "INR", "₩": "KRW", KRW: "KRW", CNY: "CNY", SEK: "SEK", NOK: "NOK",
  DKK: "DKK", ZAR: "ZAR", "R$": "BRL", BRL: "BRL", "MX$": "MXN", MXN: "MXN", "NT$": "TWD", TWD: "TWD", PLN: "PLN",
  AED: "AED", SAR: "SAR",
};

const FORMAT_CCY_PREFIX: Record<string, string> = {
  USD: "$", EUR: "€", GBP: "£", JPY: "¥", CAD: "C$", AUD: "A$", NZD: "NZ$", SGD: "S$", HKD: "HK$",
  INR: "₹", KRW: "₩", BRL: "R$", MXN: "MX$", TWD: "NT$",
};

const PER_UNIT_MONEY_RE = /\/\s*(?:kw|mw|panel|module|turbine|acre|share|unit)\b|\bper\s+(?:kw|mw|watt|share|unit)\b/i;
const NON_MONEY_QUANTITY_RE = /\b(?:mwh|gwh|kwh|mw|gw|kw|acres?|turbines?|panels?|years?|yrs?|months?|mos?)\b/i;

function colIndexToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const rem = (c - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out || "A";
}

function normalizeLabel(raw: string): string {
  return raw
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function getCellText(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "string") return v.trim();
  if (typeof v === "number" && Number.isFinite(v)) return String(v);
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  return "";
}

function cellHasError(cell: XlsxCellModel): string | null {
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|GETTING_DATA)$/i.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#EVAL_ERROR!";
  return null;
}

function isPercentFormat(numFmt?: string): boolean {
  if (!numFmt) return false;
  const cleaned = numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return cleaned.includes("%");
}

function detectCurrencyFromNumFmt(numFmt?: string): string | undefined {
  if (!numFmt) return undefined;
  const bracket = numFmt.match(/\[\$([^\-\]]+)/);
  if (bracket && bracket[1]) {
    const sym = bracket[1].trim();
    if (CURRENCY_SYM_MAP[sym]) return CURRENCY_SYM_MAP[sym];
    const up = sym.toUpperCase();
    if (CURRENCY_SYM_MAP[up]) return CURRENCY_SYM_MAP[up];
  }
  if (/£/.test(numFmt)) return "GBP";
  if (/€/.test(numFmt)) return "EUR";
  if (/¥/.test(numFmt)) return "JPY";
  if (/₹/.test(numFmt)) return "INR";
  if (/₩/.test(numFmt)) return "KRW";
  if (/(?:^|[^A-Za-z])\$(?:[^A-Za-z]|$)/.test(numFmt)) return "USD";
  return undefined;
}

function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  const iso = text.match(/\b(USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|SGD|HKD|INR|KRW|CNY|SEK|NOK|DKK|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\b/);
  if (iso && iso[1]) return iso[1];
  if (/\bUS\$/.test(text)) return "USD";
  if (/\bC\$/.test(text)) return "CAD";
  if (/\bA\$/.test(text)) return "AUD";
  if (/\bNZ\$/.test(text)) return "NZD";
  if (/\bS\$/.test(text)) return "SGD";
  if (/\bHK\$/.test(text)) return "HKD";
  if (/\bR\$/.test(text)) return "BRL";
  if (/\bMX\$/.test(text)) return "MXN";
  if (/\bNT\$/.test(text)) return "TWD";
  if (/€/.test(text)) return "EUR";
  if (/£/.test(text)) return "GBP";
  if (/¥/.test(text)) return "JPY";
  if (/₹/.test(text)) return "INR";
  if (/₩/.test(text)) return "KRW";
  if (/\$/.test(text)) return "USD";
  return undefined;
}

function detectMoneyScaleMultiplier(text: string, fallback = 1): number {
  if (!text) return fallback;
  if (PER_UNIT_MONEY_RE.test(text)) return 1;
  if (/\(\s*(?:(?:US\$|C\$|A\$|NZ\$|S\$|HK\$|R\$|MX\$|NT\$|[$€£¥₹₩]|USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|SGD|HKD|INR|KRW|CNY|SEK|NOK|DKK|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\s*)?(?:in\s+)?(?:billions?|bn|b)\s*\)/i.test(text)) return 1_000_000_000;
  if (/\b(?:in\s+)?billions?\b/i.test(text) || /[$€£¥₹₩]\s*bn?\b/i.test(text)) return 1_000_000_000;
  if (/\(\s*(?:(?:US\$|C\$|A\$|NZ\$|S\$|HK\$|R\$|MX\$|NT\$|[$€£¥₹₩]|USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|SGD|HKD|INR|KRW|CNY|SEK|NOK|DKK|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\s*)?(?:in\s+)?(?:millions?|mm|mn|m)\s*\)/i.test(text)) return 1_000_000;
  if (/\b(?:in\s+)?millions?\b/i.test(text) || /[$€£¥₹₩]\s*(?:mm|mn|m)\b/i.test(text)) return 1_000_000;
  if (/\(\s*(?:(?:US\$|C\$|A\$|NZ\$|S\$|HK\$|R\$|MX\$|NT\$|[$€£¥₹₩]|USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|SGD|HKD|INR|KRW|CNY|SEK|NOK|DKK|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\s*)?(?:in\s+)?(?:thousands?|000s|k)\s*\)/i.test(text)) return 1_000;
  if (/\b(?:in\s+)?thousands?\b/i.test(text) || /[$€£¥₹₩]\s*(?:000s|k)\b/i.test(text)) return 1_000;
  return fallback;
}

interface ParsedCellVal {
  value: number;
  isPercent: boolean;
  isBps: boolean;
  isMultiple: boolean;
  isYears: boolean;
  isMonths: boolean;
  hasExplicitScale: boolean;
  hasCurrencySymbol: boolean;
  isZeroDash: boolean;
}

function getParsedCellVal(cell: XlsxCellModel | undefined): ParsedCellVal | null {
  if (!cell) return null;
  if (cellHasError(cell)) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number") {
    if (!Number.isFinite(v)) return null;
    return {
      value: v,
      isPercent: Boolean(cell.isPercentFmt),
      isBps: Boolean(cell.isBpsFmt),
      isMultiple: false,
      isYears: false,
      isMonths: false,
      hasExplicitScale: Boolean(cell.inlineSuffixScaled),
      hasCurrencySymbol: false,
      isZeroDash: Boolean(cell.isZeroDash),
    };
  }
  if (typeof v === "string") {
    const t = v.trim();
    if (!t) return null;
    if (/^[-–—]$/.test(t)) {
      return {
        value: 0,
        isPercent: false,
        isBps: false,
        isMultiple: false,
        isYears: false,
        isMonths: false,
        hasExplicitScale: false,
        hasCurrencySymbol: false,
        isZeroDash: true,
      };
    }
    const isBps = /\bbps\s*$/i.test(t);
    const isMultiple = /\d\s*x\s*$/i.test(t);
    const isYears = /\b(?:yrs?|years?)\s*$/i.test(t);
    const isMonths = /\b(?:mos?|months?)\s*$/i.test(t);
    const hasCurrencySymbol = Boolean(detectCurrencyFromText(t));
    const cleaned = t
      .replace(/\s*(?:bps|x|yrs?|years?|mos?|months?|mwh|mw|\/mwh)\s*$/i, "")
      .replace(/^(?:USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|SGD|HKD|INR|KRW|CNY|SEK|NOK|DKK|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\s+/i, "")
      .trim();
    const p = parseFinancialNumber(cleaned);
    if (!p) return null;
    const num = Number(p.valueMicro) / 1_000_000;
    if (!Number.isFinite(num)) return null;
    return {
      value: num,
      isPercent: p.isPercent,
      isBps,
      isMultiple,
      isYears,
      isMonths,
      hasExplicitScale: p.scaleMultiplier > 1n,
      hasCurrencySymbol,
      isZeroDash: p.isZeroDash,
    };
  }
  return null;
}

export function formatTaxEqMoney(val: number | undefined, currency = "USD"): string {
  if (val === undefined || !Number.isFinite(val)) return "—";
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  const pfx = FORMAT_CCY_PREFIX[currency] ?? `${currency} `;
  if (abs >= 1_000_000_000) return `${sign}${pfx}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${pfx}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${pfx}${(abs / 1_000).toFixed(1)}K`;
  return `${sign}${pfx}${abs.toFixed(0)}`;
}

interface FieldRule {
  key: FieldKey;
  score: number;
  re: RegExp;
  anti?: RegExp;
}

const FIELD_RULES: FieldRule[] = [
  // 1. IRS Rev. Proc. 2007-65 Partnership Flip Allocations & Flip Metrics
  {
    key: "tePreFlipTaxPct",
    score: 16,
    re: /\b(?:tax[\s-]*equity|te|investor)\s+pre[\s-]*flip\s+(?:tax|income|loss|credit)?\s*(?:allocation|share|split|pct|%)\b|\bpre[\s-]*flip\s+(?:tax[\s-]*equity|te|investor)\s+(?:tax\s+)?(?:allocation|share)\b/i,
    anti: /\b(?:cash|post[\s-]*flip|sponsor|developer|max|min|cap|floor|limit|safe\s+harbor)\b/i,
  },
  {
    key: "sponsorPreFlipTaxPct",
    score: 16,
    re: /\b(?:sponsor|developer|managing\s+member)\s+pre[\s-]*flip\s+(?:tax|income|loss|credit)?\s*(?:allocation|share|split|pct|%)\b|\bpre[\s-]*flip\s+(?:sponsor|developer)\s+(?:tax\s+)?(?:allocation|share)\b/i,
    anti: /\b(?:cash|post[\s-]*flip|tax[\s-]*equity|min|floor|safe\s+harbor)\b/i,
  },
  {
    key: "tePostFlipTaxPct",
    score: 16,
    re: /\b(?:tax[\s-]*equity|te|investor)\s+post[\s-]*flip\s+(?:tax|income|loss|residual)?\s*(?:allocation|share|split|pct|%)\b|\bpost[\s-]*flip\s+(?:tax[\s-]*equity|te|investor)\s+(?:tax\s+)?(?:allocation|share|residual)\b/i,
    anti: /\b(?:cash|pre[\s-]*flip|sponsor|developer|min|floor|safe\s+harbor)\b/i,
  },
  {
    key: "sponsorPostFlipTaxPct",
    score: 16,
    re: /\b(?:sponsor|developer|managing\s+member)\s+post[\s-]*flip\s+(?:tax|income|loss)?\s*(?:allocation|share|split|pct|%)\b|\bpost[\s-]*flip\s+(?:sponsor|developer)\s+(?:tax\s+)?(?:allocation|share)\b/i,
    anti: /\b(?:cash|pre[\s-]*flip|tax[\s-]*equity|max|cap)\b/i,
  },
  {
    key: "tePreFlipCashPct",
    score: 15,
    re: /\b(?:tax[\s-]*equity|te|investor)\s+pre[\s-]*flip\s+cash\s*(?:distribution|allocation|share|split)\b|\bpre[\s-]*flip\s+(?:tax[\s-]*equity|te)\s+cash\s+(?:share|allocation)\b/i,
    anti: /\b(?:post[\s-]*flip|sponsor|developer)\b/i,
  },
  {
    key: "tePostFlipCashPct",
    score: 15,
    re: /\b(?:tax[\s-]*equity|te|investor)\s+post[\s-]*flip\s+cash\s*(?:distribution|allocation|share|split)\b|\bpost[\s-]*flip\s+(?:tax[\s-]*equity|te)\s+cash\s+(?:share|allocation)\b/i,
    anti: /\b(?:pre[\s-]*flip|sponsor|developer)\b/i,
  },
  {
    key: "targetFlipIrrPct",
    score: 15,
    re: /\b(?:tax[\s-]*equity\s+)?(?:target\s+|after[\s-]*tax\s+)?flip\s+(?:yield|irr)\b|\b(?:tax[\s-]*equity|te)\s+(?:after[\s-]*tax\s+)?irr\b/i,
    anti: /\b(?:sponsor|developer|levered|unlevered|min|minimum|floor|hurdle\s+floor)\b/i,
  },
  {
    key: "expectedFlipYears",
    score: 15,
    re: /\b(?:expected\s+|projected\s+|years\s+to\s+|time\s+to\s+)?flip\s+(?:year|years|horizon|period|term)\b|\byears\s+to\s+(?:tax[\s-]*equity\s+)?flip\b/i,
    anti: /%|\b(?:irr|yield|max|maximum|cap|ceiling|date|pct|percent)\b/i,
  },

  // 2. IRA / IRC §48 ITC & §45 PTC Tax Credits & Capital Stack
  {
    key: "totalProjectCapex",
    score: 14,
    re: /\b(?:total\s+(?:renewable\s+)?project\s+(?:capex|cost|capital\s+cost)|total\s+eligible\s+and\s+ineligible\s+project\s+cost|total\s+installed\s+cost)\b/i,
    anti: /%|\b(?:eligible\s+itc|itc\s+basis|macrs|depreciable|pct|percent)\b/i,
  },
  {
    key: "eligibleItcBasis",
    score: 16,
    re: /\b(?:itc\s+eligible\s+(?:cost\s+)?basis|eligible\s+itc\s+(?:cost\s+)?basis|qualified\s+energy\s+property\s+basis|total\s+eligible\s+project\s+cost)\b/i,
    anti: /%|\b(?:rate|macrs|depreciable|reduction|pct|percent|ineligible)\b/i,
  },
  {
    key: "itcRatePct",
    score: 15,
    re: /\b(?:effective\s+|total\s+)?itc\s+(?:credit\s+)?(?:rate|percentage|%)\b|\binvestment\s+tax\s+credit\s+rate\b/i,
    anti: /\b(?:basis|amount|dollar|min|max|bonus\s+adder\s+only)\b/i,
  },
  {
    key: "totalItcAmount",
    score: 15,
    re: /\b(?:total\s+|gross\s+)?(?:itc|investment\s+tax\s+credit)\s+(?:amount|generated|value|dollars?|credit)\b|\b(?:total|gross)\s+itc\b/i,
    anti: /%|\b(?:rate|basis|per\s+(?:\$?\d*(?:\.\d+)?\s*(?:of\s+)?)?(?:itc|credit)|multiple|pct|percent|macrs|depreciable|reduction|recapture|reserve|fee|insurance|bridge|adder|step[\s-]*down|transfer)\b/i,
  },
  {
    key: "macrsDepreciableBasis",
    score: 16,
    re: /\b(?:macrs\s+)?depreciable\s+(?:tax\s+)?basis\b|\bpost[\s-]*reduction\s+depreciable\s+basis\b/i,
    anti: /%|\b(?:pct|percent|itc\s+eligible|eligible\s+itc)\b/i,
  },
  {
    key: "annualGenerationMwh",
    score: 14,
    re: /\b(?:annual\s+(?:net\s+)?(?:p50\s+)?(?:generation|energy\s+production|output))\b/i,
    anti: /%|\b(?:ptc\s+rate|price|ppa|revenue|pct|percent)\b/i,
  },
  {
    key: "ptcRatePerMwh",
    score: 16,
    re: /\bptc\s+(?:credit\s+)?rate\b|\bproduction\s+tax\s+credit\s+rate\b/i,
    anti: /\b(?:amount|total\s+ptc|annual\s+ptc)\b/i,
  },
  {
    key: "annualPtcAmount",
    score: 15,
    re: /\b(?:annual|year\s*1)\s+ptc\s*(?:amount|credit|generated|value)?\b|\bproduction\s+tax\s+credit\s+amount\b/i,
    anti: /%|\b(?:rate|per\s+mwh|\/mwh|pct|percent)\b/i,
  },
  {
    key: "teContributionPerCreditX",
    score: 17,
    re: /\b(?:tax[\s-]*equity|te)\s+(?:contribution|pricing)\s*(?:per\s+(?:\$?\d*(?:\.\d+)?\s*(?:of\s+)?)?(?:itc|tax\s+credit|credit)|\/itc|\/\$\s*credit|multiple)\b|\bdollars?\s+per\s+itc\s+dollar\b/i,
    anti: /\b(?:min|max|floor|cap)\b/i,
  },
  {
    key: "teContribution",
    score: 15,
    re: /\b(?:tax[\s-]*equity|te|tax\s+investor)\s+(?:capital\s+)?(?:contribution|investment|commitment|funding)\b/i,
    anti: /%|\b(?:per\s+(?:\$?\d*(?:\.\d+)?\s*(?:of\s+)?)?(?:itc|credit)|\/itc|multiple|ratio|dro|pct|percent|share|pre[\s-]*flip|post[\s-]*flip)\b/i,
  },
  {
    key: "sponsorEquitySharePct",
    score: 16,
    re: /\b(?:sponsor|developer)\s+(?:unconditional\s+)?(?:cash\s+)?equity\s+(?:share|percentage|pct|%)\b/i,
    anti: /\b(?:min|minimum|floor|safe\s+harbor)\b/i,
  },
  {
    key: "sponsorEquity",
    score: 15,
    re: /\b(?:sponsor|developer)\s+(?:cash\s+)?equity\s*(?:contribution|investment|funded)?\b/i,
    anti: /%|\b(?:share|pct|percent|pre[\s-]*flip|post[\s-]*flip|distributable|cash\s+flow)\b/i,
  },
  {
    key: "backLeverageDebt",
    score: 15,
    re: /\b(?:back[\s-]*leverage|sponsor[\s-]*level)\s+(?:term\s+)?(?:debt|loan|facility)\b/i,
    anti: /%|\b(?:service|dscr|rate|margin|spread|pct|percent)\b/i,
  },

  // 3. HLBV Capital Account, DRO & Back-Leverage DSCR
  {
    key: "hlbvBegCapital",
    score: 16,
    re: /\b(?:beginning|opening)\s+(?:hlbv\s+)?(?:tax[\s-]*equity|te)\s+capital\s+account\b|\bhlbv\s+(?:(?:tax[\s-]*equity|te)\s+)?(?:beginning|opening)\s+capital(?:\s+account)?\b/i,
    anti: /%|\b(?:ending|closing|pct|percent)\b/i,
  },
  {
    key: "hlbvTaxAlloc",
    score: 16,
    re: /\b(?:hlbv\s+)?(?:tax[\s-]*equity|te)\s+(?:taxable\s+)?(?:income|loss|income\s*\/\s*loss)\s+allocation\b|\bhlbv\s+(?:(?:tax[\s-]*equity|te)\s+)?(?:tax|taxable)\s+(?:income|loss|allocation)\b/i,
    anti: /%|\b(?:pre[\s-]*flip|post[\s-]*flip|pct|percent|share)\b/i,
  },
  {
    key: "hlbvCashDist",
    score: 16,
    re: /\b(?:hlbv\s+)?(?:tax[\s-]*equity|te)\s+cash\s+distributions?\b|\bcash\s+distributed\s+to\s+(?:tax[\s-]*equity|te)\b/i,
    anti: /%|\b(?:pre[\s-]*flip|post[\s-]*flip|pct|percent|share)\b/i,
  },
  {
    key: "hlbvEndCapital",
    score: 16,
    re: /\b(?:ending|closing)\s+(?:hlbv\s+)?(?:tax[\s-]*equity|te)\s+capital\s+account\b|\bhlbv\s+(?:(?:tax[\s-]*equity|te)\s+)?(?:ending|closing)\s+capital(?:\s+account)?\b/i,
    anti: /%|\b(?:beginning|opening|pct|percent)\b/i,
  },
  {
    key: "droCapPct",
    score: 17,
    re: /\b(?:dro|deficit\s+restoration\s+obligation)\s+(?:cap\s+)?(?:%|pct|percentage|ratio|of\s+te)\b/i,
    anti: /\b(?:max|maximum|ceiling|limit|covenant)\b/i,
  },
  {
    key: "droCapAmount",
    score: 16,
    re: /\b(?:dro|deficit\s+restoration\s+obligation)\s+(?:cap|limit|amount)\b/i,
    anti: /%|\b(?:pct|percent|ratio|max\s+dro|ceiling)\b/i,
  },
  {
    key: "sponsorDistributableCf",
    score: 15,
    re: /\b(?:sponsor\s+(?:distributable\s+)?cash\s+flow|cfads\s+available\s+for\s+back[\s-]*leverage|sponsor\s+cash\s+available\s+for\s+debt\s+service)\b/i,
    anti: /%|\b(?:dscr|ratio|pct|percent)\b/i,
  },
  {
    key: "backLeverageDebtService",
    score: 16,
    re: /\b(?:back[\s-]*leverage|sponsor)\s+(?:annual\s+)?debt\s+service\b/i,
    anti: /%|\b(?:dscr|coverage|ratio|pct|percent)\b/i,
  },
  {
    key: "backLeverageDscrX",
    score: 16,
    re: /\b(?:back[\s-]*leverage|p50\s+back[\s-]*leverage|sponsor\s+debt)\s+dscr(?:\s*\(x\)|\s*x)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:p99|p90|min|minimum|covenant|floor|lock[\s-]*up|default)\b/i,
  },
  {
    key: "p99DscrX",
    score: 16,
    re: /\b(?:1[\s-]*year\s+|downside\s+)?p99\s+(?:downside\s+|back[\s-]*leverage\s+|generation\s+)*dscr(?:\s*\(x\)|\s*x)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant|floor)\b/i,
  },
];

function matchFieldKey(rawLabel: string): { key: FieldKey; score: number } | null {
  const lbl = normalizeLabel(rawLabel);
  if (!lbl) return null;
  const isPerUnit = PER_UNIT_MONEY_RE.test(lbl);
  let best: { key: FieldKey; score: number } | null = null;
  for (const r of FIELD_RULES) {
    if (isPerUnit && !PCT_FIELDS.has(r.key) && !MULT_FIELDS.has(r.key) && !DURATION_FIELDS.has(r.key) && !QTY_FIELDS.has(r.key)) continue;
    if (r.anti && r.anti.test(lbl)) continue;
    if (r.re.test(lbl)) {
      if (!best || r.score > best.score) best = { key: r.key, score: r.score };
    }
  }
  return best;
}

const PROJ_SUBTOTAL_SKIP_RE =
  /(?:\bsub[\s-]*totals?\b|^(?:solar|wind|storage|bess|ercot|pjm|caiso|miso|spp)\b.*\btotals?\b|^total\s+(?:solar|wind|storage|bess|ercot|pjm|caiso)\b)/i;
const PROJ_TOTAL_STOP_RE =
  /^(?:grand\s+total|consolidated\s+total|portfolio\s+total|totals?|total\s*[:\-–—]\s*all\s+(?:projects?|sites?|assets?)|total\s+(?:portfolio|projects?|sites?|assets?|capex|itc|tax[\s-]*equity)|all\s+(?:projects?|sites?))(?:\s*[:\-–—]|\s*\(.*\))?$/i;

interface ProjectFooting {
  sheet: string;
  tableIdx: number;
  start: number;
  end: number;
  capex?: ExtractedField;
  itc?: ExtractedField;
  teContrib?: ExtractedField;
  sponsorEq?: ExtractedField;
}

function parseSheetFieldsAndProjects(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  projects: TaxEquityProjectRow[],
  footings: ProjectFooting[],
  tableCounter: { next: number },
): void {
  let maxRow = 0;
  let maxCol = 0;
  const rowNonEmptyCounts = new Map<number, number>();
  const rowHasNumericCol2Plus = new Set<number>();
  const rowHasNonYearNumericCol2Plus = new Set<number>();
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    if (getCellText(cell)) rowNonEmptyCounts.set(cell.row, (rowNonEmptyCounts.get(cell.row) ?? 0) + 1);
    if (cell.col >= 2) {
      const pv = getParsedCellVal(cell);
      if (pv) {
        rowHasNumericCol2Plus.add(cell.row);
        const isStandaloneYear =
          !pv.hasCurrencySymbol &&
          !pv.hasExplicitScale &&
          !pv.isPercent &&
          !pv.isBps &&
          !pv.isMultiple &&
          Number.isInteger(pv.value) &&
          pv.value >= 1900 &&
          pv.value <= 2100;
        if (!isStandaloneYear) rowHasNonYearNumericCol2Plus.add(cell.row);
      }
    }
  }
  if (maxRow === 0 || maxCol === 0) return;

  const occupiedCells = new Set<string>();
  const markRangeOccupied = (rowIdx: number, startCol: number, endCol: number) => {
    for (let cc = startCol; cc <= endCol; cc++) occupiedCells.add(`${rowIdx},${cc}`);
  };

  const parseProjectHeaderBlocks = (rowIdx: number) => {
    type Cand = {
      startCol: number;
      endCol: number;
      project?: number;
      tech?: number;
      mw?: number;
      capex?: number;
      itc?: number;
      teContrib?: number;
      sponsorEq?: number;
      flipIrr?: number;
      flipYrs?: number;
    };
    const blocks: Cand[] = [];
    let cur: Cand = { startCol: 1, endCol: 1 };
    const flush = () => {
      if (cur.project !== undefined && (cur.capex !== undefined || cur.teContrib !== undefined || cur.itc !== undefined)) {
        blocks.push(cur);
      }
    };
    for (let c = 1; c <= maxCol; c++) {
      const txt = getCellText(sheet.cells.get(`${colIndexToLetter(c)}${rowIdx}`));
      if (!txt) {
        if (cur.project !== undefined || cur.capex !== undefined || cur.teContrib !== undefined) {
          flush();
          cur = { startCol: c + 1, endCol: c + 1 };
        }
        continue;
      }
      const h = normalizeLabel(txt);
      if (!h) continue;
      const isProjHdr = /\b(?:project(?:\s+name)?|site(?:\s+name)?|facility|asset(?:\s+name)?|spv|plant)\b/i.test(h) && !/\b(?:capex|cost|itc|ptc|te|equity|irr|flip|mw)\b/i.test(h);
      if (isProjHdr && cur.project !== undefined) {
        flush();
        cur = { startCol: c, endCol: c };
      }
      if (cur.project === undefined && cur.capex === undefined && cur.teContrib === undefined) cur.startCol = c;
      cur.endCol = c;
      if (cur.project === undefined && isProjHdr) cur.project = c;
      else if (cur.tech === undefined && /\b(?:tech(?:nology)?|resource|type|iso|market)\b/i.test(h)) cur.tech = c;
      else if (cur.mw === undefined && /\b(?:capacity|mw|nameplate)\b/i.test(h) && !/mwh|factor|%|pct|util/i.test(h)) cur.mw = c;
      else if (cur.capex === undefined && /\b(?:capex|project\s+cost|installed\s+cost)\b/i.test(h) && !/%|\bpct\b/i.test(h)) cur.capex = c;
      else if (cur.itc === undefined && (/\b(?:itc|tax\s+credit)\b/i.test(h)) && !/%|\bpct\b|\brate\b|\bbasis\b|\bper\s+credit\b/i.test(h)) cur.itc = c;
      else if (cur.teContrib === undefined && /\b(?:te|tax[\s-]*equity)\s+(?:contrib(?:ution)?|investment|capital|funding)\b/i.test(h) && !/%|\bpct\b/i.test(h)) cur.teContrib = c;
      else if (cur.sponsorEq === undefined && /\b(?:sponsor|developer)\s+(?:cash\s+)?equity\b/i.test(h) && !/%|\bpct\b|\bshare\b/i.test(h)) cur.sponsorEq = c;
      else if (cur.flipIrr === undefined && /\b(?:flip\s+irr|te\s+irr|target\s+irr)\b/i.test(h)) cur.flipIrr = c;
      else if (cur.flipYrs === undefined && /\b(?:flip\s+year|flip\s+yrs?|years?\s+to\s+flip)\b/i.test(h)) cur.flipYrs = c;
    }
    flush();
    return blocks;
  };

  let firstSchedRow = Infinity;
  for (let r = 1; r <= maxRow; r++) {
    if (parseProjectHeaderBlocks(r).length > 0) {
      firstSchedRow = r;
      break;
    }
  }

  let moneyBannerScale = 1;
  for (const cell of sheet.cells.values()) {
    if (cell.row <= 6 && cell.row < firstSchedRow) {
      const cnt = rowNonEmptyCounts.get(cell.row) ?? 0;
      const allowRow1Year = cell.row === 1 && cnt <= 2 && !rowHasNonYearNumericCol2Plus.has(cell.row);
      if (rowHasNumericCol2Plus.has(cell.row) && !allowRow1Year) continue;
      if (cnt >= 3 && cell.row > 1) continue;
      const txt = getCellText(cell);
      if (txt) {
        const hasExplicitMoneyBanner =
          /\(\s*(?:(?:US\$|C\$|A\$|NZ\$|S\$|HK\$|R\$|MX\$|NT\$|[$€£¥₹₩]|USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|SGD|HKD|INR|KRW|CNY|SEK|NOK|DKK|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\s*)?(?:in\s+)?(?:billions?|bn|b|millions?|mm|mn|m|thousands?|000s|k)\s*\)/i.test(txt) ||
          /\b(?:USD|EUR|GBP|CAD|AUD|[$€£¥])\s+in\s+(?:millions?|thousands?|billions?)\b/i.test(txt);
        if (hasExplicitMoneyBanner || !NON_MONEY_QUANTITY_RE.test(txt)) {
          const ms = Math.max(Number(detectScaleBanner(txt)) || 1, detectMoneyScaleMultiplier(txt, 1));
          if (ms > moneyBannerScale) moneyBannerScale = ms;
        }
      }
    }
  }

  let rScan = 1;
  while (rScan <= maxRow) {
    const blocks = parseProjectHeaderBlocks(rScan);
    if (blocks.length > 0) {
      let maxEndRow = rScan;
      for (const cand of blocks) {
        markRangeOccupied(rScan, cand.startCol, cand.endCol);
        const hdrScale = (col?: number): number => {
          if (col === undefined) return moneyBannerScale;
          const t = getCellText(sheet.cells.get(`${colIndexToLetter(col)}${rScan}`));
          return detectMoneyScaleMultiplier(t, moneyBannerScale);
        };
        const hdrHasPct = (col?: number): boolean => {
          if (col === undefined) return false;
          return /%|\bpct\b|\bpercent/i.test(getCellText(sheet.cells.get(`${colIndexToLetter(col)}${rScan}`)));
        };
        const sCapex = hdrScale(cand.capex);
        const sItc = hdrScale(cand.itc);
        const sTe = hdrScale(cand.teContrib);
        const sSpon = hdrScale(cand.sponsorEq);
        const irrHdrPct = hdrHasPct(cand.flipIrr);

        const startIdx = projects.length;
        const curTableIdx = tableCounter.next;
        let totCapex: ExtractedField | undefined;
        let totItc: ExtractedField | undefined;
        let totTe: ExtractedField | undefined;
        let totSpon: ExtractedField | undefined;

        let rr = rScan + 1;
        for (; rr <= maxRow; rr++) {
          const nameTxt = normalizeLabel(getCellText(sheet.cells.get(`${colIndexToLetter(cand.project!)}${rr}`)));
          if (!nameTxt) {
            let anyVal = false;
            for (let cc = cand.startCol; cc <= cand.endCol; cc++) {
              if (getCellText(sheet.cells.get(`${colIndexToLetter(cc)}${rr}`))) { anyVal = true; break; }
            }
            if (!anyVal) break;
            continue;
          }
          if (parseProjectHeaderBlocks(rr).length > 0) { rr--; break; }
          if (PROJ_SUBTOTAL_SKIP_RE.test(nameTxt)) { markRangeOccupied(rr, cand.startCol, cand.endCol); continue; }

          const readMoney = (col?: number, scale = 1): { v?: number; ref?: TaxEquityCellRef } => {
            if (col === undefined) return {};
            const addr = `${colIndexToLetter(col)}${rr}`;
            const cell = sheet.cells.get(addr);
            const p = getParsedCellVal(cell);
            if (!p || p.isPercent || p.isBps || p.isMultiple || isPercentFormat(cell?.numFmt)) return {};
            const v = p.isZeroDash ? 0 : p.value * (p.hasExplicitScale ? 1 : scale);
            return { v, ref: { sheet: sheet.name, address: addr, label: nameTxt, sourceKind: "xlsx" } };
          };
          const readPct = (col?: number, hdrPct = false): number | undefined => {
            if (col === undefined) return undefined;
            const cell = sheet.cells.get(`${colIndexToLetter(col)}${rr}`);
            const p = getParsedCellVal(cell);
            if (!p || p.isMultiple) return undefined;
            const nf = cell?.numFmt ?? "";
            if (!p.isPercent && !p.isBps && !isPercentFormat(nf) && (p.hasCurrencySymbol || p.hasExplicitScale || Boolean(detectCurrencyFromNumFmt(nf)))) return undefined;
            if (p.isZeroDash) return 0;
            if (p.isBps) return p.value / 100;
            if (p.isPercent) return p.value;
            if (isPercentFormat(nf)) return p.value * 100;
            if (!hdrPct && p.value !== 0 && Math.abs(p.value) <= 1.0) return p.value * 100;
            return p.value;
          };
          const readPlainNum = (col?: number): number | undefined => {
            if (col === undefined) return undefined;
            const cell = sheet.cells.get(`${colIndexToLetter(col)}${rr}`);
            const p = getParsedCellVal(cell);
            if (!p || p.isPercent || p.isBps || p.isMultiple || p.hasCurrencySymbol || p.hasExplicitScale || Boolean(detectCurrencyFromNumFmt(cell?.numFmt))) return undefined;
            return p.isZeroDash ? 0 : p.value;
          };

          if (PROJ_TOTAL_STOP_RE.test(nameTxt)) {
            markRangeOccupied(rr, cand.startCol, cand.endCol);
            const cC = readMoney(cand.capex, sCapex);
            const cI = readMoney(cand.itc, sItc);
            const cT = readMoney(cand.teContrib, sTe);
            const cS = readMoney(cand.sponsorEq, sSpon);
            if (cC.v !== undefined && cC.ref) totCapex = { value: cC.v, ref: cC.ref, score: 15 };
            if (cI.v !== undefined && cI.ref) totItc = { value: cI.v, ref: cI.ref, score: 15 };
            if (cT.v !== undefined && cT.ref) totTe = { value: cT.v, ref: cT.ref, score: 15 };
            if (cS.v !== undefined && cS.ref) totSpon = { value: cS.v, ref: cS.ref, score: 15 };
            break;
          }

          const cC = readMoney(cand.capex, sCapex);
          const cI = readMoney(cand.itc, sItc);
          const cT = readMoney(cand.teContrib, sTe);
          const cS = readMoney(cand.sponsorEq, sSpon);
          const mw = readPlainNum(cand.mw);
          const flipIrr = readPct(cand.flipIrr, irrHdrPct);
          const flipYrs = readPlainNum(cand.flipYrs);
          if (cC.v === undefined && cI.v === undefined && cT.v === undefined && cS.v === undefined) continue;
          markRangeOccupied(rr, cand.startCol, cand.endCol);
          projects.push({
            projectName: nameTxt,
            row: rr,
            tableIdx: curTableIdx,
            technology: cand.tech !== undefined ? normalizeLabel(getCellText(sheet.cells.get(`${colIndexToLetter(cand.tech)}${rr}`))) || undefined : undefined,
            capacityMw: mw,
            projectCapex: cC.v,
            itcAmount: cI.v,
            teContribution: cT.v,
            sponsorEquity: cS.v,
            flipIrrPct: flipIrr,
            flipYears: flipYrs,
            refs: {
              projectCapex: cC.ref,
              itcAmount: cI.ref,
              teContribution: cT.ref,
              sponsorEquity: cS.ref,
            },
          });
        }
        if (projects.length > startIdx) {
          tableCounter.next++;
          footings.push({
            sheet: sheet.name,
            tableIdx: curTableIdx,
            start: startIdx,
            end: projects.length,
            capex: totCapex,
            itc: totItc,
            teContrib: totTe,
            sponsorEq: totSpon,
          });
        }
        if (rr > maxEndRow) maxEndRow = rr;
      }
      rScan = maxEndRow + 1;
      continue;
    }
    rScan++;
  }

  let bestValueCol = 2;
  let bestColScore = -1;
  for (let c = 2; c <= Math.min(maxCol, 12); c++) {
    let hdrTxt = "";
    for (let hr = 1; hr <= Math.min(4, maxRow); hr++) {
      const t = getCellText(sheet.cells.get(`${colIndexToLetter(c)}${hr}`));
      if (t) { hdrTxt = t; break; }
    }
    let sc = 0;
    if (/\b(?:current|actual|base|closing|pro[\s-]*forma|deal|model|value|fy\s*20\d\d|q[1-4]\s*20\d\d|202\d)\b/i.test(hdrTxt)) sc += 30;
    if (/\b(?:prior|budget|variance|delta|change|notes?|comment|covenant|limit|threshold|min|max)\b/i.test(hdrTxt)) sc -= 40;
    if (sc > bestColScore) { bestColScore = sc; bestValueCol = c; }
  }

  for (let r = 1; r <= maxRow; r++) {
    let labelCol = 0;
    let labelTxt = "";
    for (let lc = 1; lc <= Math.min(3, maxCol); lc++) {
      if (occupiedCells.has(`${r},${lc}`)) continue;
      const t = getCellText(sheet.cells.get(`${colIndexToLetter(lc)}${r}`));
      if (t && /[A-Za-z]/.test(t) && !getParsedCellVal(sheet.cells.get(`${colIndexToLetter(lc)}${r}`))) {
        labelCol = lc;
        labelTxt = t;
        break;
      }
    }
    if (!labelTxt) continue;
    const matched = matchFieldKey(labelTxt);
    if (!matched) continue;

    const colOrder: number[] = [];
    if (bestValueCol > labelCol) colOrder.push(bestValueCol);
    for (let c = labelCol + 1; c <= Math.min(maxCol, labelCol + 6); c++) {
      if (!colOrder.includes(c)) colOrder.push(c);
    }

    for (const c of colOrder) {
      if (occupiedCells.has(`${r},${c}`)) continue;
      const addr = `${colIndexToLetter(c)}${r}`;
      const cell = sheet.cells.get(addr);
      const p = getParsedCellVal(cell);
      if (!p) continue;
      const nf = cell?.numFmt ?? "";
      const isPct = PCT_FIELDS.has(matched.key);
      const isMult = MULT_FIELDS.has(matched.key);
      const isDur = DURATION_FIELDS.has(matched.key);
      const isQty = QTY_FIELDS.has(matched.key);
      const isMoney = !isPct && !isMult && !isDur && !isQty;

      const isPctFmt = isPercentFormat(nf) || Boolean(cell?.isPercentFmt);
      if ((isMoney || isDur || isQty) && (isPctFmt || p.isPercent || p.isBps || p.isMultiple)) continue;
      if (isDur && (p.hasCurrencySymbol || p.hasExplicitScale || Boolean(detectCurrencyFromNumFmt(nf)))) continue;
      const allowCcyMult = matched.key === "teContributionPerCreditX";
      if (
        isMult &&
        (isPctFmt ||
          p.isPercent ||
          p.isBps ||
          p.hasExplicitScale ||
          (!allowCcyMult && (p.hasCurrencySymbol || Boolean(detectCurrencyFromNumFmt(nf)))))
      ) {
        continue;
      }
      if (isPct && (p.isMultiple || p.isYears || p.isMonths)) continue;
      if (isPct && !p.isPercent && !p.isBps && !isPctFmt && (p.hasExplicitScale || p.hasCurrencySymbol || Boolean(detectCurrencyFromNumFmt(nf)))) continue;

      let finalVal: number;
      if (p.isZeroDash) {
        finalVal = 0;
      } else if (isPct) {
        const lblHasExplicitPct = /%|\bpct\b|\bpercent/i.test(labelTxt);
        if (p.isBps) finalVal = p.value / 100;
        else if (isPctFmt) finalVal = p.value * 100;
        else if (p.isPercent) finalVal = p.value;
        else if (!lblHasExplicitPct && p.value !== 0 && Math.abs(p.value) <= 1.0) finalVal = p.value * 100;
        else finalVal = p.value;
      } else if (isDur) {
        const lblInMonths = /\(\s*(?:mos?|months?)\s*\)|\bin\s+months\b/i.test(labelTxt);
        if (p.isMonths || (!p.isYears && lblInMonths)) finalVal = p.value / 12;
        else finalVal = p.value;
      } else if (isMult || isQty) {
        finalVal = p.value;
      } else {
        const scale = p.hasExplicitScale ? 1 : detectMoneyScaleMultiplier(labelTxt, moneyBannerScale);
        finalVal = p.value * scale;
      }

      const existing = fields.get(matched.key);
      if (!existing || matched.score > existing.score) {
        fields.set(matched.key, {
          value: finalVal,
          ref: { sheet: sheet.name, address: addr, label: normalizeLabel(labelTxt), sourceKind: "xlsx" },
          score: matched.score,
        });
      }
      break;
    }
  }
}

function pdfCellScaledMoney(cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number], tableScale: number, rowLabel: string): number {
  const base = Number(cell.parsed.valueMicro) / 1_000_000;
  if (cell.parsed.scaleMultiplier > 1n || cell.scaleSource !== "none") return base;
  if (cell.appliedScale > 1n) return base * Number(cell.appliedScale);
  return base * detectMoneyScaleMultiplier(rowLabel, tableScale);
}

function pdfCellUnscaled(cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number]): number {
  const rawVal = Number(cell.parsed.valueMicro) / 1_000_000;
  if (cell.scaleSource === "banner" || cell.scaleSource === "row_override") {
    const div = cell.appliedScale > 1n ? Number(cell.appliedScale) : cell.parsed.scaleMultiplier > 1n ? Number(cell.parsed.scaleMultiplier) : 1;
    if (div > 1) return rawVal / div;
  }
  return rawVal;
}

function parsePdfTaxEquity(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  projects: TaxEquityProjectRow[],
  footings: ProjectFooting[],
  tableCounter: { next: number },
): void {
  type Role = "mw" | "capex" | "itc" | "teContrib" | "sponsorEq" | "flipIrr" | "flipYrs";
  const classifyHdr = (h: string): Role | null => {
    const n = normalizeLabel(h);
    if (!n) return null;
    if (/\b(?:capacity|mw|nameplate)\b/i.test(n) && !/mwh|factor|%|pct|util/i.test(n)) return "mw";
    if (/\b(?:capex|project\s+cost|installed\s+cost)\b/i.test(n) && !/%|\bpct\b/i.test(n)) return "capex";
    if (/\b(?:itc|tax\s+credit)\b/i.test(n) && !/%|\bpct\b|\brate\b|\bbasis\b|\bper\s+credit\b/i.test(n)) return "itc";
    if (/\b(?:te|tax[\s-]*equity)\s+(?:contrib(?:ution)?|investment|capital|funding)\b/i.test(n) && !/%|\bpct\b/i.test(n)) return "teContrib";
    if (/\b(?:sponsor|developer)\s+(?:cash\s+)?equity\b/i.test(n) && !/%|\bpct\b|\bshare\b/i.test(n)) return "sponsorEq";
    if (/\b(?:flip\s+irr|te\s+irr|target\s+irr)\b/i.test(n)) return "flipIrr";
    if (/\b(?:flip\s+year|flip\s+yrs?|years?\s+to\s+flip)\b/i.test(n)) return "flipYrs";
    return null;
  };

  for (const tbl of pdf.tables) {
    const bannerScale = tbl.bannerScale > 1n ? Number(tbl.bannerScale) : 1;
    const hdrs = tbl.headers.map((h) => normalizeLabel(h));
    const hasProjHdr = hdrs.length > 0 && /\b(?:project|site|facility|asset|spv|plant)\b/i.test(hdrs[0]!);
    const numericRoles: Array<{ role: Role | null; hdrHasPct: boolean }> = [];
    for (let i = 1; i < hdrs.length; i++) {
      numericRoles.push({ role: classifyHdr(hdrs[i]!), hdrHasPct: /%|\bpct\b|\bpercent/i.test(hdrs[i]!) });
    }
    if (hasProjHdr && numericRoles.some((x) => x.role === "capex" || x.role === "teContrib" || x.role === "itc")) {
      const start = projects.length;
      const curTableIdx = tableCounter.next;
      let totCapex: ExtractedField | undefined, totItc: ExtractedField | undefined, totTe: ExtractedField | undefined, totSpon: ExtractedField | undefined;
      for (let ri = 0; ri < tbl.rows.length; ri++) {
        const row = tbl.rows[ri]!;
        const lbl = normalizeLabel(row.label);
        if (!lbl || PROJ_SUBTOTAL_SKIP_RE.test(lbl)) continue;
        const isTot = PROJ_TOTAL_STOP_RE.test(lbl);
        let mw: number | undefined, capex: number | undefined, itc: number | undefined, teContrib: number | undefined, sponsorEq: number | undefined, flipIrr: number | undefined, flipYrs: number | undefined;
        let capexRef: TaxEquityCellRef | undefined, itcRef: TaxEquityCellRef | undefined, teRef: TaxEquityCellRef | undefined, sponRef: TaxEquityCellRef | undefined;
        for (let ci = 0; ci < row.cells.length; ci++) {
          const cell = row.cells[ci]!;
          const hdrTxt = normalizeLabel(cell.colHeader || "");
          const role = hdrTxt ? classifyHdr(hdrTxt) : (numericRoles[ci]?.role ?? null);
          const hdrPct = hdrTxt ? /%|\bpct\b|\bpercent/i.test(hdrTxt) : (numericRoles[ci]?.hdrHasPct ?? false);
          if (!role) continue;
          const ref: TaxEquityCellRef = { sheet: `PDF p.${tbl.page}`, address: `${tbl.id}:R${row.rowIndex}C${ci + 1}`, label: lbl, sourceKind: "pdf" };
          if (role === "flipIrr") {
            const rawIrr = cell.rawText.trim();
            const isBpsIrr = /\bbps\s*$/i.test(rawIrr);
            const u = pdfCellUnscaled(cell);
            flipIrr = isBpsIrr ? u / 100 : cell.parsed.isPercent ? u : !hdrPct && u !== 0 && Math.abs(u) <= 1 ? u * 100 : u;
          } else if (role === "mw" || role === "flipYrs") {
            const rawC = cell.rawText.trim();
            if (cell.parsed.isPercent || /\bbps\s*$/i.test(rawC) || Boolean(detectCurrencyFromText(rawC)) || cell.parsed.scaleMultiplier > 1n) continue;
            const u = pdfCellUnscaled(cell);
            if (role === "mw") mw = u; else flipYrs = u;
          } else {
            if (cell.parsed.isPercent || /\bbps\s*$/i.test(cell.rawText.trim())) continue;
            const mv = pdfCellScaledMoney(cell, bannerScale, cell.colHeader || lbl);
            if (role === "capex") { capex = mv; capexRef = ref; }
            else if (role === "itc") { itc = mv; itcRef = ref; }
            else if (role === "teContrib") { teContrib = mv; teRef = ref; }
            else if (role === "sponsorEq") { sponsorEq = mv; sponRef = ref; }
          }
        }
        if (isTot) {
          if (capex !== undefined && capexRef) totCapex = { value: capex, ref: capexRef, score: 14 };
          if (itc !== undefined && itcRef) totItc = { value: itc, ref: itcRef, score: 14 };
          if (teContrib !== undefined && teRef) totTe = { value: teContrib, ref: teRef, score: 14 };
          if (sponsorEq !== undefined && sponRef) totSpon = { value: sponsorEq, ref: sponRef, score: 14 };
          break;
        }
        if (capex === undefined && itc === undefined && teContrib === undefined && sponsorEq === undefined) continue;
        projects.push({
          projectName: lbl,
          row: row.rowIndex,
          tableIdx: curTableIdx,
          capacityMw: mw,
          projectCapex: capex,
          itcAmount: itc,
          teContribution: teContrib,
          sponsorEquity: sponsorEq,
          flipIrrPct: flipIrr,
          flipYears: flipYrs,
          refs: { projectCapex: capexRef, itcAmount: itcRef, teContribution: teRef, sponsorEquity: sponRef },
        });
      }
      if (projects.length > start) {
        tableCounter.next++;
        footings.push({ sheet: `PDF p.${tbl.page}`, tableIdx: curTableIdx, start, end: projects.length, capex: totCapex, itc: totItc, teContrib: totTe, sponsorEq: totSpon });
      }
      continue;
    }

    let bestPdfCol = -1;
    let bestPdfScore = -Infinity;
    for (let hi = 1; hi < hdrs.length; hi++) {
      const h = hdrs[hi]!;
      let sc = hi;
      if (/\b(?:current|actual|base|closing|deal|value|model|202\d|q[1-4])\b/i.test(h)) sc += 30;
      if (/\b(?:prior|budget|variance|covenant|limit|threshold|min|max)\b/i.test(h)) sc -= 40;
      if (sc > bestPdfScore) { bestPdfScore = sc; bestPdfCol = hi - 1; }
    }

    for (const row of tbl.rows) {
      const matched = matchFieldKey(row.label);
      if (!matched || row.cells.length === 0) continue;
      const cell = (bestPdfCol >= 0 ? row.cells[bestPdfCol] : undefined) ?? row.cells[row.cells.length - 1]!;
      if (!cell) continue;
      const raw = cell.rawText.trim();
      const isBps = /\bbps\s*$/i.test(raw);
      const isMultSuf = /\d\s*x\s*$/i.test(raw) || /\bx\s*$/i.test(raw);
      const isYearsSuf = /\b(?:yrs?|years?)\s*$/i.test(raw);
      const isMonthsSuf = /\b(?:mos?|months?)\s*$/i.test(raw);
      const isDurSuf = isYearsSuf || isMonthsSuf;
      const isPct = PCT_FIELDS.has(matched.key);
      const isMult = MULT_FIELDS.has(matched.key);
      const isDur = DURATION_FIELDS.has(matched.key);
      const isQty = QTY_FIELDS.has(matched.key);
      if (!isPct && (cell.parsed.isPercent || isBps)) continue;
      if (!isMult && isMultSuf) continue;
      if (isPct && isDurSuf) continue;
      const allowCcyMult = matched.key === "teContributionPerCreditX";
      if (isPct && !cell.parsed.isPercent && !isBps && (Boolean(detectCurrencyFromText(raw)) || cell.parsed.scaleMultiplier > 1n)) continue;
      if (isDur && (Boolean(detectCurrencyFromText(raw)) || cell.parsed.scaleMultiplier > 1n)) continue;
      if (isMult && (cell.parsed.scaleMultiplier > 1n || (!allowCcyMult && Boolean(detectCurrencyFromText(raw))))) continue;
      let val: number;
      if (cell.parsed.isZeroDash) {
        val = 0;
      } else if (isPct) {
        const u = pdfCellUnscaled(cell);
        val = isBps ? u / 100 : cell.parsed.isPercent ? u : !/%|\bpct\b|\bpercent/i.test(row.label) && u !== 0 && Math.abs(u) <= 1 ? u * 100 : u;
      } else if (isDur) {
        const u = pdfCellUnscaled(cell);
        const lblInMonths = /\(\s*(?:mos?|months?)\s*\)|\bin\s+months\b/i.test(row.label);
        val = isMonthsSuf || (!isYearsSuf && lblInMonths) ? u / 12 : u;
      } else if (isMult || isQty) {
        val = pdfCellUnscaled(cell);
      } else {
        val = pdfCellScaledMoney(cell, bannerScale, row.label);
      }
      const existing = fields.get(matched.key);
      if (!existing || matched.score > existing.score) {
        fields.set(matched.key, {
          value: val,
          ref: { sheet: `PDF p.${tbl.page}`, address: `${tbl.id}:R${row.rowIndex}`, label: normalizeLabel(row.label), sourceKind: "pdf" },
          score: matched.score,
        });
      }
    }
  }

  for (const nc of pdf.narrativeClaims ?? []) {
    const matched = matchFieldKey(nc.label);
    if (!matched || fields.has(matched.key) || nc.parsed.isZeroDash) continue;
    const rawNc = nc.rawText.trim();
    const isBps = /\bbps\s*$/i.test(rawNc);
    const isMultSuf = /\d\s*x\s*$/i.test(rawNc) || /\bx\s*$/i.test(rawNc);
    const isYearsSuf = /\b(?:yrs?|years?)\s*$/i.test(rawNc);
    const isMonthsSuf = /\b(?:mos?|months?)\s*$/i.test(rawNc);
    const isDurSuf = isYearsSuf || isMonthsSuf;
    const isPct = PCT_FIELDS.has(matched.key);
    const isMult = MULT_FIELDS.has(matched.key);
    const isDur = DURATION_FIELDS.has(matched.key);
    if (!isPct && (nc.parsed.isPercent || isBps)) continue;
    if (!isMult && isMultSuf) continue;
    if (isPct && isDurSuf) continue;
    const allowCcyMultNc = matched.key === "teContributionPerCreditX";
    if ((isPct || isDur) && !nc.parsed.isPercent && !isBps && (Boolean(detectCurrencyFromText(rawNc)) || nc.parsed.scaleMultiplier > 1n)) continue;
    if (isMult && (nc.parsed.scaleMultiplier > 1n || (!allowCcyMultNc && Boolean(detectCurrencyFromText(rawNc))))) continue;
    let base = Number(nc.parsed.valueMicro) / 1_000_000;
    if (isPct && isBps) base = base / 100;
    else if (isPct && !nc.parsed.isPercent && !/%|\bpct\b|\bpercent/i.test(nc.label) && base !== 0 && Math.abs(base) <= 1) base = base * 100;
    else if (isDur) {
      const lblInMonths = /\(\s*(?:mos?|months?)\s*\)|\bin\s+months\b/i.test(nc.label);
      if (isMonthsSuf || (!isYearsSuf && lblInMonths)) base = base / 12;
    }
    fields.set(matched.key, {
      value: base,
      ref: { sheet: `PDF p.${nc.page}`, address: `Claim:${nc.id}`, label: normalizeLabel(nc.label), sourceKind: "pdf" },
      score: matched.score - 2,
    });
  }
}

export function runTaxEquityFlipAudit(input: TaxEquityFlipAuditInput): TaxEquityFlipAuditReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "tax_equity_flip";
  const sourceKind: TaxEquityFlipAuditReport["sourceKind"] =
    input.xlsxModel && input.pdfModel ? "combined" : input.xlsxModel ? "xlsx" : "pdf";

  const opt = input.options ?? {};
  const fin = (v: number | undefined, def: number, lo: number, hi: number): number =>
    v !== undefined && Number.isFinite(v) ? Math.max(lo, Math.min(hi, v)) : def;
  const minFlipIrrPct = fin(opt.minFlipIrrPct, 7.5, 5.0, 20.0);
  const maxFlipYears = fin(opt.maxFlipYears, 8.0, 3.0, 12.0);
  const maxDroPct = fin(opt.maxDroPct, 25.0, 5.0, 40.0);
  const minBackLevDscrX = fin(opt.minBackLevDscrX, 1.3, 1.1, 5.0);
  const minP99DscrX = fin(opt.minP99DscrX, 1.0, 1.0, 3.0);
  const hasExplicitMat = opt.materiality !== undefined && Number.isFinite(opt.materiality) && opt.materiality >= 0;
  const moneyTol = hasExplicitMat ? opt.materiality! : 1_000;

  let currency = opt.currency ? opt.currency.toUpperCase() : "";
  const fields = new Map<FieldKey, ExtractedField>();
  const projects: TaxEquityProjectRow[] = [];
  const footings: ProjectFooting[] = [];
  const checks: TaxEquityAuditCheck[] = [];
  const warnings: string[] = [];
  const tableCounter = { next: 0 };

  let explicitSheetsCount = 0;
  let primarySheet = "Tax_Equity_Flip";
  let hasNonTaxEqActive = false;

  if (input.xlsxModel) {
    const sheets = input.xlsxModel.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    interface ParsedSheet {
      sheet: XlsxSheetModel;
      isExplicit: boolean;
      sFields: Map<FieldKey, ExtractedField>;
      sRows: TaxEquityProjectRow[];
      sFootings: ProjectFooting[];
      sRank: number;
    }
    const parsedSheets: ParsedSheet[] = [];
    for (const sheet of sheets) {
      const isExp = EXPLICIT_TAXEQ_SHEET_RE.test(sheet.name);
      if (isExp) explicitSheetsCount++;
      const sFields = new Map<FieldKey, ExtractedField>();
      const sRows: TaxEquityProjectRow[] = [];
      const sFootings: ProjectFooting[] = [];
      parseSheetFieldsAndProjects(sheet, sFields, sRows, sFootings, tableCounter);
      const yrM = sheet.name.match(/20(\d{2})/);
      parsedSheets.push({ sheet, isExplicit: isExp, sFields, sRows, sFootings, sRank: yrM ? 2000 + Number(yrM[1]) : 0 });
    }

    parsedSheets.sort((a, b) => {
      if (a.isExplicit !== b.isExplicit) return a.isExplicit ? -1 : 1;
      if (a.sRank !== b.sRank) return b.sRank - a.sRank;
      return b.sFields.size + b.sRows.length - (a.sFields.size + a.sRows.length);
    });

    const primaryPs = parsedSheets[0];
    if (primaryPs) primarySheet = primaryPs.sheet.name;

    if (!currency) {
      for (const ps of parsedSheets) {
        for (const cell of ps.sheet.cells.values()) {
          if (cell.row <= 6) {
            const c = detectCurrencyFromText(getCellText(cell));
            if (c) { currency = c; break; }
          }
        }
        if (currency) break;
      }
      if (!currency) {
        for (const ps of parsedSheets) {
          for (const cell of ps.sheet.cells.values()) {
            const c = detectCurrencyFromNumFmt(cell.numFmt);
            if (c) { currency = c; break; }
          }
          if (currency) break;
        }
      }
    }

    const activeSheetNames = new Set<string>();
    const maxRank = parsedSheets
      .filter((p) => !/\b(?:prior|old|archive|historical|backup)\b/i.test(p.sheet.name))
      .reduce((mx, p) => Math.max(mx, p.sRank), 0);
    for (const ps of parsedSheets) {
      if (maxRank > 0 && ps.sRank > 0 && ps.sRank < maxRank && !ps.isExplicit) continue;
      if (primaryPs?.isExplicit && !ps.isExplicit && /\b(?:prior|old|archive|historical|backup)\b/i.test(ps.sheet.name)) continue;
      let contributed = ps.isExplicit;
      for (const [k, v] of ps.sFields.entries()) {
        if (!fields.has(k)) { fields.set(k, v); contributed = true; }
      }
      const off = projects.length;
      if (ps.sRows.length > 0) contributed = true;
      projects.push(...ps.sRows);
      for (const f of ps.sFootings) footings.push({ ...f, start: f.start + off, end: f.end + off });
      if (contributed) activeSheetNames.add(ps.sheet.name);
    }

    const sheetsToScan = activeSheetNames.size > 0 ? sheets.filter((s) => activeSheetNames.has(s.name)) : sheets;
    let errIdx = 0;
    for (const s of sheetsToScan) {
      if (NON_TAXEQ_EXCLUSION_RE.test(s.name) && !EXPLICIT_TAXEQ_SHEET_RE.test(s.name)) hasNonTaxEqActive = true;
      for (const [addr, cell] of s.cells.entries()) {
        if (cell.row <= 3) {
          const t = getCellText(cell);
          if (NON_TAXEQ_EXCLUSION_RE.test(t) && !EXPLICIT_TAXEQ_SHEET_RE.test(t)) hasNonTaxEqActive = true;
        }
        const err = cellHasError(cell);
        if (err) {
          errIdx++;
          if (errIdx <= 20) {
            checks.push({
              id: `TAXEQ-ERR-${errIdx}`,
              kind: "TAXEQ_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency: currency || "USD",
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. Tax-equity flip opinions & HLBV schedules cannot close with broken formulas.`,
              refs: [{ sheet: s.name, address: addr, label: err, sourceKind: "xlsx" }],
            });
          }
        }
      }
    }
  }

  if (input.pdfModel) {
    if (!currency) {
      for (const tbl of input.pdfModel.tables) {
        const c = detectCurrencyFromText(tbl.title) ?? detectCurrencyFromText(tbl.headers.join(" "));
        if (c) { currency = c; break; }
      }
    }
    parsePdfTaxEquity(input.pdfModel, fields, projects, footings, tableCounter);
  }
  if (!currency) currency = "USD";

  let distinctiveCount = 0;
  for (const k of DISTINCTIVE_TAXEQ_ANCHORS) if (fields.has(k)) distinctiveCount++;
  let coreCount = 0;
  for (const k of CORE_TAXEQ_ANCHORS) if (fields.has(k)) coreCount++;

  const hasExplicitPdf = Boolean(
    input.pdfModel?.tables.some((t) => EXPLICIT_TAXEQ_SHEET_RE.test(`${t.title ?? ""} ${t.headers.join(" ")}`)),
  );
  const effectiveExplicit = explicitSheetsCount + (hasExplicitPdf ? 1 : 0);
  const hasHardAnchor =
    fields.has("tePreFlipTaxPct") ||
    fields.has("tePostFlipTaxPct") ||
    fields.has("eligibleItcBasis") ||
    fields.has("totalItcAmount") ||
    fields.has("macrsDepreciableBasis") ||
    fields.has("teContribution") ||
    fields.has("hlbvEndCapital") ||
    fields.has("droCapAmount") ||
    fields.has("droCapPct") ||
    fields.has("backLeverageDscrX") ||
    projects.length > 0;

  const hasFlipSpecificAnchor = [...PARTNERSHIP_FLIP_SPECIFIC_ANCHORS].some((k) => fields.has(k));

  if (
    (hasNonTaxEqActive && !hasHardAnchor) ||
    (!hasFlipSpecificAnchor && !(effectiveExplicit > 0 && projects.length > 0)) ||
    (distinctiveCount === 0 && !(effectiveExplicit > 0 && projects.length > 0)) ||
    (coreCount < 2 && projects.length === 0)
  ) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, projectCount: 0, taxEqScore: 0, taxEqGrade: "F" },
      checks: [],
      projects: [],
      warnings: ["No Institutional Renewable Energy / Tax-Equity Partnership Flip model detected (requires IRS Rev. Proc. 2007-65 Flip Allocations, ITC/PTC Basis, HLBV Capital Account, DRO, or Back-Leverage DSCR metrics)."],
    };
  }

  const getVal = (k: FieldKey) => fields.get(k)?.value;
  const getRef = (k: FieldKey) => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): TaxEquityCellRef[] =>
    keys.map((k) => fields.get(k)?.ref).filter((r): r is TaxEquityCellRef => Boolean(r));
  const addCheck = (c: Omit<TaxEquityAuditCheck, "severity">) => {
    checks.push({ ...c, severity: c.status === "FAIL" ? "RED" : c.status === "WARNING" ? "AMBER" : "GREEN" });
  };

  // Input Integrity Guards
  const checkNonNeg = (k: FieldKey, id: string, title: string, unit: TaxEquityAuditCheck["unit"], strictPos = false) => {
    const v = getVal(k);
    if (v === undefined) return;
    if (strictPos ? v <= 0 : v < 0) {
      addCheck({
        id,
        kind: "TAXEQ_CREDITS_BASIS",
        sheetName: getRef(k)?.sheet ?? primarySheet,
        category: "Input Integrity",
        title,
        expectedValue: strictPos ? 1 : 0,
        actualValue: v,
        unit,
        currency,
        status: "FAIL",
        detail: `${title} reported ${v} (must be ${strictPos ? "> 0" : ">= 0"}).`,
        refs: collectRefs(k),
      });
    }
  };
  checkNonNeg("totalProjectCapex", "TAXEQ-CAPEX-NONPOS", "Total Project CapEx Must Be Positive", "MONEY", true);
  checkNonNeg("eligibleItcBasis", "TAXEQ-BASIS-NEG", "Eligible ITC Basis Non-Negative", "MONEY");
  checkNonNeg("totalItcAmount", "TAXEQ-ITC-NEG", "Total ITC Amount Non-Negative", "MONEY");
  checkNonNeg("macrsDepreciableBasis", "TAXEQ-MACRS-NEG", "MACRS Depreciable Basis Non-Negative", "MONEY");
  checkNonNeg("annualGenerationMwh", "TAXEQ-GEN-NEG", "Annual Generation (MWh) Non-Negative", "MWH");
  checkNonNeg("ptcRatePerMwh", "TAXEQ-PTCRATE-NEG", "PTC Rate ($/MWh) Non-Negative", "RATE_MWH");
  checkNonNeg("annualPtcAmount", "TAXEQ-PTC-NEG", "Annual PTC Amount Non-Negative", "MONEY");
  checkNonNeg("teContribution", "TAXEQ-TECONTRIB-NONPOS", "Tax-Equity Contribution Must Be Positive", "MONEY", true);
  checkNonNeg("sponsorEquity", "TAXEQ-SPONEQ-NEG", "Sponsor Equity Non-Negative", "MONEY");
  checkNonNeg("backLeverageDebt", "TAXEQ-BACKLEV-NEG", "Back-Leverage Debt Non-Negative", "MONEY");
  checkNonNeg("droCapAmount", "TAXEQ-DRO-NEG", "DRO Cap Amount Non-Negative", "MONEY");
  checkNonNeg("backLeverageDebtService", "TAXEQ-BLDS-NONPOS", "Back-Leverage Annual Debt Service Must Be Positive", "MONEY", true);
  checkNonNeg("expectedFlipYears", "TAXEQ-FLIPYRS-NONPOS", "Expected Flip Year Must Be Positive", "YRS", true);

  const checkPct0100 = (k: FieldKey, id: string, title: string) => {
    const v = getVal(k);
    if (v === undefined) return;
    if (v < 0 || v > 100) {
      addCheck({
        id,
        kind: "TAXEQ_REVPROC_FLIP",
        sheetName: getRef(k)?.sheet ?? primarySheet,
        category: "Input Integrity",
        title,
        expectedValue: 100,
        actualValue: v,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `${title} reported ${v.toFixed(2)}% (must be within [0%, 100%]).`,
        refs: collectRefs(k),
      });
    }
  };
  checkPct0100("tePreFlipTaxPct", "TAXEQ-PRETE-RANGE", "TE Pre-Flip Tax Allocation Range [0%, 100%]");
  checkPct0100("sponsorPreFlipTaxPct", "TAXEQ-PRESPON-RANGE", "Sponsor Pre-Flip Tax Allocation Range [0%, 100%]");
  checkPct0100("tePostFlipTaxPct", "TAXEQ-POSTTE-RANGE", "TE Post-Flip Tax Allocation Range [0%, 100%]");
  checkPct0100("sponsorPostFlipTaxPct", "TAXEQ-POSTSPON-RANGE", "Sponsor Post-Flip Tax Allocation Range [0%, 100%]");
  checkPct0100("itcRatePct", "TAXEQ-ITCRATE-RANGE", "ITC Rate Range [0%, 100%]");
  checkPct0100("sponsorEquitySharePct", "TAXEQ-SPONSH-RANGE", "Sponsor Equity Share Range [0%, 100%]");
  checkPct0100("droCapPct", "TAXEQ-DROPCT-RANGE", "DRO Cap % Range [0%, 100%]");

  // ── Section 1: IRS Rev. Proc. 2007-65 Safe Harbor & Partnership Flip Allocations ──
  const tePre = getVal("tePreFlipTaxPct");
  const sponPre = getVal("sponsorPreFlipTaxPct");
  const tePost = getVal("tePostFlipTaxPct");
  const sponPost = getVal("sponsorPostFlipTaxPct");
  const flipIrr = getVal("targetFlipIrrPct");
  const flipYrs = getVal("expectedFlipYears");

  if (tePre !== undefined && sponPre !== undefined) {
    const sumPre = tePre + sponPre;
    const diff = sumPre - 100;
    addCheck({
      id: "TAXEQ-PREFLIP-SUM",
      kind: "TAXEQ_REVPROC_FLIP",
      sheetName: getRef("tePreFlipTaxPct")?.sheet ?? primarySheet,
      category: "IRS Rev. Proc. 2007-65 Flip",
      title: "Pre-Flip Tax Allocation Sum Proof (TE % + Sponsor % = 100%)",
      expectedValue: 100,
      actualValue: sumPre,
      variance: diff,
      unit: "PCT",
      currency,
      status: Math.abs(diff) <= 0.05 ? "PASS" : "FAIL",
      detail: `TE Pre-Flip (${tePre.toFixed(2)}%) + Sponsor Pre-Flip (${sponPre.toFixed(2)}%) = ${sumPre.toFixed(2)}% vs 100.00%.`,
      refs: collectRefs("tePreFlipTaxPct", "sponsorPreFlipTaxPct"),
    });
  }

  if (tePre !== undefined || sponPre !== undefined) {
    const effTePre = tePre ?? (sponPre !== undefined ? 100 - sponPre : undefined);
    const effSponPre = sponPre ?? (tePre !== undefined ? 100 - tePre : undefined);
    if (effTePre !== undefined && effSponPre !== undefined) {
      const ok = effTePre <= 99.0 + 1e-6 && effSponPre >= 1.0 - 1e-6;
      addCheck({
        id: "TAXEQ-PREFLIP-SAFEHARBOR",
        kind: "TAXEQ_REVPROC_FLIP",
        sheetName: getRef("tePreFlipTaxPct")?.sheet ?? getRef("sponsorPreFlipTaxPct")?.sheet ?? primarySheet,
        category: "IRS Rev. Proc. 2007-65 Flip",
        title: "IRS Rev. Proc. 2007-65 Pre-Flip Safe Harbor (TE <= 99%, Sponsor >= 1%)",
        expectedValue: 99.0,
        actualValue: effTePre,
        variance: effTePre - 99.0,
        unit: "PCT",
        currency,
        status: ok ? "PASS" : "FAIL",
        detail: ok
          ? `PASS: Pre-flip split (${effTePre.toFixed(2)}% TE / ${effSponPre.toFixed(2)}% Sponsor) satisfies Rev. Proc. 2007-65 >=1% Sponsor minimum.`
          : `CRITICAL SAFE HARBOR VIOLATION: Pre-flip split (${effTePre.toFixed(2)}% TE / ${effSponPre.toFixed(2)}% Sponsor) breaches Rev. Proc. 2007-65 99%/1% cap.`,
        refs: collectRefs("tePreFlipTaxPct", "sponsorPreFlipTaxPct"),
      });
    }
  }

  if (tePost !== undefined && sponPost !== undefined) {
    const sumPost = tePost + sponPost;
    const diff = sumPost - 100;
    addCheck({
      id: "TAXEQ-POSTFLIP-SUM",
      kind: "TAXEQ_REVPROC_FLIP",
      sheetName: getRef("tePostFlipTaxPct")?.sheet ?? primarySheet,
      category: "IRS Rev. Proc. 2007-65 Flip",
      title: "Post-Flip Tax Allocation Sum Proof (TE % + Sponsor % = 100%)",
      expectedValue: 100,
      actualValue: sumPost,
      variance: diff,
      unit: "PCT",
      currency,
      status: Math.abs(diff) <= 0.05 ? "PASS" : "FAIL",
      detail: `TE Post-Flip (${tePost.toFixed(2)}%) + Sponsor Post-Flip (${sponPost.toFixed(2)}%) = ${sumPost.toFixed(2)}% vs 100.00%.`,
      refs: collectRefs("tePostFlipTaxPct", "sponsorPostFlipTaxPct"),
    });
  }

  const effTePost = tePost ?? (sponPost !== undefined ? 100 - sponPost : undefined);
  if (effTePost !== undefined) {
    const ok = effTePost >= 5.0 - 1e-6;
    addCheck({
      id: "TAXEQ-POSTFLIP-SAFEHARBOR",
      kind: "TAXEQ_REVPROC_FLIP",
      sheetName: getRef("tePostFlipTaxPct")?.sheet ?? getRef("sponsorPostFlipTaxPct")?.sheet ?? primarySheet,
      category: "IRS Rev. Proc. 2007-65 Flip",
      title: "IRS Rev. Proc. 2007-65 Post-Flip Safe Harbor (TE Residual >= 5.0%)",
      expectedValue: 5.0,
      actualValue: effTePost,
      variance: effTePost - 5.0,
      unit: "PCT",
      currency,
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `PASS: Post-flip TE residual (${effTePost.toFixed(2)}%) satisfies Rev. Proc. 2007-65 >= 5.0% minimum residual interest.`
        : `CRITICAL SAFE HARBOR VIOLATION: Post-flip TE residual (${effTePost.toFixed(2)}%) falls below mandatory 5.0% Rev. Proc. 2007-65 floor.`,
      refs: collectRefs("tePostFlipTaxPct", "sponsorPostFlipTaxPct"),
    });
  }

  if (flipIrr !== undefined) {
    const st: TaxEquityCheckStatus = flipIrr < 5.0 ? "FAIL" : flipIrr < minFlipIrrPct ? "WARNING" : "PASS";
    addCheck({
      id: "TAXEQ-FLIP-IRR-GATE",
      kind: "TAXEQ_REVPROC_FLIP",
      sheetName: getRef("targetFlipIrrPct")?.sheet ?? primarySheet,
      category: "IRS Rev. Proc. 2007-65 Flip",
      title: `Tax-Equity Target Flip IRR Gate (>= ${minFlipIrrPct.toFixed(1)}% PASS, non-overridable FAIL < 5.0%)`,
      expectedValue: minFlipIrrPct,
      actualValue: flipIrr,
      variance: flipIrr - minFlipIrrPct,
      unit: "PCT",
      currency,
      status: st,
      detail: st === "FAIL"
        ? `CRITICAL: Target Flip IRR (${flipIrr.toFixed(2)}%) below 5.0% non-overridable institutional tax-equity hurdle.`
        : st === "WARNING"
          ? `WATCH: Target Flip IRR (${flipIrr.toFixed(2)}%) below ${minFlipIrrPct.toFixed(1)}% committee hurdle.`
          : `PASS: Target Flip IRR (${flipIrr.toFixed(2)}%) clears >= ${minFlipIrrPct.toFixed(1)}% institutional hurdle.`,
      refs: collectRefs("targetFlipIrrPct"),
    });
  }

  if (flipYrs !== undefined && flipYrs > 0) {
    const st: TaxEquityCheckStatus = flipYrs > 12.0 ? "FAIL" : flipYrs > maxFlipYears ? "WARNING" : "PASS";
    addCheck({
      id: "TAXEQ-FLIP-YEAR-GATE",
      kind: "TAXEQ_REVPROC_FLIP",
      sheetName: getRef("expectedFlipYears")?.sheet ?? primarySheet,
      category: "IRS Rev. Proc. 2007-65 Flip",
      title: `Expected Flip Year Horizon Gate (<= ${maxFlipYears.toFixed(1)} yrs PASS, non-overridable FAIL > 12.0 yrs)`,
      expectedValue: maxFlipYears,
      actualValue: flipYrs,
      variance: flipYrs - maxFlipYears,
      unit: "YRS",
      currency,
      status: st,
      detail: st === "FAIL"
        ? `CRITICAL: Expected flip horizon (${flipYrs.toFixed(1)} yrs) exceeds 12.0 yrs maximum (delayed flip / tax credit drag).`
        : st === "WARNING"
          ? `WATCH: Expected flip horizon (${flipYrs.toFixed(1)} yrs) exceeds ${maxFlipYears.toFixed(1)} yrs target window.`
          : `PASS: Expected flip horizon (${flipYrs.toFixed(1)} yrs) clears <= ${maxFlipYears.toFixed(1)} yrs institutional window.`,
      refs: collectRefs("expectedFlipYears"),
    });
  }

  // ── Section 2: IRA / IRC §48 ITC & §45 PTC Tax Credits, §50(c) Basis & Capital Stack ──
  const capex = getVal("totalProjectCapex");
  const itcBasis = getVal("eligibleItcBasis");
  const itcRate = getVal("itcRatePct");
  const totItc = getVal("totalItcAmount");
  const macrsBasis = getVal("macrsDepreciableBasis");
  const genMwh = getVal("annualGenerationMwh");
  const ptcRate = getVal("ptcRatePerMwh");
  const annPtc = getVal("annualPtcAmount");
  const teContrib = getVal("teContribution");
  const tePerCredit = getVal("teContributionPerCreditX");
  const sponEq = getVal("sponsorEquity");
  const sponEqShare = getVal("sponsorEquitySharePct");
  const backLevDebt = getVal("backLeverageDebt");

  if (itcBasis !== undefined && capex !== undefined && capex > 0) {
    const basisTol = hasExplicitMat ? moneyTol : Math.max(1000, capex * 0.005);
    if (itcBasis > capex + basisTol) {
      addCheck({
        id: "TAXEQ-BASIS-EXCEEDS-CAPEX",
        kind: "TAXEQ_CREDITS_BASIS",
        sheetName: getRef("eligibleItcBasis")?.sheet ?? primarySheet,
        category: "IRA ITC / PTC & Basis",
        title: "Eligible ITC Basis Exceeds Total Project CapEx",
        expectedValue: capex,
        actualValue: itcBasis,
        variance: itcBasis - capex,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Eligible ITC Basis (${formatTaxEqMoney(itcBasis, currency)}) cannot exceed Total Project CapEx (${formatTaxEqMoney(capex, currency)}).`,
        refs: collectRefs("eligibleItcBasis", "totalProjectCapex"),
      });
    }
  }

  let computedItc: number | undefined;
  if (itcBasis !== undefined && itcBasis >= 0 && itcRate !== undefined && itcRate >= 0 && itcRate <= 100) {
    computedItc = itcBasis * (itcRate / 100);
    if (totItc !== undefined) {
      const diff = totItc - computedItc;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(computedItc) * 0.005);
      addCheck({
        id: "TAXEQ-ITC-PROOF",
        kind: "TAXEQ_CREDITS_BASIS",
        sheetName: getRef("totalItcAmount")?.sheet ?? primarySheet,
        category: "IRA ITC / PTC & Basis",
        title: "Total ITC Credit Proof (Eligible ITC Basis × ITC Rate)",
        expectedValue: computedItc,
        actualValue: totItc,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `${formatTaxEqMoney(itcBasis, currency)} × ${itcRate.toFixed(2)}% = ${formatTaxEqMoney(computedItc, currency)} vs Reported ${formatTaxEqMoney(totItc, currency)}.`,
        refs: collectRefs("eligibleItcBasis", "itcRatePct", "totalItcAmount"),
      });
    }
  }
  const effItc = totItc ?? computedItc;

  if (itcBasis !== undefined && effItc !== undefined && macrsBasis !== undefined) {
    const expMacrs = itcBasis - 0.5 * effItc;
    const diff = macrsBasis - expMacrs;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(expMacrs) * 0.005);
    addCheck({
      id: "TAXEQ-DEPR-BASIS-PROOF",
      kind: "TAXEQ_CREDITS_BASIS",
      sheetName: getRef("macrsDepreciableBasis")?.sheet ?? primarySheet,
      category: "IRA ITC / PTC & Basis",
      title: "IRC §50(c) MACRS Depreciable Basis Proof (Eligible Basis − 50% × ITC)",
      expectedValue: expMacrs,
      actualValue: macrsBasis,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `${formatTaxEqMoney(itcBasis, currency)} − 50% × ${formatTaxEqMoney(effItc, currency)} = ${formatTaxEqMoney(expMacrs, currency)} vs Reported ${formatTaxEqMoney(macrsBasis, currency)}.`,
      refs: collectRefs("eligibleItcBasis", "totalItcAmount", "macrsDepreciableBasis"),
    });
  }

  if (genMwh !== undefined && genMwh >= 0 && ptcRate !== undefined && ptcRate >= 0 && annPtc !== undefined) {
    const expPtc = genMwh * ptcRate;
    const diff = annPtc - expPtc;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(expPtc) * 0.005);
    const ccyPfx = FORMAT_CCY_PREFIX[currency] ?? `${currency} `;
    addCheck({
      id: "TAXEQ-PTC-PROOF",
      kind: "TAXEQ_CREDITS_BASIS",
      sheetName: getRef("annualPtcAmount")?.sheet ?? primarySheet,
      category: "IRA ITC / PTC & Basis",
      title: "Annual IRC §45 PTC Proof (Annual Generation MWh × PTC Rate)",
      expectedValue: expPtc,
      actualValue: annPtc,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `${genMwh.toLocaleString("en-US", { maximumFractionDigits: 0 })} MWh × ${ccyPfx}${ptcRate.toFixed(2)}/MWh = ${formatTaxEqMoney(expPtc, currency)} vs Reported ${formatTaxEqMoney(annPtc, currency)}.`,
      refs: collectRefs("annualGenerationMwh", "ptcRatePerMwh", "annualPtcAmount"),
    });
  }

  let computedTePerCredit: number | undefined;
  if (teContrib !== undefined && effItc !== undefined && effItc > 0) {
    computedTePerCredit = teContrib / effItc;
    if (tePerCredit !== undefined) {
      const diff = tePerCredit - computedTePerCredit;
      addCheck({
        id: "TAXEQ-TE-CONTRIB-PROOF",
        kind: "TAXEQ_CREDITS_BASIS",
        sheetName: getRef("teContributionPerCreditX")?.sheet ?? primarySheet,
        category: "IRA ITC / PTC & Basis",
        title: "Tax-Equity Pricing Multiple Proof (TE Contribution / Total ITC)",
        expectedValue: computedTePerCredit,
        actualValue: tePerCredit,
        variance: diff,
        unit: "X",
        currency,
        status: Math.abs(diff) <= 0.03 ? "PASS" : "FAIL",
        detail: `${formatTaxEqMoney(teContrib, currency)} / ${formatTaxEqMoney(effItc, currency)} = ${computedTePerCredit.toFixed(2)}x vs Reported ${tePerCredit.toFixed(2)}x.`,
        refs: collectRefs("teContribution", "totalItcAmount", "teContributionPerCreditX"),
      });
    }
  }
  const effTePerCredit = tePerCredit ?? computedTePerCredit;
  if (effTePerCredit !== undefined) {
    const st: TaxEquityCheckStatus =
      effTePerCredit < 0.7 || effTePerCredit > 2.25
        ? "FAIL"
        : effTePerCredit < 0.85 || effTePerCredit > 1.65
          ? "WARNING"
          : "PASS";
    addCheck({
      id: "TAXEQ-TE-PRICING-GATE",
      kind: "TAXEQ_CREDITS_BASIS",
      sheetName: getRef("teContributionPerCreditX")?.sheet ?? getRef("teContribution")?.sheet ?? primarySheet,
      category: "IRA ITC / PTC & Basis",
      title: "Institutional Tax-Equity Pricing Sanity Gate ([0.85x, 1.65x] PASS, FAIL < 0.70x or > 2.25x)",
      expectedValue: 1.15,
      actualValue: effTePerCredit,
      variance: effTePerCredit - 1.15,
      unit: "X",
      currency,
      status: st,
      detail: st === "FAIL"
        ? `CRITICAL: TE contribution multiple (${effTePerCredit.toFixed(2)}x per ITC dollar) is outside institutional bounds [0.70x, 2.25x].`
        : st === "WARNING"
          ? `WATCH: TE contribution multiple (${effTePerCredit.toFixed(2)}x) sits outside standard solar/BESS partnership flip range [0.85x, 1.65x].`
          : `PASS: TE contribution multiple (${effTePerCredit.toFixed(2)}x per ITC dollar) sits within institutional market pricing.`,
      refs: collectRefs("teContribution", "totalItcAmount", "teContributionPerCreditX"),
    });
  }

  if (capex !== undefined && teContrib !== undefined && sponEq !== undefined) {
    const sumSources = teContrib + sponEq + (backLevDebt ?? 0);
    const diff = sumSources - capex;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(capex) * 0.005);
    addCheck({
      id: "TAXEQ-CAPEX-SOURCES-PROOF",
      kind: "TAXEQ_CREDITS_BASIS",
      sheetName: getRef("totalProjectCapex")?.sheet ?? primarySheet,
      category: "IRA ITC / PTC & Basis",
      title: "Capital Stack Sources = Uses Proof (TE + Sponsor Equity + Back-Leverage = CapEx)",
      expectedValue: capex,
      actualValue: sumSources,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `TE (${formatTaxEqMoney(teContrib, currency)}) + Sponsor (${formatTaxEqMoney(sponEq, currency)})${backLevDebt !== undefined ? ` + Back-Lev (${formatTaxEqMoney(backLevDebt, currency)})` : ""} = ${formatTaxEqMoney(sumSources, currency)} vs CapEx (${formatTaxEqMoney(capex, currency)}).`,
      refs: collectRefs("teContribution", "sponsorEquity", "backLeverageDebt", "totalProjectCapex"),
    });
  }

  let computedSponShare: number | undefined;
  if (sponEq !== undefined && capex !== undefined && capex > 0) {
    computedSponShare = (sponEq / capex) * 100;
    if (sponEqShare !== undefined) {
      const diff = sponEqShare - computedSponShare;
      addCheck({
        id: "TAXEQ-SPONSOR-EQUITY-SHARE-PROOF",
        kind: "TAXEQ_REVPROC_FLIP",
        sheetName: getRef("sponsorEquitySharePct")?.sheet ?? primarySheet,
        category: "IRS Rev. Proc. 2007-65 Flip",
        title: "Sponsor Equity Share Proof (Sponsor Equity / Total Project CapEx)",
        expectedValue: computedSponShare,
        actualValue: sponEqShare,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `${formatTaxEqMoney(sponEq, currency)} / ${formatTaxEqMoney(capex, currency)} = ${computedSponShare.toFixed(2)}% vs Reported ${sponEqShare.toFixed(2)}%.`,
        refs: collectRefs("sponsorEquity", "totalProjectCapex", "sponsorEquitySharePct"),
      });
    }
  }
  const effSponShare = computedSponShare !== undefined && sponEqShare !== undefined
    ? Math.min(computedSponShare, sponEqShare)
    : (computedSponShare ?? sponEqShare);
  if (effSponShare !== undefined) {
    const st: TaxEquityCheckStatus = effSponShare < 10.0 ? "FAIL" : effSponShare < 20.0 ? "WARNING" : "PASS";
    addCheck({
      id: "TAXEQ-SPONSOR-EQUITY-GATE",
      kind: "TAXEQ_REVPROC_FLIP",
      sheetName: getRef("sponsorEquitySharePct")?.sheet ?? getRef("sponsorEquity")?.sheet ?? primarySheet,
      category: "IRS Rev. Proc. 2007-65 Flip",
      title: "Sponsor Unconditional Equity Share Gate (>= 20.0% PASS, WATCH 10..20%, FAIL < 10.0%)",
      expectedValue: 20.0,
      actualValue: effSponShare,
      variance: effSponShare - 20.0,
      unit: "PCT",
      currency,
      status: st,
      detail: st === "FAIL"
        ? `CRITICAL: Sponsor equity share (${effSponShare.toFixed(2)}%) below 10.0% minimum economic skin-in-the-game.`
        : st === "WARNING"
          ? `WATCH: Sponsor equity share (${effSponShare.toFixed(2)}%) below 20.0% Rev. Proc. 2007-65 unconditional capital benchmark.`
          : `PASS: Sponsor equity share (${effSponShare.toFixed(2)}%) clears >= 20.0% institutional commitment.`,
      refs: collectRefs("sponsorEquitySharePct", "sponsorEquity", "totalProjectCapex"),
    });
  }

  // ── Section 3: HLBV Capital Account, DRO Cap & Back-Leverage DSCR ──
  const hlbvBeg = getVal("hlbvBegCapital");
  const hlbvTax = getVal("hlbvTaxAlloc");
  const hlbvDist = getVal("hlbvCashDist");
  const hlbvEnd = getVal("hlbvEndCapital");
  const droAmt = getVal("droCapAmount");
  const droPct = getVal("droCapPct");
  const sponCf = getVal("sponsorDistributableCf");
  const blDs = getVal("backLeverageDebtService");
  const blDscr = getVal("backLeverageDscrX");
  const p99Dscr = getVal("p99DscrX");

  if (hlbvBeg !== undefined && teContrib !== undefined && hlbvTax !== undefined && hlbvDist !== undefined && hlbvEnd !== undefined) {
    if (hlbvDist < 0) {
      warnings.push(`HLBV TE Cash Distributions reported as negative outflow (${formatTaxEqMoney(hlbvDist, currency)}); normalized using absolute distribution magnitude.`);
    }
    const expEnd = hlbvBeg + teContrib + hlbvTax - Math.abs(hlbvDist);
    const diff = hlbvEnd - expEnd;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(teContrib) * 0.005);
    addCheck({
      id: "TAXEQ-HLBV-BRIDGE",
      kind: "TAXEQ_HLBV_DSCR",
      sheetName: getRef("hlbvEndCapital")?.sheet ?? primarySheet,
      category: "HLBV & Back-Leverage DSCR",
      title: "HLBV TE Capital Account Roll-Forward (Beg + Contrib + Tax Alloc − Cash Dist = End)",
      expectedValue: expEnd,
      actualValue: hlbvEnd,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `${formatTaxEqMoney(hlbvBeg, currency)} + ${formatTaxEqMoney(teContrib, currency)} + ${formatTaxEqMoney(hlbvTax, currency)} − ${formatTaxEqMoney(Math.abs(hlbvDist), currency)} = ${formatTaxEqMoney(expEnd, currency)} vs Reported ${formatTaxEqMoney(hlbvEnd, currency)}.`,
      refs: collectRefs("hlbvBegCapital", "teContribution", "hlbvTaxAlloc", "hlbvCashDist", "hlbvEndCapital"),
    });
  }

  if (hlbvEnd !== undefined && hlbvEnd < 0) {
    const droFloor = droAmt !== undefined && droAmt >= 0 ? -droAmt : 0;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(droFloor) * 0.005);
    if (hlbvEnd < droFloor - tol) {
      addCheck({
        id: "TAXEQ-HLBV-DRO-BREACH",
        kind: "TAXEQ_HLBV_DSCR",
        sheetName: getRef("hlbvEndCapital")?.sheet ?? primarySheet,
        category: "HLBV & Back-Leverage DSCR",
        title: "IRC §704(b) HLBV Capital Account Deficit Exceeds DRO Cap",
        expectedValue: droFloor,
        actualValue: hlbvEnd,
        variance: hlbvEnd - droFloor,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `CRITICAL §704(b) VIOLATION: Ending TE Capital Account (${formatTaxEqMoney(hlbvEnd, currency)}) breaches ${droAmt !== undefined ? `DRO cap floor (${formatTaxEqMoney(droFloor, currency)})` : "$0 (no DRO specified)"}; excess tax losses must reallocate to Sponsor.`,
        refs: collectRefs("hlbvEndCapital", "droCapAmount"),
      });
    }
  }

  let computedDroPct: number | undefined;
  if (droAmt !== undefined && droAmt >= 0 && teContrib !== undefined && teContrib > 0) {
    computedDroPct = (droAmt / teContrib) * 100;
    if (droPct !== undefined) {
      const diff = droPct - computedDroPct;
      addCheck({
        id: "TAXEQ-DRO-PCT-PROOF",
        kind: "TAXEQ_HLBV_DSCR",
        sheetName: getRef("droCapPct")?.sheet ?? primarySheet,
        category: "HLBV & Back-Leverage DSCR",
        title: "DRO Cap % of TE Contribution Proof (DRO Cap / TE Contribution)",
        expectedValue: computedDroPct,
        actualValue: droPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `${formatTaxEqMoney(droAmt, currency)} / ${formatTaxEqMoney(teContrib, currency)} = ${computedDroPct.toFixed(2)}% vs Reported ${droPct.toFixed(2)}%.`,
        refs: collectRefs("droCapAmount", "teContribution", "droCapPct"),
      });
    }
  }
  const effDroPct = droPct ?? computedDroPct;
  if (effDroPct !== undefined && effDroPct >= 0) {
    const st: TaxEquityCheckStatus = effDroPct > 40.0 ? "FAIL" : effDroPct > maxDroPct ? "WARNING" : "PASS";
    addCheck({
      id: "TAXEQ-DRO-CAP-GATE",
      kind: "TAXEQ_HLBV_DSCR",
      sheetName: getRef("droCapPct")?.sheet ?? getRef("droCapAmount")?.sheet ?? primarySheet,
      category: "HLBV & Back-Leverage DSCR",
      title: `Tax-Equity DRO Cap Gate (<= ${maxDroPct.toFixed(1)}% PASS, non-overridable FAIL > 40.0%)`,
      expectedValue: maxDroPct,
      actualValue: effDroPct,
      variance: effDroPct - maxDroPct,
      unit: "PCT",
      currency,
      status: st,
      detail: st === "FAIL"
        ? `CRITICAL: DRO cap (${effDroPct.toFixed(2)}% of TE contribution) exceeds 40.0% non-overridable IRS recharacterization ceiling.`
        : st === "WARNING"
          ? `WATCH: DRO cap (${effDroPct.toFixed(2)}%) exceeds ${maxDroPct.toFixed(1)}% institutional tax-equity policy.`
          : `PASS: DRO cap (${effDroPct.toFixed(2)}%) clears <= ${maxDroPct.toFixed(1)}% institutional limit.`,
      refs: collectRefs("droCapPct", "droCapAmount", "teContribution"),
    });
  }

  let computedBlDscr: number | undefined;
  if (sponCf !== undefined && blDs !== undefined && blDs > 0) {
    computedBlDscr = sponCf / blDs;
    if (blDscr !== undefined) {
      const diff = blDscr - computedBlDscr;
      addCheck({
        id: "TAXEQ-BACKLEV-DSCR-PROOF",
        kind: "TAXEQ_HLBV_DSCR",
        sheetName: getRef("backLeverageDscrX")?.sheet ?? primarySheet,
        category: "HLBV & Back-Leverage DSCR",
        title: "Back-Leverage DSCR Proof (Sponsor Distributable CF / Back-Lev Debt Service)",
        expectedValue: computedBlDscr,
        actualValue: blDscr,
        variance: diff,
        unit: "X",
        currency,
        status: Math.abs(diff) <= 0.03 ? "PASS" : "FAIL",
        detail: `${formatTaxEqMoney(sponCf, currency)} / ${formatTaxEqMoney(blDs, currency)} = ${computedBlDscr.toFixed(2)}x vs Reported ${blDscr.toFixed(2)}x.`,
        refs: collectRefs("sponsorDistributableCf", "backLeverageDebtService", "backLeverageDscrX"),
      });
    }
  }
  const effBlDscr = blDscr ?? computedBlDscr;
  if (effBlDscr !== undefined) {
    const st: TaxEquityCheckStatus = effBlDscr < 1.1 ? "FAIL" : effBlDscr < minBackLevDscrX ? "WARNING" : "PASS";
    addCheck({
      id: "TAXEQ-BACKLEV-DSCR-GATE",
      kind: "TAXEQ_HLBV_DSCR",
      sheetName: getRef("backLeverageDscrX")?.sheet ?? getRef("sponsorDistributableCf")?.sheet ?? primarySheet,
      category: "HLBV & Back-Leverage DSCR",
      title: `Back-Leverage DSCR Covenant Gate (>= ${minBackLevDscrX.toFixed(2)}x PASS, non-overridable FAIL < 1.10x)`,
      expectedValue: minBackLevDscrX,
      actualValue: effBlDscr,
      variance: effBlDscr - minBackLevDscrX,
      unit: "X",
      currency,
      status: st,
      detail: st === "FAIL"
        ? `CRITICAL: Back-Leverage DSCR (${effBlDscr.toFixed(2)}x) breaches 1.10x non-overridable default floor.`
        : st === "WARNING"
          ? `WATCH: Back-Leverage DSCR (${effBlDscr.toFixed(2)}x) below ${minBackLevDscrX.toFixed(2)}x sizing covenant.`
          : `PASS: Back-Leverage DSCR (${effBlDscr.toFixed(2)}x) clears >= ${minBackLevDscrX.toFixed(2)}x covenant.`,
      refs: collectRefs("backLeverageDscrX", "sponsorDistributableCf", "backLeverageDebtService"),
    });
  }

  if (p99Dscr !== undefined) {
    const st: TaxEquityCheckStatus = p99Dscr < 1.0 ? "FAIL" : p99Dscr < minP99DscrX ? "WARNING" : "PASS";
    addCheck({
      id: "TAXEQ-P99-DSCR-GATE",
      kind: "TAXEQ_HLBV_DSCR",
      sheetName: getRef("p99DscrX")?.sheet ?? primarySheet,
      category: "HLBV & Back-Leverage DSCR",
      title: `P99 Downside Generation DSCR Gate (>= ${minP99DscrX.toFixed(2)}x PASS, non-overridable FAIL < 1.00x)`,
      expectedValue: minP99DscrX,
      actualValue: p99Dscr,
      variance: p99Dscr - minP99DscrX,
      unit: "X",
      currency,
      status: st,
      detail: st === "FAIL"
        ? `CRITICAL: 1-Year P99 downside DSCR (${p99Dscr.toFixed(2)}x) breaches 1.00x debt-service break-even floor.`
        : st === "WARNING"
          ? `WATCH: P99 downside DSCR (${p99Dscr.toFixed(2)}x) below ${minP99DscrX.toFixed(2)}x lender sizing bar.`
          : `PASS: P99 downside DSCR (${p99Dscr.toFixed(2)}x) sustains full debt service in P99 stress.`,
      refs: collectRefs("p99DscrX"),
    });
  }

  // ── Section 4: Multi-Project Tax-Equity Portfolio Schedule ──
  let schedTotalCapex: number | undefined;
  let schedTotalItc: number | undefined;
  let schedTotalTe: number | undefined;
  let schedTotalSpon: number | undefined;

  if (projects.length > 0) {
    const multiTbl = footings.length > 1;
    const tid = (tIdx: number) => (multiTbl ? `-T${tIdx + 1}` : "");
    const seenByTbl = new Map<number, Set<string>>();
    let sumCapex = 0, sumItc = 0, sumTe = 0, sumSpon = 0;
    let hasCapex = false, hasItc = false, hasTe = false, hasSpon = false;

    for (const p of projects) {
      if (p.projectCapex !== undefined) { sumCapex += p.projectCapex; hasCapex = true; }
      if (p.itcAmount !== undefined) { sumItc += p.itcAmount; hasItc = true; }
      if (p.teContribution !== undefined) { sumTe += p.teContribution; hasTe = true; }
      if (p.sponsorEquity !== undefined) { sumSpon += p.sponsorEquity; hasSpon = true; }

      const seen = seenByTbl.get(p.tableIdx) ?? new Set<string>();
      seenByTbl.set(p.tableIdx, seen);
      const normKey = p.projectName.toLowerCase();
      if (seen.has(normKey)) {
        addCheck({
          id: `TAXEQ-SCHED-DUP-${p.row}${tid(p.tableIdx)}`,
          kind: "TAXEQ_PROJECT_SCHEDULE",
          sheetName: p.refs.projectCapex?.sheet ?? primarySheet,
          category: "Tax-Equity Portfolio Schedule",
          title: `Duplicate Project Row — ${p.projectName}`,
          unit: "MONEY",
          currency,
          status: "WARNING",
          detail: `Project "${p.projectName}" appears more than once in the Tax-Equity Portfolio Schedule.`,
          refs: [p.refs.projectCapex, p.refs.teContribution].filter(Boolean) as TaxEquityCellRef[],
        });
      } else {
        seen.add(normKey);
      }

      if (p.projectCapex !== undefined && p.projectCapex <= 0) {
        addCheck({
          id: `TAXEQ-SCHED-NONPOS-CAPEX-${p.row}${tid(p.tableIdx)}`,
          kind: "TAXEQ_PROJECT_SCHEDULE",
          sheetName: p.refs.projectCapex?.sheet ?? primarySheet,
          category: "Tax-Equity Portfolio Schedule",
          title: `Non-Positive CapEx — ${p.projectName}`,
          expectedValue: 1,
          actualValue: p.projectCapex,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Project "${p.projectName}" reports non-positive CapEx (${formatTaxEqMoney(p.projectCapex, currency)}).`,
          refs: p.refs.projectCapex ? [p.refs.projectCapex] : [],
        });
      }
      if (p.itcAmount !== undefined && p.itcAmount < 0) {
        addCheck({
          id: `TAXEQ-SCHED-NEG-ITC-${p.row}${tid(p.tableIdx)}`,
          kind: "TAXEQ_PROJECT_SCHEDULE",
          sheetName: p.refs.itcAmount?.sheet ?? primarySheet,
          category: "Tax-Equity Portfolio Schedule",
          title: `Negative ITC Amount — ${p.projectName}`,
          expectedValue: 0,
          actualValue: p.itcAmount,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Project "${p.projectName}" reports negative ITC (${formatTaxEqMoney(p.itcAmount, currency)}).`,
          refs: p.refs.itcAmount ? [p.refs.itcAmount] : [],
        });
      }
      if (p.teContribution !== undefined && p.teContribution < 0) {
        addCheck({
          id: `TAXEQ-SCHED-NEG-TE-${p.row}${tid(p.tableIdx)}`,
          kind: "TAXEQ_PROJECT_SCHEDULE",
          sheetName: p.refs.teContribution?.sheet ?? primarySheet,
          category: "Tax-Equity Portfolio Schedule",
          title: `Negative TE Contribution — ${p.projectName}`,
          expectedValue: 0,
          actualValue: p.teContribution,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Project "${p.projectName}" reports negative TE Contribution (${formatTaxEqMoney(p.teContribution, currency)}).`,
          refs: p.refs.teContribution ? [p.refs.teContribution] : [],
        });
      }
      if (p.sponsorEquity !== undefined && p.sponsorEquity < 0) {
        addCheck({
          id: `TAXEQ-SCHED-NEG-SPON-${p.row}${tid(p.tableIdx)}`,
          kind: "TAXEQ_PROJECT_SCHEDULE",
          sheetName: p.refs.sponsorEquity?.sheet ?? primarySheet,
          category: "Tax-Equity Portfolio Schedule",
          title: `Negative Sponsor Equity — ${p.projectName}`,
          expectedValue: 0,
          actualValue: p.sponsorEquity,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Project "${p.projectName}" reports negative Sponsor Equity (${formatTaxEqMoney(p.sponsorEquity, currency)}).`,
          refs: p.refs.sponsorEquity ? [p.refs.sponsorEquity] : [],
        });
      }
      if (p.projectCapex !== undefined && p.projectCapex > 0 && p.teContribution !== undefined && p.sponsorEquity !== undefined) {
        const eqSum = p.teContribution + p.sponsorEquity;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, p.projectCapex * 0.005);
        if (eqSum > p.projectCapex + tol) {
          addCheck({
            id: `TAXEQ-SCHED-OVERFUND-${p.row}${tid(p.tableIdx)}`,
            kind: "TAXEQ_PROJECT_SCHEDULE",
            sheetName: p.refs.projectCapex?.sheet ?? primarySheet,
            category: "Tax-Equity Portfolio Schedule",
            title: `Equity Sources Exceed CapEx — ${p.projectName}`,
            expectedValue: p.projectCapex,
            actualValue: eqSum,
            variance: eqSum - p.projectCapex,
            unit: "MONEY",
            currency,
            status: "FAIL",
            detail: `TE (${formatTaxEqMoney(p.teContribution, currency)}) + Sponsor (${formatTaxEqMoney(p.sponsorEquity, currency)}) = ${formatTaxEqMoney(eqSum, currency)} exceeds Project CapEx (${formatTaxEqMoney(p.projectCapex, currency)}).`,
            refs: [p.refs.projectCapex, p.refs.teContribution, p.refs.sponsorEquity].filter(Boolean) as TaxEquityCellRef[],
          });
        }
      }
      if (p.projectCapex !== undefined && p.projectCapex > 0 && p.itcAmount !== undefined && p.itcAmount > p.projectCapex) {
        addCheck({
          id: `TAXEQ-SCHED-ITC-CAPEX-${p.row}${tid(p.tableIdx)}`,
          kind: "TAXEQ_PROJECT_SCHEDULE",
          sheetName: p.refs.itcAmount?.sheet ?? primarySheet,
          category: "Tax-Equity Portfolio Schedule",
          title: `ITC Exceeds Project CapEx — ${p.projectName}`,
          expectedValue: p.projectCapex,
          actualValue: p.itcAmount,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Project "${p.projectName}" reports ITC (${formatTaxEqMoney(p.itcAmount, currency)}) exceeding CapEx (${formatTaxEqMoney(p.projectCapex, currency)}).`,
          refs: [p.refs.itcAmount, p.refs.projectCapex].filter(Boolean) as TaxEquityCellRef[],
        });
      }
      if (p.capacityMw !== undefined && p.capacityMw < 0) {
        addCheck({
          id: `TAXEQ-SCHED-NEG-MW-${p.row}${tid(p.tableIdx)}`,
          kind: "TAXEQ_PROJECT_SCHEDULE",
          sheetName: p.refs.projectCapex?.sheet ?? primarySheet,
          category: "Tax-Equity Portfolio Schedule",
          title: `Negative Capacity (MW) — ${p.projectName}`,
          expectedValue: 0,
          actualValue: p.capacityMw,
          unit: "MWH",
          currency,
          status: "FAIL",
          detail: `Project "${p.projectName}" reports negative capacity (${p.capacityMw} MW).`,
          refs: p.refs.projectCapex ? [p.refs.projectCapex] : [],
        });
      }
      if (p.flipIrrPct !== undefined && p.flipIrrPct < 5.0) {
        addCheck({
          id: `TAXEQ-SCHED-FLIPIRR-${p.row}${tid(p.tableIdx)}`,
          kind: "TAXEQ_PROJECT_SCHEDULE",
          sheetName: p.refs.teContribution?.sheet ?? primarySheet,
          category: "Tax-Equity Portfolio Schedule",
          title: `Sub-Floor Project Flip IRR — ${p.projectName}`,
          expectedValue: 5.0,
          actualValue: p.flipIrrPct,
          unit: "PCT",
          currency,
          status: "FAIL",
          detail: `Project "${p.projectName}" reports Flip IRR (${p.flipIrrPct.toFixed(2)}%) below 5.0% institutional floor.`,
          refs: p.refs.teContribution ? [p.refs.teContribution] : [],
        });
      }
      if (p.flipYears !== undefined && (p.flipYears <= 0 || p.flipYears > 12.0)) {
        addCheck({
          id: `TAXEQ-SCHED-FLIPYRS-${p.row}${tid(p.tableIdx)}`,
          kind: "TAXEQ_PROJECT_SCHEDULE",
          sheetName: p.refs.teContribution?.sheet ?? primarySheet,
          category: "Tax-Equity Portfolio Schedule",
          title: `Out-of-Bounds Project Flip Horizon — ${p.projectName}`,
          expectedValue: 12.0,
          actualValue: p.flipYears,
          unit: "YRS",
          currency,
          status: "FAIL",
          detail: `Project "${p.projectName}" reports Flip Year (${p.flipYears} yrs) outside (0, 12.0] yrs.`,
          refs: p.refs.teContribution ? [p.refs.teContribution] : [],
        });
      }
    }

    if (hasCapex) schedTotalCapex = sumCapex;
    if (hasItc) schedTotalItc = sumItc;
    if (hasTe) schedTotalTe = sumTe;
    if (hasSpon) schedTotalSpon = sumSpon;

    for (const ft of footings) {
      const sub = projects.slice(ft.start, ft.end);
      const checkFoot = (label: string, code: string, ef: ExtractedField | undefined, getter: (p: TaxEquityProjectRow) => number | undefined) => {
        if (!ef) return;
        const vals = sub.map(getter).filter((v): v is number => v !== undefined);
        if (vals.length === 0) return;
        const sumVal = vals.reduce((a, b) => a + b, 0);
        const diff = ef.value - sumVal;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(sumVal) * 0.005);
        addCheck({
          id: `TAXEQ-SCHED-FOOT-${code}${tid(ft.tableIdx)}`,
          kind: "TAXEQ_PROJECT_SCHEDULE",
          sheetName: ft.sheet,
          category: "Tax-Equity Portfolio Schedule",
          title: `Portfolio Schedule Footing — ${label}`,
          expectedValue: sumVal,
          actualValue: ef.value,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Sum of ${label} (${formatTaxEqMoney(sumVal, currency)}) vs Total Row (${formatTaxEqMoney(ef.value, currency)}).`,
          refs: [ef.ref],
        });
      };
      checkFoot("Project CapEx", "CAPEX", ft.capex, (p) => p.projectCapex);
      checkFoot("ITC Amount", "ITC", ft.itc, (p) => p.itcAmount);
      checkFoot("TE Contribution", "TE", ft.teContrib, (p) => p.teContribution);
      checkFoot("Sponsor Equity", "SPON", ft.sponsorEq, (p) => p.sponsorEquity);
    }

    if (schedTotalCapex !== undefined && capex !== undefined) {
      const diff = capex - schedTotalCapex;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(capex) * 0.005);
      addCheck({
        id: "TAXEQ-SCHED-HEADLINE-CAPEX",
        kind: "TAXEQ_PROJECT_SCHEDULE",
        sheetName: getRef("totalProjectCapex")?.sheet ?? primarySheet,
        category: "Tax-Equity Portfolio Schedule",
        title: "Portfolio Schedule CapEx vs Headline Total Project CapEx",
        expectedValue: schedTotalCapex,
        actualValue: capex,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Schedule CapEx (${formatTaxEqMoney(schedTotalCapex, currency)}) vs Headline CapEx (${formatTaxEqMoney(capex, currency)}).`,
        refs: collectRefs("totalProjectCapex"),
      });
    }
    if (schedTotalTe !== undefined && teContrib !== undefined) {
      const diff = teContrib - schedTotalTe;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(teContrib) * 0.005);
      addCheck({
        id: "TAXEQ-SCHED-HEADLINE-TE",
        kind: "TAXEQ_PROJECT_SCHEDULE",
        sheetName: getRef("teContribution")?.sheet ?? primarySheet,
        category: "Tax-Equity Portfolio Schedule",
        title: "Portfolio Schedule TE Contribution vs Headline TE Contribution",
        expectedValue: schedTotalTe,
        actualValue: teContrib,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Schedule TE Contribution (${formatTaxEqMoney(schedTotalTe, currency)}) vs Headline TE Contribution (${formatTaxEqMoney(teContrib, currency)}).`,
        refs: collectRefs("teContribution"),
      });
    }
    if (schedTotalItc !== undefined && effItc !== undefined) {
      const diff = effItc - schedTotalItc;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(effItc) * 0.005);
      addCheck({
        id: "TAXEQ-SCHED-HEADLINE-ITC",
        kind: "TAXEQ_PROJECT_SCHEDULE",
        sheetName: getRef("totalItcAmount")?.sheet ?? primarySheet,
        category: "Tax-Equity Portfolio Schedule",
        title: "Portfolio Schedule ITC vs Headline Total ITC Amount",
        expectedValue: schedTotalItc,
        actualValue: effItc,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Schedule ITC (${formatTaxEqMoney(schedTotalItc, currency)}) vs Headline ITC (${formatTaxEqMoney(effItc, currency)}).`,
        refs: collectRefs("totalItcAmount"),
      });
    }
    if (schedTotalSpon !== undefined && sponEq !== undefined) {
      const diff = sponEq - schedTotalSpon;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(sponEq) * 0.005);
      addCheck({
        id: "TAXEQ-SCHED-HEADLINE-SPON",
        kind: "TAXEQ_PROJECT_SCHEDULE",
        sheetName: getRef("sponsorEquity")?.sheet ?? primarySheet,
        category: "Tax-Equity Portfolio Schedule",
        title: "Portfolio Schedule Sponsor Equity vs Headline Sponsor Equity",
        expectedValue: schedTotalSpon,
        actualValue: sponEq,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Schedule Sponsor Equity (${formatTaxEqMoney(schedTotalSpon, currency)}) vs Headline Sponsor Equity (${formatTaxEqMoney(sponEq, currency)}).`,
        refs: collectRefs("sponsorEquity"),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  if (checks.length === 0) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, projectCount: projects.length, taxEqScore: 0, taxEqGrade: "F" },
      checks: [],
      projects,
      warnings: ["Detected tax-equity labels but insufficient paired inputs to execute deterministic partnership flip proofs."],
    };
  }

  let score = 100 - failCount * 15 - warningCount * 5;
  const hasCritical = checks.some((c) => c.status === "FAIL");
  if (hasCritical && score > 55) score = 55;
  score = Math.max(0, Math.min(100, Math.round(score)));
  const taxEqGrade: TaxEquityFlipMetrics["taxEqGrade"] =
    score >= 95 ? "A+" : score >= 88 ? "A" : score >= 78 ? "B" : score >= 68 ? "C" : score >= 55 ? "D" : "F";
  const overallStatus: TaxEquityFlipAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  return {
    version: CROSSFOOT_VERSION,
    sourceName,
    sourceKind,
    evaluatedAtIso: new Date().toISOString(),
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency,
      tePreFlipTaxPct: tePre,
      sponsorPreFlipTaxPct: sponPre,
      tePostFlipTaxPct: tePost,
      sponsorPostFlipTaxPct: sponPost,
      tePreFlipCashPct: getVal("tePreFlipCashPct"),
      tePostFlipCashPct: getVal("tePostFlipCashPct"),
      targetFlipIrrPct: flipIrr,
      expectedFlipYears: flipYrs,
      totalProjectCapex: capex,
      eligibleItcBasis: itcBasis,
      itcRatePct: itcRate,
      totalItcAmount: effItc,
      macrsDepreciableBasis: macrsBasis,
      annualGenerationMwh: genMwh,
      ptcRatePerMwh: ptcRate,
      annualPtcAmount: annPtc,
      teContribution: teContrib,
      teContributionPerCreditX: effTePerCredit,
      sponsorEquity: sponEq,
      sponsorEquitySharePct: effSponShare,
      backLeverageDebt: backLevDebt,
      hlbvBegCapital: hlbvBeg,
      hlbvTaxAlloc: hlbvTax,
      hlbvCashDist: hlbvDist,
      hlbvEndCapital: hlbvEnd,
      droCapAmount: droAmt,
      droCapPct: effDroPct,
      sponsorDistributableCf: sponCf,
      backLeverageDebtService: blDs,
      backLeverageDscrX: effBlDscr,
      p99DscrX: p99Dscr,
      projectCount: projects.length,
      scheduleTotalCapex: schedTotalCapex,
      scheduleTotalItc: schedTotalItc,
      scheduleTotalTeContribution: schedTotalTe,
      scheduleTotalSponsorEquity: schedTotalSpon,
      taxEqScore: score,
      taxEqGrade,
    },
    checks,
    projects,
    warnings,
  };
}

function escMdInline(s: string): string {
  return s
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
    .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\r?\n/g, " ")
    .replace(/([\\|`*_\[\]<>])/g, "\\$1");
}

function escMdCodeSpan(s: string): string {
  const clean = s
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
    .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/[\r\n`]+/g, " ");
  return `\`${clean}\``;
}

export function renderTaxEquityFlipMarkdown(
  report: TaxEquityFlipAuditReport,
  engagement?: { clientName?: string; engagementPeriod?: string; periodLabel?: string; preparedBy?: string; reviewer?: string },
): string {
  const m = report.metrics;
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fx = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");
  const periodStr = engagement?.engagementPeriod ?? engagement?.periodLabel;
  const lines: string[] = [
    `# Crossfoot Institutional Renewable Energy & Tax-Equity Partnership Flip Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${report.version} (Enterprise Super-Engine #44 · 1,790 Canonical Functions!)`,
    `- **Source:** ${escMdCodeSpan(report.sourceName)} (${report.sourceKind.toUpperCase()})`,
  ];
  if (engagement?.clientName) lines.push(`- **Sponsor / Tax-Equity Partnership:** ${escMdInline(engagement.clientName)}`);
  if (periodStr) lines.push(`- **Closing / Valuation Period:** ${escMdInline(periodStr)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMdInline(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMdInline(engagement.reviewer)}`);
  lines.push(
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.taxEqScore}/100 (${m.taxEqGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive IRS Rev. Proc. 2007-65 Flip, IRA ITC/PTC, HLBV & DSCR Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| Pre-Flip Tax Split (TE / Sponsor) · Post-Flip (TE / Sponsor) | ${fp(m.tePreFlipTaxPct)} / ${fp(m.sponsorPreFlipTaxPct)} · ${fp(m.tePostFlipTaxPct)} / ${fp(m.sponsorPostFlipTaxPct)} |`,
    `| Target Flip IRR / Expected Flip Year / Sponsor Equity Share | ${fp(m.targetFlipIrrPct)} / ${m.expectedFlipYears !== undefined ? `${m.expectedFlipYears.toFixed(1)} yrs` : "—"} / ${fp(m.sponsorEquitySharePct)} |`,
    `| Total Project CapEx / Eligible ITC Basis / ITC Rate / Total ITC | ${formatTaxEqMoney(m.totalProjectCapex, m.currency)} / ${formatTaxEqMoney(m.eligibleItcBasis, m.currency)} / ${fp(m.itcRatePct)} / ${formatTaxEqMoney(m.totalItcAmount, m.currency)} |`,
    `| TE Contribution / $/ITC Multiple / MACRS Basis / Back-Lev Debt | ${formatTaxEqMoney(m.teContribution, m.currency)} / ${fx(m.teContributionPerCreditX)} / ${formatTaxEqMoney(m.macrsDepreciableBasis, m.currency)} / ${formatTaxEqMoney(m.backLeverageDebt, m.currency)} |`,
    `| HLBV End Capital / DRO Cap % / Back-Lev DSCR / P99 DSCR | ${formatTaxEqMoney(m.hlbvEndCapital, m.currency)} / ${fp(m.droCapPct)} / ${fx(m.backLeverageDscrX)} / ${fx(m.p99DscrX)} |`,
    "",
  );
  if (report.projects.length > 0) {
    lines.push(
      "## Tax-Equity Portfolio Project Schedule",
      "",
      "| Project | Tech | MW | CapEx | ITC | TE Contrib | Sponsor Eq | Flip IRR | Flip Yr |",
      "|---|---|---:|---:|---:|---:|---:|---:|---:|",
      ...report.projects.map(
        (p) =>
          `| ${escMdInline(p.projectName)} | ${escMdInline(p.technology ?? "—")} | ${p.capacityMw !== undefined ? p.capacityMw.toFixed(0) : "—"} | ${formatTaxEqMoney(p.projectCapex, m.currency)} | ${formatTaxEqMoney(p.itcAmount, m.currency)} | ${formatTaxEqMoney(p.teContribution, m.currency)} | ${formatTaxEqMoney(p.sponsorEquity, m.currency)} | ${fp(p.flipIrrPct)} | ${p.flipYears !== undefined ? p.flipYears.toFixed(1) : "—"} |`,
      ),
      "",
    );
  }
  lines.push("## Deterministic Partnership Flip Audit Ledger", "", "| ID | Check | Status | Detail |", "|---|---|---|---|");
  for (const c of report.checks) {
    lines.push(`| ${escMdInline(c.id)} | ${escMdInline(c.title)} | **${c.status}** | ${escMdInline(c.detail)} |`);
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Scope Notes", ...report.warnings.map((w) => `- ${escMdInline(w)}`));
  }
  return lines.join("\n");
}
