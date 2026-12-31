/**
 * Crossfoot v14.6.0 — Enterprise Platform Super-Engine #24 (1,590 CANONICAL FUNCTIONS!):
 * Institutional Sovereign & Municipal Bond Credit, Debt Sustainability Analysis (DSA),
 * MADS / DSCR Coverage, GASB 68 Unfunded Pension Liability & Fiscal Primary Balance Engine
 *
 * Deterministic, zero-upload verification of Sovereign Debt Sustainability Packs (IMF/Maastricht),
 * Municipal Revenue & GO Bond Official Statements, ACFR/CAFR Fiscal Reports & GASB 68 Pension Schedules:
 *  1. Fiscal Balance, Primary Balance & General Fund Reserve Liquidity:
 *     Fiscal Balance = Total Revenues − Total Expenditures;
 *     Primary Balance = Fiscal Balance + Gross Interest Expense (Total Revenues − Non-Interest Expenditures);
 *     Fiscal Balance (% of GDP) & Primary Balance (% of GDP) — Maastricht Watch < -3.0% / FAIL < -6.0%;
 *     Unassigned General Fund Balance (% of Expenditures) — GFOA Floor Watch < 15% / CRITICAL FAIL < 5%
 *  2. IMF / Maastricht Debt Sustainability Analysis (DSA) & `r − g` Snowball Dynamics:
 *     Net Public Debt = Gross Public Debt − Unrestricted Cash / Liquid Reserves;
 *     Debt-to-GDP (%) = Gross Public Debt / Nominal GDP × 100 (Watch > maxDebtGdpPct [60%], FAIL > max + 30%);
 *     Debt-to-Revenue (%) = Gross Public Debt / Total Revenues × 100;
 *     Debt-Stabilizing Primary Balance (% of GDP) = [(r − g) / (1 + g)] × Debt-to-GDP;
 *     Snowball Trajectory Gate: r > g with Primary Balance < Debt-Stabilizing Primary Balance -> Watch / CRITICAL FAIL (>= 2% GDP gap!);
 *     Interest Burden (% of Revenues) = Interest Expense / Total Revenues × 100 (Watch > maxInterestRevPct [10%], CRITICAL FAIL > 20%);
 *     FX / External Debt Share (%) = External / FX Debt / Gross Public Debt × 100 (Watch > 40%, FAIL > 65%);
 *     Gross Financing Need (GFN) = max(0, −Fiscal Balance) + Maturing Principal (Watch > 15% GDP, FAIL > 25% GDP)
 *  3. Municipal Revenue Bond MADS / DSCR & DSRF Funding Gates:
 *     Net Pledged Revenues = Gross Pledged Revenues − O&M Operating Expenses;
 *     DSCR = Net Pledged Revenues / Annual Debt Service (Watch < minDscr [1.25×], CRITICAL FAIL < 1.00×!);
 *     MADS Coverage = Net Pledged Revenues / MADS (Watch < minMadsCov [1.20×], CRITICAL FAIL < 1.00×!);
 *     Debt Service Reserve Fund (DSRF) Balance >= DSRF Requirement (FAIL if underfunded!)
 *  4. GASB 68 / Moody's Unfunded Pension Liability (NPL / ANPL) & OPEB Fixed-Cost Burden:
 *     Net Pension Liability (NPL) = Total Pension Liability (TPL) − Fiduciary Net Position (Plan Assets);
 *     Pension Funded Ratio (%) = Plan Assets / TPL × 100 (Watch < minFundedPct [70%], CRITICAL FAIL < 50%!);
 *     Total Adjusted Debt = Gross Public Debt + Net Pension Liability + Unfunded OPEB Liability;
 *     Fixed-Cost Burden (%) = (Annual Debt Service + Pension Contribution + OPEB Contribution) / Total Revenues × 100 (Watch > 20%, FAIL > 30%)
 *  5. Multi-Series Bond / Debt Maturity Schedule (XLSX & PDF):
 *     Per-Series Par, Coupon, Annual Debt Service, DSCR Guards + Duplicate Series Guard +
 *     Book-to-Portfolio Gross Debt, Annual Debt Service & Weighted-Average Coupon Footings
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

export interface SovereignMuniCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type SovereignMuniCheckKind =
  | "MUNI_EVAL_ERROR"
  | "MUNI_FISCAL_DSA"
  | "MUNI_DSCR_MADS"
  | "MUNI_PENSION_BURDEN";

export interface SovereignMuniAuditCheck {
  id: string;
  kind: SovereignMuniCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULT";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: SovereignMuniCellRef[];
}

export interface SovereignMuniBondRow {
  seriesName: string;
  row: number;
  pledgeType?: string;
  parOutstanding?: number;
  couponPct?: number;
  maturityYear?: number;
  annualDebtService?: number;
  dscr?: number;
  refs?: Partial<
    Record<"parOutstanding" | "couponPct" | "maturityYear" | "annualDebtService" | "dscr", SovereignMuniCellRef>
  >;
}

export interface SovereignMuniMetrics {
  currency: string;
  // Macro & Fiscal Balance
  nominalGdp?: number;
  nominalGdpGrowthPct?: number;
  totalRevenues?: number;
  totalExpenditures?: number;
  nonInterestExpenditures?: number;
  interestExpense?: number;
  fiscalBalance?: number;
  fiscalBalancePctGdp?: number;
  primaryBalance?: number;
  primaryBalancePctGdp?: number;
  unassignedFundBalance?: number;
  unassignedFundBalancePct?: number;
  // Debt & IMF DSA
  grossPublicDebt?: number;
  unrestrictedReserves?: number;
  netPublicDebt?: number;
  debtToGdpPct?: number;
  debtToRevenuePct?: number;
  effectiveInterestRatePct?: number;
  debtStabilizingPrimaryPct?: number;
  interestBurdenPct?: number;
  fxExternalDebt?: number;
  fxDebtSharePct?: number;
  maturingPrincipal?: number;
  grossFinancingNeed?: number;
  gfnPctGdp?: number;
  // Revenue Bond MADS / DSCR / DSRF
  grossPledgedRevenues?: number;
  omOperatingExpenses?: number;
  netPledgedRevenues?: number;
  annualDebtService?: number;
  mads?: number;
  dscr?: number;
  madsCoverage?: number;
  dsrfBalance?: number;
  dsrfRequirement?: number;
  // GASB 68 Pension & OPEB
  totalPensionLiability?: number;
  pensionPlanAssets?: number;
  netPensionLiability?: number;
  pensionFundedRatioPct?: number;
  unfundedOpebLiability?: number;
  totalAdjustedDebt?: number;
  pensionContribution?: number;
  opebContribution?: number;
  fixedCostBurdenPct?: number;
  // Score
  muniScore: number;
  muniGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface SovereignMuniAuditReport {
  version: string;
  evaluatedAtIso: string;
  sourceName: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: SovereignMuniMetrics;
  bondSchedule: SovereignMuniBondRow[];
  checks: SovereignMuniAuditCheck[];
  warnings: string[];
}

export interface SovereignMuniAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface SovereignMuniAuditOptions {
  /** Maximum Debt-to-GDP (%) before Maastricht Watch (default 60%; > max + 30% is FAIL!) */
  maxDebtGdpPct?: number;
  /** Minimum Revenue Bond DSCR (x) before Watch (default 1.25x; < 1.00x is CRITICAL FAIL!) */
  minDscr?: number;
  /** Minimum MADS Coverage Ratio (x) before Watch (default 1.20x; < 1.00x is CRITICAL FAIL!) */
  minMadsCov?: number;
  /** Minimum GASB 68 Pension Funded Ratio (%) before Watch (default 70%; < 50% is CRITICAL FAIL!) */
  minFundedPct?: number;
  /** Maximum Interest Expense / Total Revenues (%) before Watch (default 10%; > 20% is CRITICAL FAIL!) */
  maxInterestRevPct?: number;
  /** Optional explicit materiality threshold in currency units */
  materiality?: number;
  /** Optional ISO-4217 currency override */
  currency?: string;
}

interface ExtractedItem {
  value: number;
  rawValue: number;
  isPctFormat: boolean;
  ref: SovereignMuniCellRef;
  label: string;
  col: number;
  row: number;
  scale: number;
  currency?: string;
}

interface MuniFieldMap {
  nominalGdp?: ExtractedItem;
  nominalGdpGrowthPct?: ExtractedItem;
  totalRevenues?: ExtractedItem;
  totalExpenditures?: ExtractedItem;
  nonInterestExpenditures?: ExtractedItem;
  interestExpense?: ExtractedItem;
  fiscalBalance?: ExtractedItem;
  fiscalBalancePctGdp?: ExtractedItem;
  primaryBalance?: ExtractedItem;
  primaryBalancePctGdp?: ExtractedItem;
  unassignedFundBalance?: ExtractedItem;
  unassignedFundBalancePct?: ExtractedItem;
  grossPublicDebt?: ExtractedItem;
  unrestrictedReserves?: ExtractedItem;
  netPublicDebt?: ExtractedItem;
  debtToGdpPct?: ExtractedItem;
  debtToRevenuePct?: ExtractedItem;
  effectiveInterestRatePct?: ExtractedItem;
  debtStabilizingPrimaryPct?: ExtractedItem;
  interestBurdenPct?: ExtractedItem;
  fxExternalDebt?: ExtractedItem;
  fxDebtSharePct?: ExtractedItem;
  maturingPrincipal?: ExtractedItem;
  grossFinancingNeed?: ExtractedItem;
  gfnPctGdp?: ExtractedItem;
  grossPledgedRevenues?: ExtractedItem;
  omOperatingExpenses?: ExtractedItem;
  netPledgedRevenues?: ExtractedItem;
  annualDebtService?: ExtractedItem;
  mads?: ExtractedItem;
  dscr?: ExtractedItem;
  madsCoverage?: ExtractedItem;
  dsrfBalance?: ExtractedItem;
  dsrfRequirement?: ExtractedItem;
  totalPensionLiability?: ExtractedItem;
  pensionPlanAssets?: ExtractedItem;
  netPensionLiability?: ExtractedItem;
  pensionFundedRatioPct?: ExtractedItem;
  unfundedOpebLiability?: ExtractedItem;
  totalAdjustedDebt?: ExtractedItem;
  pensionContribution?: ExtractedItem;
  opebContribution?: ExtractedItem;
  fixedCostBurdenPct?: ExtractedItem;
}

const EXCEL_ERR_RE = /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|GETTING_DATA|ERROR!)$/i;

const MUNI_PCT_KEYS = new Set<keyof MuniFieldMap>([
  "nominalGdpGrowthPct",
  "fiscalBalancePctGdp",
  "primaryBalancePctGdp",
  "unassignedFundBalancePct",
  "debtToGdpPct",
  "debtToRevenuePct",
  "effectiveInterestRatePct",
  "debtStabilizingPrimaryPct",
  "interestBurdenPct",
  "fxDebtSharePct",
  "gfnPctGdp",
  "pensionFundedRatioPct",
  "fixedCostBurdenPct",
]);

const MUNI_LARGE_RATIO_PCT_KEYS = new Set<keyof MuniFieldMap>([
  "debtToGdpPct",
  "debtToRevenuePct",
  "pensionFundedRatioPct",
]);

const MUNI_BOUNDED_SHARE_PCT_KEYS = new Set<keyof MuniFieldMap>([
  "fxDebtSharePct",
]);

const MUNI_MULT_KEYS = new Set<keyof MuniFieldMap>(["dscr", "madsCoverage"]);

const MUNI_GOV_ONLY_ANCHOR_KEYS = new Set<keyof MuniFieldMap>([
  "nominalGdp",
  "grossPublicDebt",
  "netPublicDebt",
  "debtToGdpPct",
  "primaryBalance",
  "primaryBalancePctGdp",
  "fiscalBalance",
  "fiscalBalancePctGdp",
  "debtStabilizingPrimaryPct",
  "grossFinancingNeed",
  "grossPledgedRevenues",
  "netPledgedRevenues",
  "mads",
  "madsCoverage",
  "dsrfBalance",
  "dsrfRequirement",
  "unfundedOpebLiability",
  "unassignedFundBalance",
  "fixedCostBurdenPct",
  "fxExternalDebt",
]);

const MUNI_ANCHOR_KEYS = new Set<keyof MuniFieldMap>([
  ...MUNI_GOV_ONLY_ANCHOR_KEYS,
  "totalPensionLiability",
  "pensionPlanAssets",
  "netPensionLiability",
  "pensionFundedRatioPct",
]);

function isNonMoneyKey(k: keyof MuniFieldMap): boolean {
  return MUNI_PCT_KEYS.has(k) || MUNI_MULT_KEYS.has(k);
}

function normLabel(s: string): string {
  return s
    .replace(/[\u00A0\u200B-\u200F\uFEFF]/g, " ")
    .replace(/[–—−]/g, "-")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

function isIndexMarkerCell(raw: string): boolean {
  const t = raw.trim();
  if (!t) return true;
  if (/^(?:\(?\d{1,3}[.)]?|[A-Za-z][.)]|note\s*\d+|ref\.?\s*\d+|#)$/i.test(t)) return true;
  return false;
}

export function formatSovereignMuniMoney(val: number, currency = "USD"): string {
  if (!Number.isFinite(val)) return "—";
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  const symMap: Record<string, string> = {
    USD: "$",
    EUR: "€",
    GBP: "£",
    JPY: "¥",
    CNY: "CN¥",
    CHF: "CHF ",
    CAD: "C$",
    AUD: "A$",
    NZD: "NZ$",
    HKD: "HK$",
    SGD: "S$",
    INR: "₹",
    KRW: "₩",
    BRL: "R$",
    MXN: "MX$",
    TWD: "NT$",
    SEK: "SEK ",
    NOK: "NOK ",
    DKK: "DKK ",
    ZAR: "ZAR ",
    PLN: "PLN ",
    AED: "AED ",
    SAR: "SAR ",
  };
  const sym = symMap[currency.toUpperCase()] ?? `${currency.toUpperCase()} `;
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(2)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function detectCurrencyFromNumFmt(numFmt: string): string | undefined {
  if (!numFmt) return undefined;
  const cleaned = numFmt
    .replace(/\[([^\]]+)\]/g, (_m, inner: string) => {
      const m = /^\$([^-]+)/.exec(inner);
      if (m && m[1]) {
        const tok = m[1].trim();
        if (tok === "€" || /EUR/i.test(tok)) return " __EUR__ ";
        if (tok === "£" || /GBP/i.test(tok)) return " __GBP__ ";
        if (tok === "¥" || /JPY/i.test(tok)) return " __JPY__ ";
        if (/CNY/i.test(tok)) return " __CNY__ ";
        if (/CHF/i.test(tok)) return " __CHF__ ";
        if (/US\$|USD/i.test(tok)) return " __USD__ ";
        if (/CA\$|C\$|CAD/i.test(tok)) return " __CAD__ ";
        if (/AU\$|A\$|AUD/i.test(tok)) return " __AUD__ ";
        if (/NZ\$|NZD/i.test(tok)) return " __NZD__ ";
        if (/HK\$|HKD/i.test(tok)) return " __HKD__ ";
        if (/S\$|SGD/i.test(tok)) return " __SGD__ ";
        if (tok === "₹" || /INR/i.test(tok)) return " __INR__ ";
        if (tok === "₩" || /KRW/i.test(tok)) return " __KRW__ ";
        if (/R\$|BRL/i.test(tok)) return " __BRL__ ";
        if (/MX\$|MXN/i.test(tok)) return " __MXN__ ";
        if (/NT\$|TWD/i.test(tok)) return " __TWD__ ";
        if (/SEK/i.test(tok)) return " __SEK__ ";
        if (/NOK/i.test(tok)) return " __NOK__ ";
        if (/DKK/i.test(tok)) return " __DKK__ ";
        if (/ZAR/i.test(tok)) return " __ZAR__ ";
        if (/PLN/i.test(tok)) return " __PLN__ ";
        if (/AED/i.test(tok)) return " __AED__ ";
        if (/SAR/i.test(tok)) return " __SAR__ ";
        if (tok === "$") return " __USD__ ";
      }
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

function stripFxPairTokens(text: string): string {
  return text.replace(/\b(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|NOK|SEK|DKK|ZAR|PLN|AED|SAR)\s*\/\s*(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|NOK|SEK|DKK|ZAR|PLN|AED|SAR|CAPITA)\b/gi, " ");
}

function detectCurrencyFromText(text: string, stripPairs = false): string | undefined {
  if (!text) return undefined;
  const src = stripPairs ? stripFxPairTokens(text) : text;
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
const TRILLION_LABEL_RE = new RegExp(
  `\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|tn|t)\\s*\\)|\\(\\s*(?:in\\s+)?(?:trillions?|tn)\\s*\\)|\\bin\\s+(?:${CCY_TOK}\\s*)?(?:trillions?|tn)\\b`,
  "i",
);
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

function detectUnitScaleFromLabel(label: string): number | undefined {
  if (TRILLION_LABEL_RE.test(label)) return 1e12;
  if (BILLION_LABEL_RE.test(label)) return 1e9;
  if (MILLION_LABEL_RE.test(label)) return 1e6;
  if (THOUSAND_LABEL_RE.test(label)) return 1e3;
  if (EXACT_CCY_LABEL_RE.test(label) && !/\b(?:trillions?|billions?|millions?|thousands?|tn|bn|mm|mn|k)\b/i.test(label)) return 1;
  return undefined;
}

function detectSovereignBannerScale(text: string): number {
  const base = Number(detectScaleBanner(text));
  if (base > 1) return base;
  const trimmed = text.trim();
  if (!trimmed || trimmed.length > 120) return 1;
  // Prose guard: avoid narrative sentences like "debt of $2 billion in 2025"
  if (/\bof\s+(?:[$€£¥₹₩]|usd|eur|gbp|jpy|cad|aud|brl|mxn)?\s*\d/i.test(trimmed)) return 1;
  if (TRILLION_LABEL_RE.test(trimmed)) return 1e12;
  if (BILLION_LABEL_RE.test(trimmed)) return 1e9;
  if (MILLION_LABEL_RE.test(trimmed)) return 1e6;
  if (THOUSAND_LABEL_RE.test(trimmed)) return 1e3;
  return 1;
}

function normalizeSpacedWordSuffix(raw: string): { text: string; wordScale: number } {
  const strippedCcy = raw.trim().replace(/(?<![A-Za-z])(?:US|CA|AU|NZ|HK|MX|NT|C|A|S|R)\$/i, "$");
  const m = /^(.+?)\s+(trillions?|tn|billions?|bn|millions?|mn|thousands?)\s*$/i.exec(strippedCcy);
  if (!m) return { text: strippedCcy, wordScale: 1 };
  const u = m[2]!.toLowerCase();
  if (u.startsWith("t")) return { text: m[1]!.trim(), wordScale: 1e12 };
  if (u.startsWith("b")) return { text: m[1]!.trim(), wordScale: 1e9 };
  if (u.startsWith("m")) return { text: m[1]!.trim(), wordScale: 1e6 };
  return { text: m[1]!.trim(), wordScale: 1e3 };
}

function classifyMuniLabel(rawLabel: string): keyof MuniFieldMap | undefined {
  const s = normLabel(rawLabel);
  if (!s || s.length > 140) return undefined;

  const isPctHint = /(?:\(\s*%\s*\)|%|%\s*of\s*(?:gdp|revenues?|expenditures?|debt|budget)|\b(?:pct|percent|ratio|rate|share|burden|growth)\b)/i.test(s);
  const isMoneyHint =
    /(?:\(\s*(?:(?:us|ca|au|nz|hk|s|r|c|a)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|chf|jpy|hkd|sgd|sek|nok|dkk|zar|pln|aed|sar)?\s*(?:tn|t|bn|b|mm?|mn|k)?\s*\)|[$€£¥₹₩]|\b(?:dollars?|amount|trillions?|billions?|millions?|thousands?)\b)/i.test(
      s,
    );

  // 1. Macro & Fiscal Balance
  if (/\b(?:nominal\s*gdp\s*growth|gdp\s*growth(?:\s*rate)?|nominal\s*growth\s*rate)\b/.test(s)) {
    return "nominalGdpGrowthPct";
  }
  if (/\b(?:nominal\s*gdp|gross\s*domestic\s*product|state\s*gdp|gsp)\b/.test(s) && !isPctHint && !/\b(?:real\s*gdp|debt|deficit|surplus|balance|gfn|financing|growth)\b/.test(s)) {
    return "nominalGdp";
  }
  if (/\b(?:debt[\s-]*stabilizing\s*primary\s*balance|required\s*primary\s*balance|stabilizing\s*primary\s*surplus)\b/.test(s) && !isMoneyHint) {
    return "debtStabilizingPrimaryPct";
  }
  if (/\b(?:primary\s*(?:fiscal\s*)?(?:balance|surplus|deficit))\b/.test(s)) {
    return isPctHint && !isMoneyHint ? "primaryBalancePctGdp" : "primaryBalance";
  }
  if (/\b(?:overall\s*(?:fiscal\s*)?(?:balance|surplus|deficit)|fiscal\s*(?:balance|surplus|deficit)|budget\s*(?:balance|surplus|deficit)|general\s*fund\s*(?:surplus|deficit)|net\s*lending\s*\/\s*\(?borrowing\)?)\b/.test(s)) {
    return isPctHint && !isMoneyHint ? "fiscalBalancePctGdp" : "fiscalBalance";
  }
  if (/\b(?:unassigned\s*(?:general\s*)?fund\s*balance|available\s*general\s*fund\s*reserves?|unrestricted\s*general\s*fund\s*balance)\b/.test(s)) {
    return isPctHint && !isMoneyHint ? "unassignedFundBalancePct" : "unassignedFundBalance";
  }
  if (/\b(?:non[\s-]*interest\s*(?:expenditures?|spending|outlays?)|primary\s*(?:expenditures?|spending))\b/.test(s) && !isPctHint) {
    return "nonInterestExpenditures";
  }
  if (/\b(?:net\s*pledged\s*revenues?|net\s*revenues?\s*available\s*for\s*debt\s*service|net\s*operating\s*revenues?\s*pledged)\b/.test(s) && !isPctHint) {
    return "netPledgedRevenues";
  }
  if (/\b(?:gross\s*pledged\s*revenues?|pledged\s*(?:gross\s*)?revenues?|system\s*gross\s*revenues?)\b/.test(s) && !isPctHint && !/\bnet\b/.test(s)) {
    return "grossPledgedRevenues";
  }
  if (/\b(?:o&m\s*(?:operating\s*)?expenses?|operating\s*(?:&|and)\s*maintenance\s*expenses?|system\s*o&m\s*expenses?)\b/.test(s) && !isPctHint) {
    return "omOperatingExpenses";
  }
  if (/\b(?:total\s*(?:general\s*fund\s*|government\s*|fiscal\s*|tax\s*(?:&|and)\s*non[\s-]*tax\s*)?revenues?|general\s*(?:government|fund)\s*revenues?|total\s*tax\s*revenues?|tax\s*revenues?|own[\s-]*source\s*revenues?)\b/.test(s) && !isPctHint && !/\bpledged\b/.test(s)) {
    return "totalRevenues";
  }
  if (/\b(?:total\s*(?:general\s*fund\s*|government\s*|fiscal\s*)?(?:expenditures?|spending|outlays?)|general\s*(?:government|fund)\s*expenditures?)\b/.test(s) && !isPctHint) {
    return "totalExpenditures";
  }

  // 2. Debt & IMF DSA
  if (/\b(?:interest\s*burden|interest\s*(?:expense\s*)?(?:\/|as\s*a?\s*%|%\s*of)\s*revenues?|interest[\s-]*to[\s-]*revenues?)\b/.test(s) && !isMoneyHint) {
    return "interestBurdenPct";
  }
  if (/\b(?:effective\s*(?:nominal\s*)?interest\s*rate|average\s*(?:cost\s*of\s*debt|interest\s*rate)|implicit\s*interest\s*rate|weighted\s*average\s*coupon)\b/.test(s) && !isMoneyHint) {
    return "effectiveInterestRatePct";
  }
  if (/\b(?:gross\s*interest\s*expense|interest\s*expense|debt\s*interest\s*payments?|sovereign\s*interest\s*expense)\b/.test(s) && !isPctHint) {
    return "interestExpense";
  }
  if (/\b(?:debt[\s-]*to[\s-]*gdp(?:\s*ratio)?|gross\s*(?:public\s*)?debt\s*(?:\(\s*%\s*of\s*gdp\s*\)|%\s*of\s*gdp|\/\s*gdp))\b/.test(s) && !isMoneyHint) {
    return "debtToGdpPct";
  }
  if (/\b(?:debt[\s-]*to[\s-]*revenues?(?:\s*ratio)?|gross\s*(?:public\s*)?debt\s*(?:\(\s*%\s*of\s*revenues?\s*\)|%\s*of\s*revenues?|\/\s*revenues?))\b/.test(s) && !isMoneyHint) {
    return "debtToRevenuePct";
  }
  if (/\b(?:fx\s*debt\s*share|external\s*debt\s*(?:share|%\s*of\s*debt)|foreign\s*currency\s*debt\s*(?:share|%))\b/.test(s) && !isMoneyHint) {
    return "fxDebtSharePct";
  }
  if (/\b(?:fx[\s-]*denominated\s*debt|foreign\s*currency\s*(?:public\s*)?debt|external\s*(?:public\s*)?debt)\b/.test(s) && !isPctHint) {
    return "fxExternalDebt";
  }
  if (/\b(?:total\s*adjusted\s*debt|direct\s*\+\s*pension\s*(?:\+\s*opeb\s*)?debt|adjusted\s*direct\s*debt|total\s*long[\s-]*term\s*obligations?)\b/.test(s) && !isPctHint) {
    return "totalAdjustedDebt";
  }
  if (/\b(?:net\s*(?:public\s*|sovereign\s*|municipal\s*|general\s*government\s*|direct\s*)?debt)\b/.test(s) && !isPctHint && !/\boverlapping\b/.test(s)) {
    return "netPublicDebt";
  }
  if (/\b(?:gross\s*(?:public\s*|sovereign\s*|municipal\s*|general\s*government\s*)?debt|total\s*(?:direct\s*|public\s*|sovereign\s*|municipal\s*|bonded\s*)?debt(?:\s*outstanding)?|general\s*obligation\s*debt)\b/.test(s) && !isPctHint && !/\boverlapping\b/.test(s)) {
    return "grossPublicDebt";
  }
  if (/\b(?:unrestricted\s*(?:cash|liquid\s*reserves?|sovereign\s*reserves?)|liquid\s*(?:financial\s*)?assets?|treasury\s*cash\s*(?:balance|reserves?))\b/.test(s) && !isPctHint) {
    return "unrestrictedReserves";
  }
  if (/\b(?:maturing\s*(?:debt\s*)?principal|short[\s-]*term\s*(?:debt\s*)?maturities|principal\s*maturing\s*\(?(?:1[\s-]*yr|12m)\)?|rollover\s*principal)\b/.test(s) && !isPctHint) {
    return "maturingPrincipal";
  }
  if (/\b(?:gross\s*financing\s*needs?|gfn)\b/.test(s)) {
    return isPctHint && !isMoneyHint ? "gfnPctGdp" : "grossFinancingNeed";
  }

  // 3. Revenue Bond MADS / DSCR / DSRF
  if (/\b(?:mads\s*coverage(?:\s*ratio)?|maximum\s*annual\s*debt\s*service\s*coverage)\b/.test(s)) {
    return "madsCoverage";
  }
  if (/\b(?:maximum\s*annual\s*debt\s*service|max(?:imum)?\s*annual\s*debt\s*service|\bmads\b)\b/.test(s) && !isPctHint) {
    return "mads";
  }
  if (/\b(?:debt\s*service\s*coverage(?:\s*ratio)?|\bdscr\b|(?:senior|all[\s-]*in)\s*(?:lien\s*)?dscr)\b/.test(s) && !/\b(?:mads|junior|subordinate)\b/.test(s)) {
    return "dscr";
  }
  if (/\b(?:annual\s*debt\s*service|total\s*debt\s*service|senior\s*(?:lien\s*)?debt\s*service)\b/.test(s) && !isPctHint && !/\b(?:coverage|ratio|reserve|fund|max|maximum)\b/.test(s)) {
    return "annualDebtService";
  }
  if (/\b(?:dsrf\s*requirement|required\s*(?:debt\s*service\s*)?reserve(?:\s*fund)?|debt\s*service\s*reserve\s*(?:fund\s*)?requirement)\b/.test(s) && !isPctHint) {
    return "dsrfRequirement";
  }
  if (/\b(?:dsrf\s*(?:balance|funded)?|debt\s*service\s*reserve\s*(?:fund\s*)?(?:balance|funded)?)\b/.test(s) && !isPctHint && !/\brequirement\b/.test(s)) {
    return "dsrfBalance";
  }

  // 4. GASB 68 Pension & OPEB (RT136-03: Classify Unfunded/UAAL/NPL/ANPL BEFORE Total Pension Liability / AAL!)
  if (/\b(?:pension\s*funded\s*ratio|plan\s*funded\s*ratio|gasb\s*68\s*funded\s*ratio|funded\s*status\s*\(%\)|funded\s*ratio)\b/.test(s) && !isMoneyHint) {
    return "pensionFundedRatioPct";
  }
  if (/\b(?:net\s*pension\s*liability|unfunded\s*(?:actuarial\s*(?:accrued\s*)?)?pension\s*liability|unfunded\s*actuarial\s*accrued\s*liability|adjusted\s*net\s*pension\s*liability|\bnpl\b|\banpl\b|\buaal\b)\b/.test(s) && !isPctHint) {
    return "netPensionLiability";
  }
  if (/\b(?:total\s*pension\s*liability|\btpl\b|actuarial\s*accrued\s*liability|\baal\b)\b/.test(s) && !isPctHint && !/\b(?:unfunded|net)\b/.test(s)) {
    return "totalPensionLiability";
  }
  if (/\b(?:fiduciary\s*net\s*position|pension\s*plan\s*(?:assets|fiduciary\s*net\s*position)|plan\s*(?:fiduciary\s*)?net\s*position|actuarial\s*value\s*of\s*assets)\b/.test(s) && !isPctHint) {
    return "pensionPlanAssets";
  }
  if (/\b(?:unfunded\s*opeb\s*liability|net\s*opeb\s*liability)\b/.test(s) && !isPctHint) {
    return "unfundedOpebLiability";
  }
  if (/\b(?:fixed[\s-]*cost\s*burden|fixed\s*costs?\s*(?:%|\/\s*revenues?|as\s*%\s*of\s*revenues?))\b/.test(s) && !isMoneyHint) {
    return "fixedCostBurdenPct";
  }
  if (/\b(?:annual\s*pension\s*contribution|actuarially\s*determined\s*(?:pension\s*)?contribution|\badc\b|pension\s*contribution)\b/.test(s) && !isPctHint) {
    return "pensionContribution";
  }
  if (/\b(?:annual\s*opeb\s*contribution|opeb\s*contribution|opeb\s*pay[\s-]*as[\s-]*you[\s-]*go)\b/.test(s) && !isPctHint) {
    return "opebContribution";
  }

  return undefined;
}

function isPureDeficitLabel(rowLabel: string): boolean {
  const s = normLabel(rowLabel);
  return /\bdeficit\b/.test(s) && !/\b(?:surplus|balance)\b|\//.test(s);
}

function normalizeUnformattedMuniPct(
  val: number,
  key: keyof MuniFieldMap,
  isPctExplicit: boolean,
  labelHasPctMarker: boolean,
): number {
  if (isPctExplicit) return val;
  // RT136-02: Never multiply small unformatted rates like 0.45% or -0.5% by 100 when label has (%)!
  // For bounded [0,1] share keys (fxDebtSharePct), decimal 0 < v <= 1.0 -> v * 100.
  if (MUNI_BOUNDED_SHARE_PCT_KEYS.has(key)) {
    return val > 0 && val <= 1.0 ? val * 100 : val;
  }
  // For large ratio keys (Debt/GDP, Debt/Rev, Pension Funded), if unformatted without (%) marker, scale <= 1.0; if with (%), leave raw and let reconciliation catch/normalize decimal-ratio entries!
  if (MUNI_LARGE_RATIO_PCT_KEYS.has(key)) {
    return !labelHasPctMarker && val > 0 && val <= 1.0 ? val * 100 : val;
  }
  return !labelHasPctMarker && Math.abs(val) > 0 && Math.abs(val) <= 0.5 ? val * 100 : val;
}

function parseMuniCellValue(
  cell: XlsxCellModel,
  key: keyof MuniFieldMap,
  sheetScale: number,
  rowLabel: string,
): { value: number; rawValue: number; isPctFormat: boolean; currency?: string } | undefined {
  const numFmt = cell.numFmt ?? "";
  const isPctFmt = /%/.test(numFmt) && !/["'][^"']*%[^"']*["']/.test(numFmt);
  const fmtCcy = detectCurrencyFromNumFmt(numFmt);
  const rawVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  const labelHasPctMarker = /\(\s*%\s*\)|%/.test(rowLabel);
  const isDeficit =
    (key === "fiscalBalance" || key === "fiscalBalancePctGdp" || key === "primaryBalance" || key === "primaryBalancePctGdp") &&
    isPureDeficitLabel(rowLabel);

  if (typeof rawVal === "number" && Number.isFinite(rawVal)) {
    if (MUNI_PCT_KEYS.has(key)) {
      let pctVal = isPctFmt ? rawVal * 100 : normalizeUnformattedMuniPct(rawVal, key, false, labelHasPctMarker);
      if (isDeficit && pctVal > 0) pctVal = -pctVal;
      return { value: pctVal, rawValue: rawVal, isPctFormat: isPctFmt, currency: fmtCcy };
    }
    if (isPctFmt) return undefined;
    if (MUNI_MULT_KEYS.has(key)) {
      return { value: rawVal, rawValue: rawVal, isPctFormat: false, currency: fmtCcy };
    }
    const labelScale = detectUnitScaleFromLabel(rowLabel);
    const scale = labelScale ?? sheetScale;
    let outVal = rawVal * scale;
    if (isDeficit && outVal > 0) outVal = -outVal;
    return { value: outVal, rawValue: rawVal, isPctFormat: false, currency: fmtCcy };
  }

  if (typeof rawVal === "string") {
    const t = rawVal.trim();
    if (!t || EXCEL_ERR_RE.test(t) || /^(?:—|–|-|n\/a|na|tbd|nr|none|nm)$/i.test(t)) return undefined;
    const isPctTxt = /%/.test(t);
    if (!MUNI_PCT_KEYS.has(key) && (isPctTxt || isPctFmt)) return undefined;
    const txtCcy = detectCurrencyFromText(t, true);
    const cleaned = MUNI_MULT_KEYS.has(key) ? t.replace(/[x×]\s*$/i, "").trim() : t;
    const { text: normT, wordScale } = normalizeSpacedWordSuffix(cleaned);
    const parsed = parseFinancialNumber(normT, { bannerScale: 1n, allowYearLikeNumber: false });
    if (!parsed) return undefined;
    const num = Number(parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(num)) return undefined;
    if (MUNI_PCT_KEYS.has(key)) {
      let val = normalizeUnformattedMuniPct(num, key, isPctTxt, labelHasPctMarker);
      if (isDeficit && val > 0) val = -val;
      return { value: val, rawValue: num, isPctFormat: isPctTxt, currency: txtCcy ?? fmtCcy };
    }
    if (MUNI_MULT_KEYS.has(key)) {
      return { value: num, rawValue: num, isPctFormat: false, currency: txtCcy ?? fmtCcy };
    }
    const hasInlineUnit = parsed.scaleMultiplier > 1n || wordScale > 1;
    const labelScale = detectUnitScaleFromLabel(rowLabel);
    const scale = hasInlineUnit ? wordScale : (labelScale ?? sheetScale);
    let outVal = num * scale;
    if (isDeficit && outVal > 0) outVal = -outVal;
    return { value: outVal, rawValue: num, isPctFormat: false, currency: txtCcy ?? fmtCcy };
  }
  return undefined;
}

function parseGenericBondCell(
  cell: XlsxCellModel,
  kind: "MONEY" | "PCT" | "YEAR" | "MULT",
  sheetScale: number,
  colHeaderScale?: number,
): { value: number; currency?: string } | undefined {
  const numFmt = cell.numFmt ?? "";
  const isPctFmt = /%/.test(numFmt) && !/["'][^"']*%[^"']*["']/.test(numFmt);
  const fmtCcy = detectCurrencyFromNumFmt(numFmt);
  const rawVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;

  if (typeof rawVal === "number" && Number.isFinite(rawVal)) {
    if (kind === "PCT") return { value: isPctFmt ? rawVal * 100 : Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 0.5 ? rawVal * 100 : rawVal, currency: fmtCcy };
    if (isPctFmt) return undefined;
    if (kind === "YEAR") return rawVal >= 1980 && rawVal <= 2150 ? { value: Math.round(rawVal) } : undefined;
    if (kind === "MULT") return { value: rawVal, currency: fmtCcy };
    return { value: rawVal * (colHeaderScale ?? sheetScale), currency: fmtCcy };
  }
  if (typeof rawVal === "string") {
    const t = rawVal.trim();
    if (!t || EXCEL_ERR_RE.test(t) || /^(?:—|–|-|n\/a|na|tbd|nr|none|nm)$/i.test(t)) return undefined;
    const isPctTxt = /%/.test(t);
    if (kind !== "PCT" && (isPctTxt || isPctFmt)) return undefined;
    if (kind === "YEAR") {
      const ym = /\b(19\d{2}|20\d{2}|21\d{2})\b/.exec(t);
      return ym ? { value: Number(ym[1]) } : undefined;
    }
    const txtCcy = detectCurrencyFromText(t, true);
    const cleaned = kind === "MULT" ? t.replace(/[x×]\s*$/i, "").trim() : t;
    const { text: normT, wordScale } = normalizeSpacedWordSuffix(cleaned);
    const parsed = parseFinancialNumber(normT, { bannerScale: 1n, allowYearLikeNumber: false });
    if (!parsed) return undefined;
    const num = Number(parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(num)) return undefined;
    if (kind === "PCT") return { value: isPctTxt ? num : Math.abs(num) > 0 && Math.abs(num) <= 0.5 ? num * 100 : num, currency: txtCcy ?? fmtCcy };
    if (kind === "MULT") return { value: num, currency: txtCcy ?? fmtCcy };
    const hasInline = parsed.scaleMultiplier > 1n || wordScale > 1;
    return { value: num * (hasInline ? wordScale : (colHeaderScale ?? sheetScale)), currency: txtCcy ?? fmtCcy };
  }
  return undefined;
}

const EXPLICIT_MUNI_SHEET_RE =
  /(?:^|[\s_-])(?:sovereign|municipal|muni|dsa|debt[\s_-]*sustainability|fiscal[\s_-]*(?:balance|dsa|credit)|acfr|cafr|gasb[\s_-]*68|mads|go[\s_-]*bonds?|rev[\s_-]*bonds?|public[\s_-]*debt)(?:$|[\s_-])/i;

function sheetLooksLikeSovereignMuni(sheet: XlsxSheetModel): boolean {
  if (EXPLICIT_MUNI_SHEET_RE.test(sheet.name)) return true;
  let govHits = 0;
  let pensionHits = 0;
  let corpHits = 0;
  for (const c of sheet.cells.values()) {
    const v = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
    if (typeof v === "string") {
      const s = v.toLowerCase();
      if (/\b(?:asc\s*715|ias\s*19|projected\s*benefit\s*obligation|\bpbo\b|manufacturing\s*corp|inc\.|corp\.|llc\b)\b/.test(s)) {
        corpHits++;
      }
      if (/\b(?:nominal\s*gdp|debt[\s-]*to[\s-]*gdp|primary\s*(?:fiscal\s*)?balance|gross\s*public\s*debt|gross\s*financing\s*need|pledged\s*revenues?|maximum\s*annual\s*debt\s*service|\bmads\b|\bdsrf\b|unfunded\s*opeb|unassigned\s*(?:general\s*)?fund\s*balance|gasb\s*68|acfr|cafr|general\s*obligation|municipality|sovereign|commonwealth)\b/.test(s)) {
        govHits++;
      }
      if (/\b(?:net\s*pension\s*liability|total\s*pension\s*liability|fiduciary\s*net\s*position|\buaal\b|\banpl\b)\b/.test(s)) {
        pensionHits++;
      }
    }
  }
  if (govHits >= 2) return true;
  if (govHits >= 1 && pensionHits >= 1 && corpHits === 0) return true;
  return false;
}

function isSummaryTotalRowLabel(label: string): boolean {
  const s = normLabel(label);
  if (!s) return false;
  // RT136-14: Exempt genuine bond series titles ("Total Revenue Bonds 2022", "Series 2021A GO") BEFORE matching total rows!
  if (/\b(?:series\s*[0-9a-z]|go\s*bonds?\b|revenue\s*bonds?\b|treasury\b|eurobond|sovereign\s*bonds?\b|water\s*rev|sewer\s*rev|toll\s*rev|airport\s*rev|transit\s*rev|school\s*dist|20\d{2}[a-z]?)\b/i.test(s)) {
    return false;
  }
  if (/^(?:sub[\s-]*totals?|totals?\s*(?:\(|:|$|for\b|of\b|all\b|debt|bonds?|series|par|go\b|revenue|pledged|general|obligations?|schedule|portfolio))/i.test(s)) {
    return true;
  }
  return (
    /^(?:(?:grand|portfolio|schedule|sub)[\s-]*)?totals?(?:\s*\([^)]*\))?\s*:?$/i.test(s) ||
    /^(?:weighted\s*average|summary)\s*:?$/i.test(s)
  );
}

interface SheetExtractionResult {
  fields: MuniFieldMap;
  fieldCount: number;
  anchorCount: number;
  bondSchedule: SovereignMuniBondRow[];
  evalErrors: Array<{ sheet: string; address: string; code: string }>;
  currencyVotes: Map<string, number>;
  scale: number;
  sheetName: string;
  warnings: string[];
  duplicateSeries: Array<{ name: string; ref?: SovereignMuniCellRef }>;
  explicitSheetName: boolean;
}

function extractFromXlsxSheet(sheet: XlsxSheetModel): SheetExtractionResult {
  const fields: MuniFieldMap = {};
  const bondSchedule: SovereignMuniBondRow[] = [];
  const evalErrors: Array<{ sheet: string; address: string; code: string }> = [];
  const currencyVotes = new Map<string, number>();
  const sheetWarnings: string[] = [];
  const duplicateSeries: Array<{ name: string; ref?: SovereignMuniCellRef }> = [];
  const explicitSheetName = EXPLICIT_MUNI_SHEET_RE.test(sheet.name);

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
      const sc = detectSovereignBannerScale(v);
      if (sheetScale === 1 && sc > 1) sheetScale = sc;
      const ccy = detectCurrencyFromText(v, true);
      if (ccy) {
        const isScaleLine = sc > 1 || TRILLION_LABEL_RE.test(v) || BILLION_LABEL_RE.test(v) || MILLION_LABEL_RE.test(v) || THOUSAND_LABEL_RE.test(v) || EXACT_CCY_LABEL_RE.test(v);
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

  const preCellVotes = new Map<string, number>();
  for (const cell of sheet.cells.values()) {
    const fmtCcy = cell.numFmt ? detectCurrencyFromNumFmt(cell.numFmt) : undefined;
    if (fmtCcy) preCellVotes.set(fmtCcy, (preCellVotes.get(fmtCcy) ?? 0) + 1);
    else {
      const rv = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof rv === "string" && /\d/.test(rv)) {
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

  // Scored candidate bond-series schedule table detection
  interface BondColMap {
    headerRow: number;
    labelCol: number;
    hasExplicitLabel: boolean;
    score: number;
    pledgeCol?: number;
    parCol?: number;
    parScale?: number;
    couponCol?: number;
    matCol?: number;
    dsCol?: number;
    dsScale?: number;
    dscrCol?: number;
  }

  const candidateTables: BondColMap[] = [];
  for (let r = 1; r <= maxRow; r++) {
    const rowCells = byRow.get(r);
    if (!rowCells || rowCells.length < 4) continue;
    let labelCol: number | undefined;
    let hasExplicitLabel = false;
    let pledgeCol: number | undefined;
    let parCol: number | undefined;
    let parScale: number | undefined;
    let couponCol: number | undefined;
    let matCol: number | undefined;
    let dsCol: number | undefined;
    let dsScale: number | undefined;
    let dscrCol: number | undefined;

    for (const c of rowCells) {
      const v = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
      if (typeof v !== "string") continue;
      const h = normLabel(v);
      if (!h) continue;
      if (/\b(?:bond\s*series|series(?:\s*name)?|issue(?:\s*name)?|tranche|obligation|instrument|security)\b/.test(h) && labelCol === undefined) {
        labelCol = c.col;
        hasExplicitLabel = true;
      } else if (/\b(?:pledge|lien|security\s*type|tax\s*status|type)\b/.test(h) && pledgeCol === undefined) {
        pledgeCol = c.col;
      } else if (/\b(?:par(?:\s*outstanding|\s*amount)?|principal(?:\s*outstanding)?|outstanding(?:\s*balance)?)\b/.test(h) && parCol === undefined) {
        parCol = c.col;
        parScale = detectUnitScaleFromLabel(v);
      } else if (/\b(?:coupon|interest\s*rate|rate\s*\(%\))\b/.test(h) && couponCol === undefined) {
        couponCol = c.col;
      } else if (/\b(?:maturity(?:\s*year)?|final\s*maturity|due\s*year)\b/.test(h) && matCol === undefined) {
        matCol = c.col;
      } else if (/\b(?:annual\s*debt\s*service|debt\s*service(?!\s*coverage))\b/.test(h) && dsCol === undefined) {
        dsCol = c.col;
        dsScale = detectUnitScaleFromLabel(v);
      } else if (/\b(?:dscr|debt\s*service\s*coverage|coverage(?:\s*ratio)?)\b/.test(h) && dscrCol === undefined) {
        dscrCol = c.col;
      }
    }

    const metricCols = [parCol, couponCol, matCol, dsCol, dscrCol].filter((x) => x !== undefined).length;
    if (parCol !== undefined && metricCols >= 3) {
      const score = metricCols * 4 + (hasExplicitLabel ? 25 : 0) + (pledgeCol !== undefined ? 10 : 0) + (dsCol !== undefined ? 10 : 0);
      candidateTables.push({
        headerRow: r,
        labelCol: labelCol ?? rowCells[0]!.col,
        hasExplicitLabel,
        score,
        pledgeCol,
        parCol,
        parScale,
        couponCol,
        matCol,
        dsCol,
        dsScale,
        dscrCol,
      });
    }
  }
  candidateTables.sort((a, b) => b.score - a.score);
  const bondTable = candidateTables[0];

  const bondRowNumbers = new Set<number>();
  if (bondTable) {
    bondRowNumbers.add(bondTable.headerRow);
    const seenSeries = new Set<string>();
    const firstDataCol = Math.min(
      ...[bondTable.pledgeCol, bondTable.parCol, bondTable.couponCol, bondTable.matCol, bondTable.dsCol, bondTable.dscrCol].filter(
        (x): x is number => x !== undefined,
      ),
    );
    let blankStreak = 0;

    for (let r = bondTable.headerRow + 1; r <= maxRow; r++) {
      const rowCells = byRow.get(r);
      if (!rowCells || rowCells.length === 0) {
        if (bondSchedule.length > 0) {
          blankStreak++;
          if (blankStreak > 1) break;
        }
        continue;
      }
      const byCol = new Map<number, XlsxCellModel>();
      for (const c of rowCells) byCol.set(c.col, c);

      let labelCell = byCol.get(bondTable.labelCol);
      let labelText =
        labelCell && typeof (labelCell.evaluatedValue ?? labelCell.cachedValue) === "string"
          ? String(labelCell.evaluatedValue ?? labelCell.cachedValue).trim()
          : "";
      if (isIndexMarkerCell(labelText)) {
        const alt = rowCells.find(
          (c) => c.col > bondTable.labelCol && c.col < firstDataCol && typeof (c.evaluatedValue ?? c.cachedValue) === "string",
        );
        if (alt) {
          labelCell = alt;
          labelText = String(alt.evaluatedValue ?? alt.cachedValue).trim();
        }
      }
      if (!labelText) {
        if (bondSchedule.length > 0) {
          blankStreak++;
          if (blankStreak > 1) break;
        }
        continue;
      }
      if (/^sub[\s-]*totals?\b|\bsub[\s-]*totals?\s*:?$/i.test(labelText)) continue;
      if (isSummaryTotalRowLabel(labelText)) break;
      blankStreak = 0;

      const rowObj: SovereignMuniBondRow = { seriesName: labelText, row: r, refs: {} };
      const mkRef = (c: XlsxCellModel): SovereignMuniCellRef => ({ sheet: sheet.name, address: c.address, label: labelText, sourceKind: "xlsx" });

      const acceptMoney = (c: XlsxCellModel, p: { value: number; currency?: string }): boolean => {
        if (p.currency) {
          if (!sheetDominantCcy) sheetDominantCcy = p.currency;
          else if (p.currency !== sheetDominantCcy) {
            sheetWarnings.push(`Ignored mixed-currency bond schedule cell ${sheet.name}!${c.address} (${p.currency} vs ${sheetDominantCcy}).`);
            return false;
          }
          currencyVotes.set(p.currency, (currencyVotes.get(p.currency) ?? 0) + 1);
        }
        return true;
      };

      if (bondTable.pledgeCol !== undefined) {
        const c = byCol.get(bondTable.pledgeCol);
        const tv = c ? (c.evaluatedValue ?? c.cachedValue) : undefined;
        if (typeof tv === "string" && tv.trim()) rowObj.pledgeType = tv.trim();
      }
      if (bondTable.parCol !== undefined) {
        const c = byCol.get(bondTable.parCol);
        if (c) {
          const p = parseGenericBondCell(c, "MONEY", sheetScale, bondTable.parScale);
          if (p && acceptMoney(c, p)) {
            rowObj.parOutstanding = p.value;
            rowObj.refs!.parOutstanding = mkRef(c);
          }
        }
      }
      if (bondTable.couponCol !== undefined) {
        const c = byCol.get(bondTable.couponCol);
        if (c) {
          const p = parseGenericBondCell(c, "PCT", sheetScale);
          if (p) {
            rowObj.couponPct = p.value;
            rowObj.refs!.couponPct = mkRef(c);
          }
        }
      }
      if (bondTable.matCol !== undefined) {
        const c = byCol.get(bondTable.matCol);
        if (c) {
          const p = parseGenericBondCell(c, "YEAR", sheetScale);
          if (p) {
            rowObj.maturityYear = p.value;
            rowObj.refs!.maturityYear = mkRef(c);
          }
        }
      }
      if (bondTable.dsCol !== undefined) {
        const c = byCol.get(bondTable.dsCol);
        if (c) {
          const p = parseGenericBondCell(c, "MONEY", sheetScale, bondTable.dsScale);
          if (p && acceptMoney(c, p)) {
            rowObj.annualDebtService = p.value;
            rowObj.refs!.annualDebtService = mkRef(c);
          }
        }
      }
      if (bondTable.dscrCol !== undefined) {
        const c = byCol.get(bondTable.dscrCol);
        if (c) {
          const p = parseGenericBondCell(c, "MULT", sheetScale);
          if (p) {
            rowObj.dscr = p.value;
            rowObj.refs!.dscr = mkRef(c);
          }
        }
      }

      const pop = [rowObj.parOutstanding, rowObj.couponPct, rowObj.maturityYear, rowObj.annualDebtService, rowObj.dscr].filter(
        (x) => x !== undefined,
      ).length;
      if (pop >= 2) {
        const nk = normLabel(labelText);
        if (seenSeries.has(nk)) {
          duplicateSeries.push({ name: labelText, ref: labelCell ? mkRef(labelCell) : undefined });
        } else {
          seenSeries.add(nk);
          bondSchedule.push(rowObj);
        }
        bondRowNumbers.add(r);
      } else if (bondSchedule.length > 0) {
        const hasAnyNum = rowCells.some((c) => typeof (c.evaluatedValue ?? c.cachedValue) === "number");
        if (!hasAnyNum && !classifyMuniLabel(labelText)) {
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
    if (bondRowNumbers.has(r)) continue;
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
    const key = classifyMuniLabel(labelText);
    if (!key || fields[key]) continue;

    for (const c of rowCells) {
      if (c.col <= labelCell.col) continue;
      const parsed = parseMuniCellValue(c, key, sheetScale, labelText);
      if (!parsed) continue;
      if (parsed.currency && !isNonMoneyKey(key)) {
        if (!sheetDominantCcy) sheetDominantCcy = parsed.currency;
        else if (parsed.currency !== sheetDominantCcy) {
          sheetWarnings.push(`Ignored mixed-currency cell ${sheet.name}!${c.address} (${parsed.currency} vs ${sheetDominantCcy}).`);
          continue;
        }
        currencyVotes.set(parsed.currency, (currencyVotes.get(parsed.currency) ?? 0) + 2);
      }
      fields[key] = {
        value: parsed.value,
        rawValue: parsed.rawValue,
        isPctFormat: parsed.isPctFormat,
        ref: { sheet: sheet.name, address: c.address, label: labelText, sourceKind: "xlsx" },
        label: labelText,
        col: c.col,
        row: r,
        scale: sheetScale,
        currency: parsed.currency,
      };
      break;
    }
  }

  const fieldKeys = Object.keys(fields) as Array<keyof MuniFieldMap>;
  const anchorCount = fieldKeys.filter((k) => MUNI_ANCHOR_KEYS.has(k)).length + (bondSchedule.length >= 2 ? 3 : 0);

  return {
    fields,
    fieldCount: fieldKeys.length,
    anchorCount,
    bondSchedule,
    evalErrors,
    currencyVotes,
    scale: sheetScale,
    sheetName: sheet.name,
    warnings: sheetWarnings,
    duplicateSeries,
    explicitSheetName,
  };
}

interface PdfExtractionSummary {
  fields: MuniFieldMap;
  fieldCount: number;
  anchorCount: number;
  bondSchedule: SovereignMuniBondRow[];
  currencyVotes: Map<string, number>;
  warnings: string[];
  duplicateSeries: Array<{ name: string; ref?: SovereignMuniCellRef }>;
}

function extractFromPdf(pdfDoc: PdfExtractionResult, overrideCurrency?: string): PdfExtractionSummary {
  const fields: MuniFieldMap = {};
  const bondSchedule: SovereignMuniBondRow[] = [];
  const currencyVotes = new Map<string, number>();
  const warnings: string[] = [];
  const duplicateSeries: Array<{ name: string; ref?: SovereignMuniCellRef }> = [];
  const seenSeries = new Set<string>();
  let primaryCcy: string | undefined = overrideCurrency?.toUpperCase();

  for (const tbl of pdfDoc.tables) {
    const tblScale = Number(tbl.bannerScale ?? 1n) > 1 ? Number(tbl.bannerScale) : detectSovereignBannerScale([tbl.title ?? "", tbl.bannerText ?? ""].join(" "));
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
    // RT136-16: Detect if headers[0] is the label column ("Bond Series", "Series", "Issue") when data cells start at colIndex 0!
    const firstHeaderIsLabel = hdrs.length > 0 && /\b(?:bond\s*series|series(?:\s*name)?|issue(?:\s*name)?|obligation|instrument|metric)\b/.test(hdrs[0]!);
    const minCellCol = tbl.rows.reduce((mn, rw) => rw.cells.reduce((m2, c) => Math.min(m2, c.colIndex), mn), Infinity);
    const hdrOffset = firstHeaderIsLabel && minCellCol === 0 && tbl.rows.some((rw) => rw.cells.length === hdrs.length - 1) ? 1 : 0;
    let parIdx = -1;
    let parColScale: number | undefined;
    let couponIdx = -1;
    let matIdx = -1;
    let dsIdx = -1;
    let dsColScale: number | undefined;
    let dscrIdx = -1;

    for (let i = hdrOffset; i < hdrs.length; i++) {
      const h = hdrs[i]!;
      const rawH = tbl.headers[i] ?? "";
      const cIdx = i - hdrOffset;
      if (/\b(?:par(?:\s*outstanding|\s*amount)?|principal(?:\s*outstanding)?|outstanding(?:\s*balance)?)\b/.test(h) && parIdx < 0) {
        parIdx = cIdx;
        parColScale = detectUnitScaleFromLabel(rawH);
      } else if (/\b(?:coupon|interest\s*rate|rate\s*\(%\))\b/.test(h) && couponIdx < 0) couponIdx = cIdx;
      else if (/\b(?:maturity(?:\s*year)?|final\s*maturity|due\s*year)\b/.test(h) && matIdx < 0) matIdx = cIdx;
      else if (/\b(?:annual\s*debt\s*service|debt\s*service(?!\s*coverage))\b/.test(h) && dsIdx < 0) {
        dsIdx = cIdx;
        dsColScale = detectUnitScaleFromLabel(rawH);
      } else if (/\b(?:dscr|debt\s*service\s*coverage|coverage(?:\s*ratio)?)\b/.test(h) && dscrIdx < 0) dscrIdx = cIdx;
    }

    const metricCols = [parIdx, couponIdx, matIdx, dsIdx, dscrIdx].filter((x) => x >= 0).length;
    const isPdfBondTable = parIdx >= 0 && metricCols >= 3;

    const parsePdfNum = (
      rawText: string,
      kind: "MONEY" | "PCT" | "YEAR" | "MULT",
      appliedScale?: bigint,
      colHdrScale?: number,
      isLargeRatio = false,
    ): number | undefined => {
      const t = rawText.trim();
      if (!t || /^(?:—|–|-|n\/a|na|nr|none|nm)$/i.test(t)) return undefined;
      const isPctTxt = /%/.test(t);
      if (kind !== "PCT" && isPctTxt) return undefined;
      if (kind === "YEAR") {
        const ym = /\b(19\d{2}|20\d{2}|21\d{2})\b/.exec(t);
        return ym ? Number(ym[1]) : undefined;
      }
      const cleaned = kind === "MULT" ? t.replace(/[x×]\s*$/i, "").trim() : t;
      const { text: normT, wordScale } = normalizeSpacedWordSuffix(cleaned);
      const parsed = parseFinancialNumber(normT, { bannerScale: 1n, allowYearLikeNumber: false });
      if (!parsed) return undefined;
      const num = Number(parsed.valueMicro) / 1_000_000;
      if (!Number.isFinite(num)) return undefined;
      if (kind === "PCT") {
        if (isPctTxt) return num;
        return isLargeRatio
          ? Math.abs(num) > 0 && Math.abs(num) <= 2.5
            ? num * 100
            : num
          : Math.abs(num) > 0 && Math.abs(num) <= 0.5
            ? num * 100
            : num;
      }
      if (kind === "MULT") return num;
      const hasInline = parsed.scaleMultiplier > 1n || wordScale > 1;
      const effSc = appliedScale !== undefined && appliedScale > 1n ? Number(appliedScale) : (colHdrScale ?? tblScale);
      return num * (hasInline ? wordScale : effSc);
    };

    for (let rIdx = 0; rIdx < tbl.rows.length; rIdx++) {
      const row = tbl.rows[rIdx]!;
      const label = row.label.trim();
      if (!label || isIndexMarkerCell(label)) continue;

      if (isPdfBondTable && !row.isSubtotal && !row.isTotal && !/^sub[\s-]*totals?\b|\bsub[\s-]*totals?\s*:?$/i.test(label) && !isSummaryTotalRowLabel(label)) {
        const mkRef = (colName: string): SovereignMuniCellRef => ({
          sheet: `PDF p.${tbl.page} (${colName})`,
          address: `R${rIdx + 1}`,
          label,
          sourceKind: "pdf",
        });
        const getCell = (idx: number) => (idx >= 0 ? row.cells.find((c) => c.colIndex === idx) : undefined);
        const checkCcy = (rawText: string): boolean => {
          const ccy = detectCurrencyFromText(rawText, true);
          if (!ccy) return true;
          if (!primaryCcy) {
            primaryCcy = ccy;
            currencyVotes.set(ccy, (currencyVotes.get(ccy) ?? 0) + 1);
            return true;
          }
          if (ccy !== primaryCcy) {
            warnings.push(`Ignored mixed-currency PDF bond cell for "${label}" (${ccy} vs primary ${primaryCcy}).`);
            return false;
          }
          currencyVotes.set(ccy, (currencyVotes.get(ccy) ?? 0) + 1);
          return true;
        };

        const br: SovereignMuniBondRow = { seriesName: label, row: rIdx + 1, refs: {} };
        const cPar = getCell(parIdx);
        if (cPar && checkCcy(cPar.rawText)) {
          const v = parsePdfNum(cPar.rawText, "MONEY", cPar.appliedScale, parColScale);
          if (v !== undefined) {
            br.parOutstanding = v;
            br.refs!.parOutstanding = mkRef("Par");
          }
        }
        const cCpn = getCell(couponIdx);
        if (cCpn) {
          const v = parsePdfNum(cCpn.rawText, "PCT");
          if (v !== undefined) {
            br.couponPct = v;
            br.refs!.couponPct = mkRef("Coupon");
          }
        }
        const cMat = getCell(matIdx);
        if (cMat) {
          const v = parsePdfNum(cMat.rawText, "YEAR");
          if (v !== undefined) {
            br.maturityYear = v;
            br.refs!.maturityYear = mkRef("Maturity");
          }
        }
        const cDs = getCell(dsIdx);
        if (cDs && checkCcy(cDs.rawText)) {
          const v = parsePdfNum(cDs.rawText, "MONEY", cDs.appliedScale, dsColScale);
          if (v !== undefined) {
            br.annualDebtService = v;
            br.refs!.annualDebtService = mkRef("Debt Service");
          }
        }
        const cDscr = getCell(dscrIdx);
        if (cDscr) {
          const v = parsePdfNum(cDscr.rawText, "MULT");
          if (v !== undefined) {
            br.dscr = v;
            br.refs!.dscr = mkRef("DSCR");
          }
        }

        const pop = [br.parOutstanding, br.couponPct, br.maturityYear, br.annualDebtService, br.dscr].filter((x) => x !== undefined).length;
        if (pop >= 2) {
          const nk = normLabel(label);
          if (seenSeries.has(nk)) {
            duplicateSeries.push({ name: label, ref: mkRef("Series") });
          } else {
            seenSeries.add(nk);
            bondSchedule.push(br);
          }
          continue;
        }
      }

      const key = classifyMuniLabel(label);
      if (!key || fields[key]) continue;
      for (const c of row.cells) {
        const rawText = c.rawText.trim();
        if (!rawText) continue;
        const cellCcy = detectCurrencyFromText(rawText, true);
        if (cellCcy && !isNonMoneyKey(key)) {
          if (!primaryCcy) primaryCcy = cellCcy;
          else if (cellCcy !== primaryCcy) {
            warnings.push(`Ignored PDF value for "${label}" in ${cellCcy} (primary currency ${primaryCcy}).`);
            break;
          }
          currencyVotes.set(cellCcy, (currencyVotes.get(cellCcy) ?? 0) + 2);
        }
        const kind = MUNI_PCT_KEYS.has(key) ? "PCT" : MUNI_MULT_KEYS.has(key) ? "MULT" : "MONEY";
        const labelScale = detectUnitScaleFromLabel(label);
        const appliedSc = labelScale ? BigInt(labelScale) : c.appliedScale;
        const val = parsePdfNum(rawText, kind, appliedSc, labelScale, MUNI_LARGE_RATIO_PCT_KEYS.has(key));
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

  const fieldKeys = Object.keys(fields) as Array<keyof MuniFieldMap>;
  const anchorCount = fieldKeys.filter((k) => MUNI_ANCHOR_KEYS.has(k)).length + (bondSchedule.length >= 2 ? 3 : 0);

  return {
    fields,
    fieldCount: fieldKeys.length,
    anchorCount,
    bondSchedule,
    currencyVotes,
    warnings,
    duplicateSeries,
  };
}

export function runSovereignMuniDsaAudit(
  input: SovereignMuniAuditInput,
  options?: SovereignMuniAuditOptions,
): SovereignMuniAuditReport {
  const evaluatedAtIso = new Date().toISOString();
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "sovereign_muni_model";

  const maxDebtGdpPct = options?.maxDebtGdpPct !== undefined && Number.isFinite(options.maxDebtGdpPct) ? options.maxDebtGdpPct : 60;
  const minDscr = options?.minDscr !== undefined && Number.isFinite(options.minDscr) ? options.minDscr : 1.25;
  const minMadsCov = options?.minMadsCov !== undefined && Number.isFinite(options.minMadsCov) ? options.minMadsCov : 1.2;
  const minFundedPct = options?.minFundedPct !== undefined && Number.isFinite(options.minFundedPct) ? options.minFundedPct : 70;
  const maxInterestRevPct = options?.maxInterestRevPct !== undefined && Number.isFinite(options.maxInterestRevPct) ? options.maxInterestRevPct : 10;

  const warnings: string[] = [];
  const checks: SovereignMuniAuditCheck[] = [];
  const mergedFields: MuniFieldMap = {};
  let bondSchedule: SovereignMuniBondRow[] = [];
  const allEvalErrors: Array<{ sheet: string; address: string; code: string }> = [];
  const duplicateSeries: Array<{ name: string; ref?: SovereignMuniCellRef }> = [];
  const currencyVotes = new Map<string, number>();
  let primarySheetName = "Sovereign_Muni_DSA";
  let totalAnchorCount = 0;

  if (input.xlsxModel && input.xlsxModel.sheets.length > 0) {
    const sheetResults: SheetExtractionResult[] = [];
    for (const sh of input.xlsxModel.sheets) {
      if (!sheetLooksLikeSovereignMuni(sh)) continue;
      const res = extractFromXlsxSheet(sh);
      const hasDomainEvidence = res.anchorCount > 0 || res.bondSchedule.length > 0;
      if (hasDomainEvidence || (res.explicitSheetName && res.fieldCount > 0)) {
        sheetResults.push(res);
      }
    }
    sheetResults.sort((a, b) => b.anchorCount + b.fieldCount + b.bondSchedule.length * 3 - (a.anchorCount + a.fieldCount + a.bondSchedule.length * 3));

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
      if (primarySheetName === "Sovereign_Muni_DSA") primarySheetName = sr.sheetName;
      for (const [c, v] of sr.currencyVotes.entries()) currencyVotes.set(c, (currencyVotes.get(c) ?? 0) + v);
      allEvalErrors.push(...sr.evalErrors);
      warnings.push(...sr.warnings);
      duplicateSeries.push(...sr.duplicateSeries);
      totalAnchorCount += sr.anchorCount;

      if (bondSchedule.length === 0 && sr.bondSchedule.length > 0) bondSchedule = sr.bondSchedule;
      for (const k of Object.keys(sr.fields) as Array<keyof MuniFieldMap>) {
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

  // Automatic PDF fallback when XLSX has no sovereign/muni data
  // RT136-04: Reset partial XLSX fragments before loading PDF so two different issuers/currencies NEVER silently merge!
  if (totalAnchorCount < 2 && bondSchedule.length < 2 && !(allEvalErrors.length > 0 && totalAnchorCount >= 1) && input.pdfDoc && input.pdfDoc.tables.length > 0) {
    const pdfRes = extractFromPdf(input.pdfDoc, options?.currency);
    for (const k of Object.keys(mergedFields) as Array<keyof MuniFieldMap>) delete mergedFields[k];
    currencyVotes.clear();
    allEvalErrors.length = 0;
    duplicateSeries.length = 0;
    warnings.length = 0;
    warnings.push(...pdfRes.warnings);
    duplicateSeries.push(...pdfRes.duplicateSeries);
    for (const k of Object.keys(pdfRes.fields) as Array<keyof MuniFieldMap>) mergedFields[k] = pdfRes.fields[k];
    bondSchedule = pdfRes.bondSchedule;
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

  if (totalAnchorCount < 2 && bondSchedule.length < 2 && !(allEvalErrors.length > 0 && totalAnchorCount >= 1)) {
    return {
      version: CROSSFOOT_VERSION,
      evaluatedAtIso,
      sourceName,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, muniScore: 0, muniGrade: "F" },
      bondSchedule: [],
      checks: [],
      warnings: [
        ...warnings,
        "No Institutional Sovereign Debt Sustainability (DSA), Municipal Revenue/GO Bond DSCR/MADS, or GASB 68 Pension Liability schedule detected.",
      ],
    };
  }

  const scaleRef = Math.max(
    Math.abs(mergedFields.nominalGdp?.value ?? 0),
    Math.abs(mergedFields.grossPublicDebt?.value ?? 0),
    Math.abs(mergedFields.totalRevenues?.value ?? 0),
    Math.abs(mergedFields.totalPensionLiability?.value ?? 0),
    bondSchedule.reduce((s, r) => s + Math.abs(r.parOutstanding ?? 0), 0),
  );
  const moneyTol =
    options?.materiality !== undefined
      ? Math.max(0, options.materiality)
      : scaleRef >= 1e11
        ? 5_000_000
        : scaleRef >= 1e9
          ? 500_000
          : scaleRef >= 1e7
            ? 25_000
            : scaleRef >= 1e5
              ? 500
              : 1;
  const pctTol = 0.15;
  const multTol = 0.02;

  let checkSeq = 1;
  const pushCheck = (c: Omit<SovereignMuniAuditCheck, "id" | "severity" | "currency"> & { currency?: string }) => {
    const id = `MUNI-${String(checkSeq++).padStart(2, "0")}`;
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
      kind: "MUNI_EVAL_ERROR",
      sheetName: err.sheet,
      category: "Formula Integrity Gate",
      title: `Live Formula Error at ${err.sheet}!${err.address}`,
      unit: "MULT",
      status: "FAIL",
      detail: `Cell ${err.sheet}!${err.address} evaluated to ${err.code}. Sovereign DSA, MADS coverage, and GASB 68 pension metrics cannot be certified with live formula errors.`,
      refs: [{ sheet: err.sheet, address: err.address, sourceKind: "xlsx" }],
    });
  }
  if (allEvalErrors.length > maxErrChecks) {
    warnings.push(`Formula Integrity Gate truncated at ${maxErrChecks} checks (${allEvalErrors.length - maxErrChecks} additional formula errors detected).`);
  }

  if (duplicateSeries.length > 0) {
    criticalBreach = true;
    const dupRefs = duplicateSeries.map((d) => d.ref).filter((r): r is SovereignMuniCellRef => Boolean(r));
    pushCheck({
      kind: "MUNI_DSCR_MADS",
      sheetName: dupRefs[0]?.sheet ?? primarySheetName,
      category: "Bond Schedule Integrity",
      title: "Duplicate Bond Series Row Guard",
      unit: "MULT",
      status: "FAIL",
      detail: `Duplicate bond series rows detected (${Array.from(new Set(duplicateSeries.map((d) => d.name))).join(", ")}), excluded from totals to prevent double-counted debt.`,
      refs: dupRefs,
    });
  }

  const f = mergedFields;

  // RT136-02 helper: Normalize unformatted decimal ratios (e.g. Japan Debt/GDP `2.6` vs `260%`) when reconciled against computed ratio
  const alignUnformattedPct = (item: ExtractedItem, compPct: number, label: string): number => {
    if (!item.isPctFormat && Number.isFinite(compPct) && Math.abs(item.value - compPct) > pctTol) {
      const scaled100 = item.rawValue * 100;
      if (Math.abs(scaled100 - compPct) <= pctTol) {
        warnings.push(`Normalized unformatted decimal ratio for "${label}" (${item.rawValue} -> ${scaled100.toFixed(2)}%) to match computed ratio.`);
        return scaled100;
      }
    }
    return item.value;
  };

  // Non-negativity domain guards (RT136-09 + RT136-10)
  const nonNegMoney: Array<[keyof MuniFieldMap, string]> = [
    ["nominalGdp", "Nominal GDP"],
    ["totalRevenues", "Total Revenues"],
    ["totalExpenditures", "Total Expenditures"],
    ["nonInterestExpenditures", "Non-Interest Expenditures"],
    ["interestExpense", "Interest Expense"],
    ["grossPublicDebt", "Gross Public Debt"],
    ["unrestrictedReserves", "Unrestricted Liquid Reserves"],
    ["fxExternalDebt", "FX / External Debt"],
    ["maturingPrincipal", "Maturing Debt Principal"],
    ["grossPledgedRevenues", "Gross Pledged Revenues"],
    ["omOperatingExpenses", "O&M Operating Expenses"],
    ["annualDebtService", "Annual Debt Service"],
    ["mads", "Maximum Annual Debt Service (MADS)"],
    ["dsrfBalance", "DSRF Balance"],
    ["dsrfRequirement", "DSRF Requirement"],
    ["totalPensionLiability", "Total Pension Liability (TPL)"],
    ["pensionPlanAssets", "Pension Fiduciary Net Position"],
    ["unfundedOpebLiability", "Unfunded OPEB Liability"],
    ["pensionContribution", "Annual Pension Contribution"],
    ["opebContribution", "Annual OPEB Contribution"],
  ];
  for (const [k, label] of nonNegMoney) {
    const item = f[k];
    if (item && item.value < -1e-6) {
      if (
        k === "grossPublicDebt" ||
        k === "nominalGdp" ||
        k === "mads" ||
        k === "totalPensionLiability" ||
        k === "totalRevenues" ||
        k === "annualDebtService" ||
        k === "dsrfBalance" ||
        k === "dsrfRequirement" ||
        k === "interestExpense"
      ) {
        criticalBreach = true;
      }
      pushCheck({
        kind: k.includes("Pension") || k.includes("Opeb") || k.includes("opeb") ? "MUNI_PENSION_BURDEN" : k.includes("dsrf") || k === "mads" || k === "annualDebtService" || k.includes("Pledged") || k.includes("omOperating") ? "MUNI_DSCR_MADS" : "MUNI_FISCAL_DSA",
        sheetName: item.ref.sheet,
        category: "Domain Integrity Guard",
        title: `Non-Negative ${label} Guard`,
        expectedValue: 0,
        actualValue: item.value,
        variance: item.value,
        unit: "MONEY",
        status: "FAIL",
        detail: `${label} is negative (${formatSovereignMuniMoney(item.value, currency)}).`,
        refs: [item.ref],
      });
    }
  }

  // RT136-09: Explicit zero-denominator domain guards (never silently skip division proofs!)
  if (f.nominalGdp !== undefined && Math.abs(f.nominalGdp.value) <= 1e-6) {
    criticalBreach = true;
    pushCheck({
      kind: "MUNI_FISCAL_DSA",
      sheetName: f.nominalGdp.ref.sheet,
      category: "Domain Integrity Guard",
      title: "Positive Nominal GDP Denominator Guard",
      expectedValue: 1,
      actualValue: f.nominalGdp.value,
      variance: f.nominalGdp.value,
      unit: "MONEY",
      status: "FAIL",
      detail: "Nominal GDP is zero — Debt-to-GDP, Fiscal Deficit (% GDP), and GFN (% GDP) ratios are undefined.",
      refs: [f.nominalGdp.ref],
    });
  }
  if (f.totalRevenues !== undefined && Math.abs(f.totalRevenues.value) <= 1e-6) {
    criticalBreach = true;
    pushCheck({
      kind: "MUNI_FISCAL_DSA",
      sheetName: f.totalRevenues.ref.sheet,
      category: "Domain Integrity Guard",
      title: "Positive Total Revenues Denominator Guard",
      expectedValue: 1,
      actualValue: f.totalRevenues.value,
      variance: f.totalRevenues.value,
      unit: "MONEY",
      status: "FAIL",
      detail: "Total Revenues is zero — Interest Burden, Debt-to-Revenue, and Fixed-Cost Burden ratios cannot be certified.",
      refs: [f.totalRevenues.ref],
    });
  }
  if (f.totalPensionLiability !== undefined && Math.abs(f.totalPensionLiability.value) <= 1e-6 && (f.pensionPlanAssets?.value ?? 0) > 0) {
    criticalBreach = true;
    pushCheck({
      kind: "MUNI_PENSION_BURDEN",
      sheetName: f.totalPensionLiability.ref.sheet,
      category: "GASB 68 Pension Liability",
      title: "Positive Total Pension Liability (TPL) Denominator Guard",
      expectedValue: 1,
      actualValue: f.totalPensionLiability.value,
      variance: f.totalPensionLiability.value,
      unit: "MONEY",
      status: "FAIL",
      detail: "Total Pension Liability (TPL) is zero despite positive Plan Fiduciary Net Position — GASB 68 Funded Ratio is undefined.",
      refs: [f.totalPensionLiability.ref, f.pensionPlanAssets!.ref],
    });
  }

  // ── 1. Multi-Series Bond Schedule Proofs & Aggregation ──────────────────────
  const schedWithPar = bondSchedule.filter((r) => r.parOutstanding !== undefined);
  const schedWithDs = bondSchedule.filter((r) => r.annualDebtService !== undefined);
  const sumPar = schedWithPar.reduce((s, r) => s + (r.parOutstanding ?? 0), 0);
  const sumDs = schedWithDs.reduce((s, r) => s + (r.annualDebtService ?? 0), 0);

  for (const br of bondSchedule) {
    if (br.parOutstanding !== undefined && br.parOutstanding < -1e-6) {
      criticalBreach = true;
      pushCheck({
        kind: "MUNI_DSCR_MADS",
        sheetName: br.refs?.parOutstanding?.sheet ?? primarySheetName,
        category: "Bond Schedule Integrity",
        title: `${br.seriesName}: Non-Negative Par Outstanding Guard`,
        expectedValue: 0,
        actualValue: br.parOutstanding,
        variance: br.parOutstanding,
        unit: "MONEY",
        status: "FAIL",
        detail: `${br.seriesName} reports negative par outstanding (${formatSovereignMuniMoney(br.parOutstanding, currency)}).`,
        refs: br.refs?.parOutstanding ? [br.refs.parOutstanding] : [],
      });
    }
    if (br.dscr !== undefined) {
      const def = br.dscr < 1.0 - 1e-6;
      const watch = !def && br.dscr < minDscr - 1e-6;
      if (def) criticalBreach = true;
      pushCheck({
        kind: "MUNI_DSCR_MADS",
        sheetName: br.refs?.dscr?.sheet ?? primarySheetName,
        category: "Series Debt Service Coverage",
        title: `${br.seriesName}: Series DSCR Coverage Gate (>= ${minDscr.toFixed(2)}×)`,
        expectedValue: minDscr,
        actualValue: br.dscr,
        variance: br.dscr - minDscr,
        unit: "MULT",
        status: def ? "FAIL" : watch ? "WARNING" : "PASS",
        detail: def
          ? `SERIES DEFAULT RISK: ${br.seriesName} DSCR is ${br.dscr.toFixed(2)}× (< 1.00×) — pledged cash flow cannot cover scheduled debt service!`
          : watch
            ? `${br.seriesName} DSCR (${br.dscr.toFixed(2)}×) is below the ${minDscr.toFixed(2)}× rate covenant threshold.`
            : `${br.seriesName} DSCR (${br.dscr.toFixed(2)}×) clears the ${minDscr.toFixed(2)}× covenant.`,
        refs: br.refs?.dscr ? [br.refs.dscr] : [],
      });
    }
  }

  if (schedWithPar.length >= 2 && schedWithPar.length === bondSchedule.length && f.grossPublicDebt !== undefined) {
    const finite = Number.isFinite(sumPar) && Number.isFinite(f.grossPublicDebt.value);
    const diff = finite ? f.grossPublicDebt.value - sumPar : NaN;
    const pass = finite && Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "MUNI_FISCAL_DSA",
      sheetName: f.grossPublicDebt.ref.sheet,
      category: "Bond Schedule Aggregation",
      title: "Gross Public Debt Footing (Sum of Bond Series Par)",
      expectedValue: finite ? sumPar : undefined,
      actualValue: f.grossPublicDebt.value,
      variance: finite ? diff : undefined,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: !finite
        ? "Sum of bond series par overflowed finite precision."
        : pass
          ? `Gross Public Debt ${formatSovereignMuniMoney(f.grossPublicDebt.value, currency)} foots across ${schedWithPar.length} bond series.`
          : `Gross Public Debt ${formatSovereignMuniMoney(f.grossPublicDebt.value, currency)} disagrees with sum of bond series (${formatSovereignMuniMoney(sumPar, currency)}) by ${formatSovereignMuniMoney(diff, currency)}.`,
      refs: [...schedWithPar.map((r) => r.refs?.parOutstanding).filter((x): x is SovereignMuniCellRef => Boolean(x)), f.grossPublicDebt.ref],
    });
  }

  if (schedWithDs.length >= 2 && schedWithDs.length === bondSchedule.length && f.annualDebtService !== undefined) {
    const finite = Number.isFinite(sumDs) && Number.isFinite(f.annualDebtService.value);
    const diff = finite ? f.annualDebtService.value - sumDs : NaN;
    const pass = finite && Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "MUNI_DSCR_MADS",
      sheetName: f.annualDebtService.ref.sheet,
      category: "Bond Schedule Aggregation",
      title: "Total Annual Debt Service Footing (Sum of Bond Series)",
      expectedValue: finite ? sumDs : undefined,
      actualValue: f.annualDebtService.value,
      variance: finite ? diff : undefined,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: !finite
        ? "Sum of annual debt service overflowed finite precision."
        : pass
          ? `Annual Debt Service ${formatSovereignMuniMoney(f.annualDebtService.value, currency)} foots across ${schedWithDs.length} bond series.`
          : `Annual Debt Service ${formatSovereignMuniMoney(f.annualDebtService.value, currency)} disagrees with sum of bond series (${formatSovereignMuniMoney(sumDs, currency)}).`,
      refs: [...schedWithDs.map((r) => r.refs?.annualDebtService).filter((x): x is SovereignMuniCellRef => Boolean(x)), f.annualDebtService.ref],
    });
  }

  // Weighted-average coupon reconciliation when schedule has both Par & Coupon and summary reports effective interest rate
  const schedWithParCpn = bondSchedule.filter((r) => r.parOutstanding !== undefined && r.parOutstanding > 0 && r.couponPct !== undefined);
  if (schedWithParCpn.length >= 2 && schedWithParCpn.length === bondSchedule.length && f.effectiveInterestRatePct !== undefined && sumPar > 0) {
    const wac = schedWithParCpn.reduce((s, r) => s + r.parOutstanding! * r.couponPct!, 0) / sumPar;
    if (Number.isFinite(wac)) {
      const diff = f.effectiveInterestRatePct.value - wac;
      const pass = Math.abs(diff) <= pctTol;
      // RT136-17: Hard FAIL only when label explicitly states Weighted Average Coupon; otherwise WARNING (effective rate may include swaps/issuance costs)
      const isExplicitWac = /\bweighted\s*average\s*coupon\b/i.test(f.effectiveInterestRatePct.label);
      pushCheck({
        kind: "MUNI_FISCAL_DSA",
        sheetName: f.effectiveInterestRatePct.ref.sheet,
        category: "Bond Schedule Aggregation",
        title: "Weighted-Average Coupon / Effective Interest Rate Reconciliation",
        expectedValue: wac,
        actualValue: f.effectiveInterestRatePct.value,
        variance: diff,
        unit: "PCT",
        status: pass ? "PASS" : isExplicitWac ? "FAIL" : "WARNING",
        detail: pass
          ? `Effective Interest Rate ${f.effectiveInterestRatePct.value.toFixed(2)}% reconciles to Par-Weighted Coupon (${wac.toFixed(2)}%).`
          : `Reported Effective Interest Rate ${f.effectiveInterestRatePct.value.toFixed(2)}% differs from Par-Weighted Coupon (${wac.toFixed(2)}%) — verify swap overlays, variable-rate resets, or issuance amortization.`,
        refs: [...schedWithParCpn.map((r) => r.refs?.couponPct).filter((x): x is SovereignMuniCellRef => Boolean(x)), f.effectiveInterestRatePct.ref],
      });
    }
  }

  // ── 2. Fiscal Balance, Primary Balance & General Fund Reserves ──────────────
  let effFiscalBal = f.fiscalBalance?.value;
  if (f.totalRevenues !== undefined && f.totalExpenditures !== undefined) {
    // RT136-06: If Expenditures were entered as negative cash outflow (-6200), use Math.abs(exp) so bridge computes Rev - |Exp| cleanly!
    const normExp = f.totalExpenditures.value < 0 && f.totalRevenues.value >= 0 ? Math.abs(f.totalExpenditures.value) : f.totalExpenditures.value;
    if (f.totalExpenditures.value < 0 && f.totalRevenues.value >= 0) {
      warnings.push(`Normalized negative-outflow Total Expenditures (${formatSovereignMuniMoney(f.totalExpenditures.value, currency)}) in Fiscal Balance bridge.`);
    }
    const compFiscal = f.totalRevenues.value - normExp;
    if (f.fiscalBalance !== undefined) {
      const diff = f.fiscalBalance.value - compFiscal;
      const pass = Number.isFinite(compFiscal) && Math.abs(diff) <= moneyTol;
      pushCheck({
        kind: "MUNI_FISCAL_DSA",
        sheetName: f.fiscalBalance.ref.sheet,
        category: "Fiscal Balance Bridge",
        title: "Overall Fiscal Balance Proof (Total Revenues − Total Expenditures)",
        expectedValue: Number.isFinite(compFiscal) ? compFiscal : undefined,
        actualValue: f.fiscalBalance.value,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Fiscal Balance ${formatSovereignMuniMoney(f.fiscalBalance.value, currency)} equals Revenues − Expenditures.`
          : `Fiscal Balance ${formatSovereignMuniMoney(f.fiscalBalance.value, currency)} disagrees with Revenues − Expenditures (${formatSovereignMuniMoney(compFiscal, currency)}).`,
        refs: [f.totalRevenues.ref, f.totalExpenditures.ref, f.fiscalBalance.ref],
      });
    } else {
      effFiscalBal = compFiscal;
    }
  }

  let effPrimaryBal = f.primaryBalance?.value;
  if (effFiscalBal !== undefined && f.interestExpense !== undefined) {
    const compPrimary = effFiscalBal + f.interestExpense.value;
    if (f.primaryBalance !== undefined) {
      const diff = f.primaryBalance.value - compPrimary;
      const pass = Number.isFinite(compPrimary) && Math.abs(diff) <= moneyTol;
      pushCheck({
        kind: "MUNI_FISCAL_DSA",
        sheetName: f.primaryBalance.ref.sheet,
        category: "Fiscal Balance Bridge",
        title: "Primary Balance Proof (Fiscal Balance + Gross Interest Expense)",
        expectedValue: Number.isFinite(compPrimary) ? compPrimary : undefined,
        actualValue: f.primaryBalance.value,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Primary Balance ${formatSovereignMuniMoney(f.primaryBalance.value, currency)} reconciles to Fiscal Balance + Interest Expense.`
          : `Primary Balance ${formatSovereignMuniMoney(f.primaryBalance.value, currency)} disagrees with Fiscal Balance + Interest (${formatSovereignMuniMoney(compPrimary, currency)}).`,
        refs: [f.fiscalBalance?.ref, f.interestExpense.ref, f.primaryBalance.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
      });
    } else {
      effPrimaryBal = compPrimary;
    }
  } else if (f.totalRevenues !== undefined && f.nonInterestExpenditures !== undefined) {
    const compPrimary = f.totalRevenues.value - f.nonInterestExpenditures.value;
    if (f.primaryBalance !== undefined) {
      const diff = f.primaryBalance.value - compPrimary;
      const pass = Number.isFinite(compPrimary) && Math.abs(diff) <= moneyTol;
      pushCheck({
        kind: "MUNI_FISCAL_DSA",
        sheetName: f.primaryBalance.ref.sheet,
        category: "Fiscal Balance Bridge",
        title: "Primary Balance Proof (Total Revenues − Non-Interest Expenditures)",
        expectedValue: Number.isFinite(compPrimary) ? compPrimary : undefined,
        actualValue: f.primaryBalance.value,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Primary Balance ${formatSovereignMuniMoney(f.primaryBalance.value, currency)} equals Revenues − Non-Interest Expenditures.`
          : `Primary Balance ${formatSovereignMuniMoney(f.primaryBalance.value, currency)} disagrees with Revenues − Non-Interest Expenditures (${formatSovereignMuniMoney(compPrimary, currency)}).`,
        refs: [f.totalRevenues.ref, f.nonInterestExpenditures.ref, f.primaryBalance.ref],
      });
    } else {
      effPrimaryBal = compPrimary;
    }
  }

  let effFiscalPctGdp = f.fiscalBalancePctGdp?.value;
  if (effFiscalBal !== undefined && f.nominalGdp !== undefined && f.nominalGdp.value > 0) {
    const compPct = (effFiscalBal / f.nominalGdp.value) * 100;
    if (f.fiscalBalancePctGdp !== undefined) {
      const diff = f.fiscalBalancePctGdp.value - compPct;
      const pass = Number.isFinite(compPct) && Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "MUNI_FISCAL_DSA",
        sheetName: f.fiscalBalancePctGdp.ref.sheet,
        category: "Fiscal Balance Bridge",
        title: "Fiscal Balance (% of GDP) Reconciliation",
        expectedValue: Number.isFinite(compPct) ? compPct : undefined,
        actualValue: f.fiscalBalancePctGdp.value,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Fiscal Balance (${f.fiscalBalancePctGdp.value.toFixed(2)}% of GDP) reconciles to Fiscal Balance / Nominal GDP.`
          : `Reported Fiscal Balance ${f.fiscalBalancePctGdp.value.toFixed(2)}% disagrees with computed ${compPct.toFixed(2)}% of GDP.`,
        refs: [f.fiscalBalance?.ref, f.nominalGdp.ref, f.fiscalBalancePctGdp.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
      });
    } else {
      effFiscalPctGdp = compPct;
    }
  }
  if (effFiscalPctGdp !== undefined) {
    const severeDeficit = effFiscalPctGdp < -6.0 - 1e-6;
    const maastrichtWatch = !severeDeficit && effFiscalPctGdp < -3.0 - 1e-6;
    if (severeDeficit) criticalBreach = true;
    pushCheck({
      kind: "MUNI_FISCAL_DSA",
      sheetName: f.fiscalBalancePctGdp?.ref.sheet ?? f.fiscalBalance?.ref.sheet ?? primarySheetName,
      category: "Fiscal Deficit Governance",
      title: "Maastricht Fiscal Deficit Benchmark (>= -3.0% of GDP)",
      expectedValue: -3.0,
      actualValue: effFiscalPctGdp,
      variance: effFiscalPctGdp - -3.0,
      unit: "PCT",
      status: severeDeficit ? "FAIL" : maastrichtWatch ? "WARNING" : "PASS",
      detail: severeDeficit
        ? `EXCESSIVE FISCAL DEFICIT: Fiscal Balance of ${effFiscalPctGdp.toFixed(2)}% of GDP breaches the -6.0% severe deficit threshold!`
        : maastrichtWatch
          ? `Maastricht Deficit Watch: Fiscal Balance of ${effFiscalPctGdp.toFixed(2)}% of GDP exceeds the -3.0% convergence ceiling.`
          : `Fiscal Balance of ${effFiscalPctGdp.toFixed(2)}% of GDP is within the -3.0% Maastricht fiscal threshold.`,
      refs: [f.fiscalBalancePctGdp?.ref, f.fiscalBalance?.ref, f.nominalGdp?.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
    });
  }

  let effPrimaryPctGdp = f.primaryBalancePctGdp?.value;
  if (effPrimaryBal !== undefined && f.nominalGdp !== undefined && f.nominalGdp.value > 0) {
    const compPct = (effPrimaryBal / f.nominalGdp.value) * 100;
    if (f.primaryBalancePctGdp !== undefined) {
      const diff = f.primaryBalancePctGdp.value - compPct;
      const pass = Number.isFinite(compPct) && Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "MUNI_FISCAL_DSA",
        sheetName: f.primaryBalancePctGdp.ref.sheet,
        category: "Fiscal Balance Bridge",
        title: "Primary Balance (% of GDP) Reconciliation",
        expectedValue: Number.isFinite(compPct) ? compPct : undefined,
        actualValue: f.primaryBalancePctGdp.value,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Primary Balance (${f.primaryBalancePctGdp.value.toFixed(2)}% of GDP) reconciles to Primary Balance / Nominal GDP.`
          : `Reported Primary Balance ${f.primaryBalancePctGdp.value.toFixed(2)}% disagrees with computed ${compPct.toFixed(2)}% of GDP.`,
        refs: [f.primaryBalance?.ref, f.nominalGdp.ref, f.primaryBalancePctGdp.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
      });
    } else {
      effPrimaryPctGdp = compPct;
    }
  }

  // Unassigned General Fund Balance (% of Expenditures) — GFOA Reserve Floor
  let effFundBalPct = f.unassignedFundBalancePct?.value;
  if (f.unassignedFundBalance !== undefined && f.totalExpenditures !== undefined && f.totalExpenditures.value > 0) {
    const compPct = (f.unassignedFundBalance.value / f.totalExpenditures.value) * 100;
    if (f.unassignedFundBalancePct !== undefined) {
      const diff = f.unassignedFundBalancePct.value - compPct;
      const pass = Number.isFinite(compPct) && Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "MUNI_FISCAL_DSA",
        sheetName: f.unassignedFundBalancePct.ref.sheet,
        category: "Municipal Reserve Liquidity",
        title: "Unassigned General Fund Balance (% of Expenditures) Reconciliation",
        expectedValue: Number.isFinite(compPct) ? compPct : undefined,
        actualValue: f.unassignedFundBalancePct.value,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Unassigned Fund Balance (${f.unassignedFundBalancePct.value.toFixed(2)}%) reconciles to Fund Balance / Total Expenditures.`
          : `Reported Unassigned Fund Balance ${f.unassignedFundBalancePct.value.toFixed(2)}% disagrees with computed ${compPct.toFixed(2)}%.`,
        refs: [f.unassignedFundBalance.ref, f.totalExpenditures.ref, f.unassignedFundBalancePct.ref],
      });
    } else {
      effFundBalPct = compPct;
    }
  }
  if (effFundBalPct !== undefined) {
    const crit = effFundBalPct < 5.0 - 1e-6;
    const watch = !crit && effFundBalPct < 15.0 - 1e-6;
    if (crit) criticalBreach = true;
    pushCheck({
      kind: "MUNI_FISCAL_DSA",
      sheetName: f.unassignedFundBalancePct?.ref.sheet ?? f.unassignedFundBalance?.ref.sheet ?? primarySheetName,
      category: "Municipal Reserve Liquidity",
      title: "GFOA Unassigned General Fund Reserve Floor (>= 15.0% of Expenditures)",
      expectedValue: 15.0,
      actualValue: effFundBalPct,
      variance: effFundBalPct - 15.0,
      unit: "PCT",
      status: crit ? "FAIL" : watch ? "WARNING" : "PASS",
      detail: crit
        ? `CRITICAL RESERVE EXHAUSTION: Unassigned General Fund Balance is only ${effFundBalPct.toFixed(2)}% (< 5.0% emergency floor) — acute municipal liquidity stress!`
        : watch
          ? `Thin Municipal Reserves (${effFundBalPct.toFixed(2)}% < 15.0% GFOA two-month expenditure target).`
          : `Unassigned General Fund Reserve of ${effFundBalPct.toFixed(2)}% meets or exceeds the 15.0% GFOA best-practice floor.`,
      refs: [f.unassignedFundBalancePct?.ref, f.unassignedFundBalance?.ref, f.totalExpenditures?.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
    });
  }

  // ── 3. IMF / Maastricht Debt Sustainability Analysis (DSA) & `r − g` Snowball ─
  const effGrossDebt = f.grossPublicDebt?.value ?? (schedWithPar.length === bondSchedule.length && bondSchedule.length > 0 ? sumPar : undefined);

  if (effGrossDebt !== undefined && f.unrestrictedReserves !== undefined && f.netPublicDebt !== undefined) {
    const expNet = effGrossDebt - f.unrestrictedReserves.value;
    const diff = f.netPublicDebt.value - expNet;
    const pass = Number.isFinite(expNet) && Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "MUNI_FISCAL_DSA",
      sheetName: f.netPublicDebt.ref.sheet,
      category: "Debt Sustainability (DSA)",
      title: "Net Public Debt Bridge (Gross Public Debt − Unrestricted Reserves)",
      expectedValue: Number.isFinite(expNet) ? expNet : undefined,
      actualValue: f.netPublicDebt.value,
      variance: Number.isFinite(diff) ? diff : undefined,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Net Public Debt ${formatSovereignMuniMoney(f.netPublicDebt.value, currency)} reconciles to Gross Debt − Unrestricted Reserves.`
        : `Net Public Debt ${formatSovereignMuniMoney(f.netPublicDebt.value, currency)} disagrees with Gross Debt − Reserves (${formatSovereignMuniMoney(expNet, currency)}).`,
      refs: [f.grossPublicDebt?.ref, f.unrestrictedReserves.ref, f.netPublicDebt.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
    });
  }

  let effDebtGdpPct = f.debtToGdpPct?.value;
  if (effGrossDebt !== undefined && f.nominalGdp !== undefined && f.nominalGdp.value > 0) {
    const compRatio = (effGrossDebt / f.nominalGdp.value) * 100;
    if (f.debtToGdpPct !== undefined) {
      const alignedVal = alignUnformattedPct(f.debtToGdpPct, compRatio, f.debtToGdpPct.label);
      effDebtGdpPct = alignedVal;
      const diff = alignedVal - compRatio;
      const pass = Number.isFinite(compRatio) && Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "MUNI_FISCAL_DSA",
        sheetName: f.debtToGdpPct.ref.sheet,
        category: "Debt Sustainability (DSA)",
        title: "Debt-to-GDP (%) Reconciliation (Gross Public Debt / Nominal GDP)",
        expectedValue: Number.isFinite(compRatio) ? compRatio : undefined,
        actualValue: alignedVal,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Debt-to-GDP ${alignedVal.toFixed(2)}% reconciles to Gross Public Debt / Nominal GDP (${compRatio.toFixed(2)}%).`
          : `Reported Debt-to-GDP ${alignedVal.toFixed(2)}% disagrees with computed ${compRatio.toFixed(2)}%.`,
        refs: [f.grossPublicDebt?.ref, f.nominalGdp.ref, f.debtToGdpPct.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
      });
    } else {
      effDebtGdpPct = compRatio;
    }
  }
  if (effDebtGdpPct !== undefined) {
    const severe = effDebtGdpPct > maxDebtGdpPct + 30;
    const watch = !severe && effDebtGdpPct > maxDebtGdpPct + 0.05;
    if (severe) criticalBreach = true;
    pushCheck({
      kind: "MUNI_FISCAL_DSA",
      sheetName: f.debtToGdpPct?.ref.sheet ?? f.grossPublicDebt?.ref.sheet ?? primarySheetName,
      category: "Debt Sustainability (DSA)",
      title: `Sovereign Debt-to-GDP Ceiling Gate (<= ${maxDebtGdpPct.toFixed(1)}%)`,
      expectedValue: maxDebtGdpPct,
      actualValue: effDebtGdpPct,
      variance: effDebtGdpPct - maxDebtGdpPct,
      unit: "PCT",
      status: severe ? "FAIL" : watch ? "WARNING" : "PASS",
      detail: severe
        ? `SEVERE SOVEREIGN DEBT OVERHANG: Debt-to-GDP of ${effDebtGdpPct.toFixed(1)}% exceeds ceiling by >30pp — acute debt sustainability risk!`
        : watch
          ? `Debt-to-GDP (${effDebtGdpPct.toFixed(1)}%) exceeds the ${maxDebtGdpPct.toFixed(1)}% benchmark ceiling.`
          : `Debt-to-GDP (${effDebtGdpPct.toFixed(1)}%) is comfortably within the ${maxDebtGdpPct.toFixed(1)}% sustainability ceiling.`,
      refs: [f.debtToGdpPct?.ref, f.grossPublicDebt?.ref, f.nominalGdp?.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
    });
  }

  let effDebtRevPct = f.debtToRevenuePct?.value;
  if (effGrossDebt !== undefined && f.totalRevenues !== undefined && f.totalRevenues.value > 0) {
    const compRatio = (effGrossDebt / f.totalRevenues.value) * 100;
    if (f.debtToRevenuePct !== undefined) {
      const diff = f.debtToRevenuePct.value - compRatio;
      const pass = Number.isFinite(compRatio) && Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "MUNI_FISCAL_DSA",
        sheetName: f.debtToRevenuePct.ref.sheet,
        category: "Debt Sustainability (DSA)",
        title: "Debt-to-Revenue (%) Reconciliation (Gross Debt / Total Revenues)",
        expectedValue: Number.isFinite(compRatio) ? compRatio : undefined,
        actualValue: f.debtToRevenuePct.value,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Debt-to-Revenue ${f.debtToRevenuePct.value.toFixed(2)}% reconciles to Gross Debt / Total Revenues.`
          : `Reported Debt-to-Revenue ${f.debtToRevenuePct.value.toFixed(2)}% disagrees with computed ${compRatio.toFixed(2)}%.`,
        refs: [f.grossPublicDebt?.ref, f.totalRevenues.ref, f.debtToRevenuePct.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
      });
    } else {
      effDebtRevPct = compRatio;
    }
  }

  // IMF Debt-Stabilizing Primary Balance: pb* = [(r - g) / (1 + g)] * d
  const effRatePct =
    f.effectiveInterestRatePct?.value ??
    (f.interestExpense !== undefined && effGrossDebt !== undefined && effGrossDebt > 0 ? (f.interestExpense.value / effGrossDebt) * 100 : undefined);
  let effDebtStabPrimary = f.debtStabilizingPrimaryPct?.value;
  if (effRatePct !== undefined && f.nominalGdpGrowthPct !== undefined && effDebtGdpPct !== undefined) {
    const rDec = effRatePct / 100;
    const gDec = f.nominalGdpGrowthPct.value / 100;
    if (1 + gDec > 0.01) {
      const compStab = ((rDec - gDec) / (1 + gDec)) * effDebtGdpPct;
      if (f.debtStabilizingPrimaryPct !== undefined) {
        const diff = f.debtStabilizingPrimaryPct.value - compStab;
        const pass = Number.isFinite(compStab) && Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "MUNI_FISCAL_DSA",
          sheetName: f.debtStabilizingPrimaryPct.ref.sheet,
          category: "IMF r−g Snowball DSA",
          title: "IMF Debt-Stabilizing Primary Balance Proof ([(r − g)/(1 + g)] × Debt/GDP)",
          expectedValue: Number.isFinite(compStab) ? compStab : undefined,
          actualValue: f.debtStabilizingPrimaryPct.value,
          variance: Number.isFinite(diff) ? diff : undefined,
          unit: "PCT",
          status: pass ? "PASS" : "FAIL",
          detail: pass
            ? `Debt-Stabilizing Primary Balance (${f.debtStabilizingPrimaryPct.value.toFixed(2)}% GDP) matches IMF formula [(r=${effRatePct.toFixed(2)}% − g=${f.nominalGdpGrowthPct.value.toFixed(2)}%) / (1+g)] × ${effDebtGdpPct.toFixed(1)}%.`
            : `Reported Debt-Stabilizing Primary Balance (${f.debtStabilizingPrimaryPct.value.toFixed(2)}% GDP) disagrees with IMF formula (${compStab.toFixed(2)}% GDP).`,
          refs: [f.effectiveInterestRatePct?.ref, f.nominalGdpGrowthPct.ref, f.debtToGdpPct?.ref, f.debtStabilizingPrimaryPct.ref].filter(
            (r): r is SovereignMuniCellRef => Boolean(r),
          ),
        });
      } else {
        effDebtStabPrimary = compStab;
      }

      if (effPrimaryPctGdp !== undefined && Number.isFinite(compStab)) {
        // RT136-01: Under IMF debt-dynamics identity Δd = pb* − pb, debt explodes whenever pb < pb* REGARDLESS of sign of (r − g)!
        const primaryGap = effPrimaryPctGdp - compStab;
        const explosive = primaryGap < -2.0;
        const risingWatch = !explosive && primaryGap < -0.15;
        if (explosive) criticalBreach = true;
        pushCheck({
          kind: "MUNI_FISCAL_DSA",
          sheetName: f.primaryBalancePctGdp?.ref.sheet ?? f.primaryBalance?.ref.sheet ?? primarySheetName,
          category: "IMF r−g Snowball DSA",
          title: "IMF Snowball Debt Trajectory Gate (Primary Balance >= Stabilizing Balance)",
          expectedValue: compStab,
          actualValue: effPrimaryPctGdp,
          variance: primaryGap,
          unit: "PCT",
          status: explosive ? "FAIL" : risingWatch ? "WARNING" : "PASS",
          detail: explosive
            ? `UNSUSTAINABLE DEBT TRAJECTORY: Primary Balance (${effPrimaryPctGdp.toFixed(2)}% GDP) falls ${Math.abs(primaryGap).toFixed(2)}pp short of debt-stabilizing balance (${compStab.toFixed(2)}% GDP; r=${effRatePct.toFixed(2)}%, g=${f.nominalGdpGrowthPct.value.toFixed(2)}%) — Debt-to-GDP is on an explosive upward trajectory!`
            : risingWatch
              ? `Rising Debt Trajectory: Primary Balance (${effPrimaryPctGdp.toFixed(2)}% GDP) trails debt-stabilizing balance (${compStab.toFixed(2)}% GDP) by ${Math.abs(primaryGap).toFixed(2)}pp.`
              : `Debt trajectory is stabilizing/declining (Primary Balance ${effPrimaryPctGdp.toFixed(2)}% GDP vs stabilizing requirement ${compStab.toFixed(2)}% GDP).`,
          refs: [f.primaryBalancePctGdp?.ref, f.primaryBalance?.ref, f.nominalGdpGrowthPct.ref, f.effectiveInterestRatePct?.ref].filter(
            (r): r is SovereignMuniCellRef => Boolean(r),
          ),
        });
      }
    }
  }

  // Interest Burden (% of Revenues)
  let effInterestBurden = f.interestBurdenPct?.value;
  if (f.interestExpense !== undefined && f.totalRevenues !== undefined && f.totalRevenues.value > 0) {
    const compBurden = (f.interestExpense.value / f.totalRevenues.value) * 100;
    if (f.interestBurdenPct !== undefined) {
      const diff = f.interestBurdenPct.value - compBurden;
      const pass = Number.isFinite(compBurden) && Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "MUNI_FISCAL_DSA",
        sheetName: f.interestBurdenPct.ref.sheet,
        category: "Debt Sustainability (DSA)",
        title: "Interest Burden (% of Revenues) Reconciliation",
        expectedValue: Number.isFinite(compBurden) ? compBurden : undefined,
        actualValue: f.interestBurdenPct.value,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Interest Burden ${f.interestBurdenPct.value.toFixed(2)}% reconciles to Interest Expense / Total Revenues.`
          : `Reported Interest Burden ${f.interestBurdenPct.value.toFixed(2)}% disagrees with computed ${compBurden.toFixed(2)}%.`,
        refs: [f.interestExpense.ref, f.totalRevenues.ref, f.interestBurdenPct.ref],
      });
    } else {
      effInterestBurden = compBurden;
    }
  }
  if (effInterestBurden !== undefined) {
    const crit = effInterestBurden > 20.0 + 1e-6;
    const watch = !crit && effInterestBurden > maxInterestRevPct + 1e-6;
    if (crit) criticalBreach = true;
    pushCheck({
      kind: "MUNI_FISCAL_DSA",
      sheetName: f.interestBurdenPct?.ref.sheet ?? f.interestExpense?.ref.sheet ?? primarySheetName,
      category: "Debt Sustainability (DSA)",
      title: `Interest-to-Revenue Affordability Gate (<= ${maxInterestRevPct.toFixed(1)}%)`,
      expectedValue: maxInterestRevPct,
      actualValue: effInterestBurden,
      variance: effInterestBurden - maxInterestRevPct,
      unit: "PCT",
      status: crit ? "FAIL" : watch ? "WARNING" : "PASS",
      detail: crit
        ? `CRITICAL INTEREST AFFORDABILITY STRESS: Interest consumes ${effInterestBurden.toFixed(2)}% of revenues (> 20% sovereign distress trigger)!`
        : watch
          ? `Elevated Interest Burden (${effInterestBurden.toFixed(2)}% > ${maxInterestRevPct.toFixed(1)}% threshold).`
          : `Interest Burden (${effInterestBurden.toFixed(2)}% of revenues) is within the ${maxInterestRevPct.toFixed(1)}% affordability threshold.`,
      refs: [f.interestBurdenPct?.ref, f.interestExpense?.ref, f.totalRevenues?.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
    });
  }

  // FX / External Debt Share (%)
  let effFxShare = f.fxDebtSharePct?.value;
  if (f.fxExternalDebt !== undefined && effGrossDebt !== undefined && effGrossDebt > 0) {
    const compFx = (f.fxExternalDebt.value / effGrossDebt) * 100;
    if (f.fxDebtSharePct !== undefined) {
      const diff = f.fxDebtSharePct.value - compFx;
      const pass = Number.isFinite(compFx) && Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "MUNI_FISCAL_DSA",
        sheetName: f.fxDebtSharePct.ref.sheet,
        category: "External / FX Debt Risk",
        title: "FX / External Debt Share (%) Reconciliation",
        expectedValue: Number.isFinite(compFx) ? compFx : undefined,
        actualValue: f.fxDebtSharePct.value,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `FX / External Debt Share (${f.fxDebtSharePct.value.toFixed(2)}%) reconciles to FX Debt / Gross Public Debt.`
          : `Reported FX Debt Share ${f.fxDebtSharePct.value.toFixed(2)}% disagrees with computed ${compFx.toFixed(2)}%.`,
        refs: [f.fxExternalDebt.ref, f.grossPublicDebt?.ref, f.fxDebtSharePct.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
      });
    } else {
      effFxShare = compFx;
    }
  }
  if (effFxShare !== undefined) {
    const severe = effFxShare > 65 + 1e-6;
    const watch = !severe && effFxShare > 40 + 1e-6;
    if (severe) criticalBreach = true;
    pushCheck({
      kind: "MUNI_FISCAL_DSA",
      sheetName: f.fxDebtSharePct?.ref.sheet ?? f.fxExternalDebt?.ref.sheet ?? primarySheetName,
      category: "External / FX Debt Risk",
      title: "FX / External Debt Currency Mismatch Gate (<= 40.0%)",
      expectedValue: 40.0,
      actualValue: effFxShare,
      variance: effFxShare - 40.0,
      unit: "PCT",
      status: severe ? "FAIL" : watch ? "WARNING" : "PASS",
      detail: severe
        ? `SEVERE FX ORIGINAL-SIN EXPOSURE: ${effFxShare.toFixed(1)}% of public debt is FX-denominated (> 65%) — extreme devaluation solvency risk!`
        : watch
          ? `Elevated FX Debt Share (${effFxShare.toFixed(1)}% > 40%) — monitor FX reserves and currency hedges.`
          : `FX / External Debt Share (${effFxShare.toFixed(1)}%) is within the 40% prudential limit.`,
      refs: [f.fxDebtSharePct?.ref, f.fxExternalDebt?.ref, f.grossPublicDebt?.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
    });
  }

  // Gross Financing Need (GFN) = max(0, -FiscalBalance) + Maturing Principal
  let effGfn = f.grossFinancingNeed?.value;
  if (effFiscalBal !== undefined && f.maturingPrincipal !== undefined) {
    const compGfn = Math.max(0, -effFiscalBal) + f.maturingPrincipal.value;
    if (f.grossFinancingNeed !== undefined) {
      const diff = f.grossFinancingNeed.value - compGfn;
      const pass = Number.isFinite(compGfn) && Math.abs(diff) <= moneyTol;
      pushCheck({
        kind: "MUNI_FISCAL_DSA",
        sheetName: f.grossFinancingNeed.ref.sheet,
        category: "Rollover & Financing Need",
        title: "Gross Financing Need (GFN) Bridge (Deficit + Maturing Principal)",
        expectedValue: Number.isFinite(compGfn) ? compGfn : undefined,
        actualValue: f.grossFinancingNeed.value,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Gross Financing Need ${formatSovereignMuniMoney(f.grossFinancingNeed.value, currency)} reconciles to Deficit + Maturing Principal.`
          : `Gross Financing Need ${formatSovereignMuniMoney(f.grossFinancingNeed.value, currency)} disagrees with Deficit + Maturing Principal (${formatSovereignMuniMoney(compGfn, currency)}).`,
        refs: [f.fiscalBalance?.ref, f.maturingPrincipal.ref, f.grossFinancingNeed.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
      });
    } else {
      effGfn = compGfn;
    }
  }
  let effGfnPctGdp = f.gfnPctGdp?.value;
  if (effGfn !== undefined && f.nominalGdp !== undefined && f.nominalGdp.value > 0) {
    const compGfnPct = (effGfn / f.nominalGdp.value) * 100;
    if (f.gfnPctGdp !== undefined) {
      // RT136-08: Always reconcile reported GFN (% of GDP) against computed GFN / Nominal GDP!
      const alignedGfn = alignUnformattedPct(f.gfnPctGdp, compGfnPct, f.gfnPctGdp.label);
      const diff = alignedGfn - compGfnPct;
      const pass = Number.isFinite(compGfnPct) && Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "MUNI_FISCAL_DSA",
        sheetName: f.gfnPctGdp.ref.sheet,
        category: "Rollover & Financing Need",
        title: "Gross Financing Need (% of GDP) Reconciliation",
        expectedValue: Number.isFinite(compGfnPct) ? compGfnPct : undefined,
        actualValue: alignedGfn,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `GFN (${alignedGfn.toFixed(2)}% of GDP) reconciles to Gross Financing Need / Nominal GDP.`
          : `Reported GFN ${alignedGfn.toFixed(2)}% disagrees with computed ${compGfnPct.toFixed(2)}% of GDP.`,
        refs: [f.grossFinancingNeed?.ref, f.nominalGdp.ref, f.gfnPctGdp.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
      });
      effGfnPctGdp = pass ? alignedGfn : compGfnPct;
    } else {
      effGfnPctGdp = compGfnPct;
    }
  }
  if (effGfnPctGdp !== undefined) {
    const severe = effGfnPctGdp > 25 + 1e-6;
    const watch = !severe && effGfnPctGdp > 15 + 1e-6;
    if (severe) criticalBreach = true;
    pushCheck({
      kind: "MUNI_FISCAL_DSA",
      sheetName: f.gfnPctGdp?.ref.sheet ?? f.grossFinancingNeed?.ref.sheet ?? primarySheetName,
      category: "Rollover & Financing Need",
      title: "IMF Gross Financing Need (GFN) Threshold (<= 15.0% of GDP)",
      expectedValue: 15.0,
      actualValue: effGfnPctGdp,
      variance: effGfnPctGdp - 15.0,
      unit: "PCT",
      status: severe ? "FAIL" : watch ? "WARNING" : "PASS",
      detail: severe
        ? `ACUTE ROLLOVER STRESS: GFN of ${effGfnPctGdp.toFixed(1)}% of GDP breaches the 25% market-access danger zone!`
        : watch
          ? `Elevated Rollover Need: GFN (${effGfnPctGdp.toFixed(1)}% of GDP) exceeds the 15% IMF early-warning threshold.`
          : `Gross Financing Need (${effGfnPctGdp.toFixed(1)}% of GDP) is comfortably below the 15% IMF threshold.`,
      refs: [f.gfnPctGdp?.ref, f.grossFinancingNeed?.ref, f.nominalGdp?.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
    });
  }

  // ── 4. Municipal Revenue Bond MADS / DSCR & DSRF Funding Gates ──────────────
  let effNetPledged = f.netPledgedRevenues?.value;
  if (f.grossPledgedRevenues !== undefined && f.omOperatingExpenses !== undefined) {
    const compNet = f.grossPledgedRevenues.value - f.omOperatingExpenses.value;
    if (f.netPledgedRevenues !== undefined) {
      const diff = f.netPledgedRevenues.value - compNet;
      const pass = Number.isFinite(compNet) && Math.abs(diff) <= moneyTol;
      pushCheck({
        kind: "MUNI_DSCR_MADS",
        sheetName: f.netPledgedRevenues.ref.sheet,
        category: "Revenue Bond Pledge Bridge",
        title: "Net Pledged Revenues Proof (Gross Pledged Revenues − O&M Expenses)",
        expectedValue: Number.isFinite(compNet) ? compNet : undefined,
        actualValue: f.netPledgedRevenues.value,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Net Pledged Revenues ${formatSovereignMuniMoney(f.netPledgedRevenues.value, currency)} equals Gross Pledged Revenues − O&M Expenses.`
          : `Net Pledged Revenues ${formatSovereignMuniMoney(f.netPledgedRevenues.value, currency)} disagrees with Gross Pledged − O&M (${formatSovereignMuniMoney(compNet, currency)}).`,
        refs: [f.grossPledgedRevenues.ref, f.omOperatingExpenses.ref, f.netPledgedRevenues.ref],
      });
    } else {
      effNetPledged = compNet;
    }
  }

  const effAnnualDs = f.annualDebtService?.value ?? (schedWithDs.length === bondSchedule.length && bondSchedule.length > 0 ? sumDs : undefined);
  let effDscr = f.dscr?.value;
  if (effNetPledged !== undefined && effAnnualDs !== undefined && Math.abs(effAnnualDs) <= 1e-6 && effNetPledged < -moneyTol) {
    criticalBreach = true;
    pushCheck({
      kind: "MUNI_DSCR_MADS",
      sheetName: f.netPledgedRevenues?.ref.sheet ?? primarySheetName,
      category: "MADS & DSCR Coverage",
      title: `Revenue Bond Rate Covenant DSCR Gate (>= ${minDscr.toFixed(2)}×)`,
      expectedValue: minDscr,
      actualValue: 0,
      variance: -minDscr,
      unit: "MULT",
      status: "FAIL",
      detail: `NEGATIVE PLEDGED CASH FLOW: Net Pledged Revenues (${formatSovereignMuniMoney(effNetPledged, currency)}) is negative with zero scheduled debt service.`,
      refs: [f.netPledgedRevenues?.ref, f.annualDebtService?.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
    });
  } else if (effNetPledged !== undefined && effAnnualDs !== undefined && effAnnualDs > 0) {
    const compDscr = effNetPledged / effAnnualDs;
    if (f.dscr !== undefined) {
      const diff = f.dscr.value - compDscr;
      const pass = Number.isFinite(compDscr) && Math.abs(diff) <= multTol;
      pushCheck({
        kind: "MUNI_DSCR_MADS",
        sheetName: f.dscr.ref.sheet,
        category: "MADS & DSCR Coverage",
        title: "Debt Service Coverage Ratio (DSCR) Reconciliation",
        expectedValue: Number.isFinite(compDscr) ? compDscr : undefined,
        actualValue: f.dscr.value,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "MULT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `DSCR ${f.dscr.value.toFixed(2)}× reconciles to Net Pledged Revenues / Annual Debt Service (${compDscr.toFixed(2)}×).`
          : `Reported DSCR ${f.dscr.value.toFixed(2)}× disagrees with computed ${compDscr.toFixed(2)}×.`,
        refs: [f.netPledgedRevenues?.ref, f.annualDebtService?.ref, f.dscr.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
      });
    } else {
      effDscr = compDscr;
    }
  }
  if (effDscr !== undefined) {
    const def = effDscr < 1.0 - 1e-6;
    const watch = !def && effDscr < minDscr - 1e-6;
    if (def) criticalBreach = true;
    pushCheck({
      kind: "MUNI_DSCR_MADS",
      sheetName: f.dscr?.ref.sheet ?? f.netPledgedRevenues?.ref.sheet ?? primarySheetName,
      category: "MADS & DSCR Coverage",
      title: `Revenue Bond Rate Covenant DSCR Gate (>= ${minDscr.toFixed(2)}×)`,
      expectedValue: minDscr,
      actualValue: effDscr,
      variance: effDscr - minDscr,
      unit: "MULT",
      status: def ? "FAIL" : watch ? "WARNING" : "PASS",
      detail: def
        ? `CRITICAL BOND DEFAULT RISK: DSCR is ${effDscr.toFixed(2)}× (< 1.00×) — pledged net revenues do not cover annual debt service!`
        : watch
          ? `Rate Covenant Watch: DSCR (${effDscr.toFixed(2)}×) falls below the ${minDscr.toFixed(2)}× covenant floor.`
          : `DSCR (${effDscr.toFixed(2)}×) clears the ${minDscr.toFixed(2)}× revenue bond rate covenant.`,
      refs: [f.dscr?.ref, f.netPledgedRevenues?.ref, f.annualDebtService?.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
    });
  }

  let effMadsCov = f.madsCoverage?.value;
  if (effNetPledged !== undefined && f.mads !== undefined && f.mads.value > 0) {
    const compMads = effNetPledged / f.mads.value;
    if (f.madsCoverage !== undefined) {
      const diff = f.madsCoverage.value - compMads;
      const pass = Number.isFinite(compMads) && Math.abs(diff) <= multTol;
      pushCheck({
        kind: "MUNI_DSCR_MADS",
        sheetName: f.madsCoverage.ref.sheet,
        category: "MADS & DSCR Coverage",
        title: "MADS Coverage Ratio Reconciliation (Net Pledged / MADS)",
        expectedValue: Number.isFinite(compMads) ? compMads : undefined,
        actualValue: f.madsCoverage.value,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "MULT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `MADS Coverage ${f.madsCoverage.value.toFixed(2)}× reconciles to Net Pledged Revenues / MADS (${compMads.toFixed(2)}×).`
          : `Reported MADS Coverage ${f.madsCoverage.value.toFixed(2)}× disagrees with computed ${compMads.toFixed(2)}×.`,
        refs: [f.netPledgedRevenues?.ref, f.mads.ref, f.madsCoverage.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
      });
    } else {
      effMadsCov = compMads;
    }
  }
  if (effMadsCov !== undefined) {
    const def = effMadsCov < 1.0 - 1e-6;
    const watch = !def && effMadsCov < minMadsCov - 1e-6;
    if (def) criticalBreach = true;
    pushCheck({
      kind: "MUNI_DSCR_MADS",
      sheetName: f.madsCoverage?.ref.sheet ?? f.mads?.ref.sheet ?? primarySheetName,
      category: "MADS & DSCR Coverage",
      title: `Additional Bonds Test (ABT) MADS Coverage Gate (>= ${minMadsCov.toFixed(2)}×)`,
      expectedValue: minMadsCov,
      actualValue: effMadsCov,
      variance: effMadsCov - minMadsCov,
      unit: "MULT",
      status: def ? "FAIL" : watch ? "WARNING" : "PASS",
      detail: def
        ? `CRITICAL MADS COVERAGE DEFICIT: MADS Coverage is ${effMadsCov.toFixed(2)}× (< 1.00×) — cannot meet peak debt service!`
        : watch
          ? `MADS Coverage (${effMadsCov.toFixed(2)}×) trails the ${minMadsCov.toFixed(2)}× Additional Bonds Test (ABT) minimum.`
          : `MADS Coverage (${effMadsCov.toFixed(2)}×) satisfies the ${minMadsCov.toFixed(2)}× ABT parity-bond threshold.`,
      refs: [f.madsCoverage?.ref, f.mads?.ref, f.netPledgedRevenues?.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
    });
  }

  // Debt Service Reserve Fund (DSRF) Funding Gate
  if (f.dsrfBalance !== undefined && f.dsrfRequirement !== undefined) {
    const diff = f.dsrfBalance.value - f.dsrfRequirement.value;
    const pass = diff >= -moneyTol;
    if (!pass) criticalBreach = true;
    pushCheck({
      kind: "MUNI_DSCR_MADS",
      sheetName: f.dsrfBalance.ref.sheet,
      category: "Indenture Reserve Compliance",
      title: "Debt Service Reserve Fund (DSRF) Funding Gate (Balance >= Requirement)",
      expectedValue: f.dsrfRequirement.value,
      actualValue: f.dsrfBalance.value,
      variance: diff,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `DSRF Balance ${formatSovereignMuniMoney(f.dsrfBalance.value, currency)} fully funds the ${formatSovereignMuniMoney(f.dsrfRequirement.value, currency)} indenture requirement.`
        : `DSRF DEFICIENCY: DSRF Balance ${formatSovereignMuniMoney(f.dsrfBalance.value, currency)} is ${formatSovereignMuniMoney(Math.abs(diff), currency)} below the ${formatSovereignMuniMoney(f.dsrfRequirement.value, currency)} indenture requirement!`,
      refs: [f.dsrfBalance.ref, f.dsrfRequirement.ref],
    });
  }

  // ── 5. GASB 68 Unfunded Pension Liability (NPL) & OPEB Fixed-Cost Burden ────
  let effNpl = f.netPensionLiability?.value;
  if (f.totalPensionLiability !== undefined && f.pensionPlanAssets !== undefined) {
    const compNpl = f.totalPensionLiability.value - f.pensionPlanAssets.value;
    if (f.netPensionLiability !== undefined) {
      const diff = f.netPensionLiability.value - compNpl;
      const pass = Number.isFinite(compNpl) && Math.abs(diff) <= moneyTol;
      pushCheck({
        kind: "MUNI_PENSION_BURDEN",
        sheetName: f.netPensionLiability.ref.sheet,
        category: "GASB 68 Pension Liability",
        title: "GASB 68 Net Pension Liability Proof (TPL − Fiduciary Net Position)",
        expectedValue: Number.isFinite(compNpl) ? compNpl : undefined,
        actualValue: f.netPensionLiability.value,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Net Pension Liability ${formatSovereignMuniMoney(f.netPensionLiability.value, currency)} equals TPL − Plan Fiduciary Net Position.`
          : `Net Pension Liability ${formatSovereignMuniMoney(f.netPensionLiability.value, currency)} disagrees with TPL − Plan Assets (${formatSovereignMuniMoney(compNpl, currency)}).`,
        refs: [f.totalPensionLiability.ref, f.pensionPlanAssets.ref, f.netPensionLiability.ref],
      });
    } else {
      effNpl = compNpl;
    }
  }

  let effFundedPct = f.pensionFundedRatioPct?.value;
  if (f.pensionPlanAssets !== undefined && f.totalPensionLiability !== undefined && f.totalPensionLiability.value > 0) {
    const compFunded = (f.pensionPlanAssets.value / f.totalPensionLiability.value) * 100;
    if (f.pensionFundedRatioPct !== undefined) {
      const alignedFunded = alignUnformattedPct(f.pensionFundedRatioPct, compFunded, f.pensionFundedRatioPct.label);
      effFundedPct = alignedFunded;
      const diff = alignedFunded - compFunded;
      const pass = Number.isFinite(compFunded) && Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "MUNI_PENSION_BURDEN",
        sheetName: f.pensionFundedRatioPct.ref.sheet,
        category: "GASB 68 Pension Liability",
        title: "Pension Funded Ratio (%) Reconciliation (Plan Assets / TPL)",
        expectedValue: Number.isFinite(compFunded) ? compFunded : undefined,
        actualValue: alignedFunded,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Pension Funded Ratio ${alignedFunded.toFixed(2)}% reconciles to Plan Assets / TPL (${compFunded.toFixed(2)}%).`
          : `Reported Pension Funded Ratio ${alignedFunded.toFixed(2)}% disagrees with computed ${compFunded.toFixed(2)}%.`,
        refs: [f.pensionPlanAssets.ref, f.totalPensionLiability.ref, f.pensionFundedRatioPct.ref],
      });
    } else {
      effFundedPct = compFunded;
    }
  }
  if (effFundedPct !== undefined) {
    const crit = effFundedPct < 50 - 1e-6;
    const watch = !crit && effFundedPct < minFundedPct - 1e-6;
    if (crit) criticalBreach = true;
    pushCheck({
      kind: "MUNI_PENSION_BURDEN",
      sheetName: f.pensionFundedRatioPct?.ref.sheet ?? f.totalPensionLiability?.ref.sheet ?? primarySheetName,
      category: "GASB 68 Pension Liability",
      title: `GASB 68 Pension Funded Status Gate (>= ${minFundedPct.toFixed(1)}%)`,
      expectedValue: minFundedPct,
      actualValue: effFundedPct,
      variance: effFundedPct - minFundedPct,
      unit: "PCT",
      status: crit ? "FAIL" : watch ? "WARNING" : "PASS",
      detail: crit
        ? `SEVERE PENSION DISTRESS: Funded Ratio is only ${effFundedPct.toFixed(1)}% (< 50% insolvency danger threshold) — high risk of GASB 68 crossover discount-rate downgrade!`
        : watch
          ? `Underfunded Pension Plan (${effFundedPct.toFixed(1)}% < ${minFundedPct.toFixed(1)}% institutional target).`
          : `Pension Funded Ratio (${effFundedPct.toFixed(1)}%) meets or exceeds the ${minFundedPct.toFixed(1)}% target.`,
      refs: [f.pensionFundedRatioPct?.ref, f.pensionPlanAssets?.ref, f.totalPensionLiability?.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
    });
  }

  // Total Adjusted Debt = Gross Public Debt + max(0, NPL) + Unfunded OPEB (Moody's zero-floor convention!)
  if (effGrossDebt !== undefined && effNpl !== undefined && f.totalAdjustedDebt !== undefined) {
    const opeb = f.unfundedOpebLiability?.value ?? 0;
    const expAdj = effGrossDebt + Math.max(0, effNpl) + opeb;
    const diff = f.totalAdjustedDebt.value - expAdj;
    const pass = Number.isFinite(expAdj) && Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "MUNI_PENSION_BURDEN",
      sheetName: f.totalAdjustedDebt.ref.sheet,
      category: "Adjusted Debt & Fixed Costs",
      title: "Total Adjusted Debt Bridge (Direct Debt + max(0, NPL) + Unfunded OPEB)",
      expectedValue: Number.isFinite(expAdj) ? expAdj : undefined,
      actualValue: f.totalAdjustedDebt.value,
      variance: Number.isFinite(diff) ? diff : undefined,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Total Adjusted Debt ${formatSovereignMuniMoney(f.totalAdjustedDebt.value, currency)} reconciles to Gross Debt + max(0, NPL)${opeb !== 0 ? " + Unfunded OPEB" : ""}.`
        : `Total Adjusted Debt ${formatSovereignMuniMoney(f.totalAdjustedDebt.value, currency)} disagrees with Gross Debt + max(0, NPL) + OPEB (${formatSovereignMuniMoney(expAdj, currency)} — Moody's zero-floor excludes negative Net Pension Assets from reducing bonded debt).`,
      refs: [f.grossPublicDebt?.ref, f.netPensionLiability?.ref, f.unfundedOpebLiability?.ref, f.totalAdjustedDebt.ref].filter(
        (r): r is SovereignMuniCellRef => Boolean(r),
      ),
    });
  }

  // Fixed-Cost Burden (%) = (Annual Debt Service + Pension Contribution + OPEB Contribution) / Total Revenues
  let effFixedCostPct = f.fixedCostBurdenPct?.value;
  if (effAnnualDs !== undefined && (f.pensionContribution !== undefined || f.opebContribution !== undefined) && f.totalRevenues !== undefined && f.totalRevenues.value > 0) {
    const totalFixed = effAnnualDs + (f.pensionContribution?.value ?? 0) + (f.opebContribution?.value ?? 0);
    const compFixedPct = (totalFixed / f.totalRevenues.value) * 100;
    if (f.fixedCostBurdenPct !== undefined) {
      const alignedFc = alignUnformattedPct(f.fixedCostBurdenPct, compFixedPct, f.fixedCostBurdenPct.label);
      effFixedCostPct = alignedFc;
      const diff = alignedFc - compFixedPct;
      const pass = Number.isFinite(compFixedPct) && Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "MUNI_PENSION_BURDEN",
        sheetName: f.fixedCostBurdenPct.ref.sheet,
        category: "Adjusted Debt & Fixed Costs",
        title: "Fixed-Cost Burden (%) Proof ((Debt Service + Pension + OPEB) / Revenues)",
        expectedValue: Number.isFinite(compFixedPct) ? compFixedPct : undefined,
        actualValue: alignedFc,
        variance: Number.isFinite(diff) ? diff : undefined,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Fixed-Cost Burden ${alignedFc.toFixed(2)}% reconciles to (Debt Service + Pension + OPEB) / Total Revenues.`
          : `Reported Fixed-Cost Burden ${alignedFc.toFixed(2)}% disagrees with computed ${compFixedPct.toFixed(2)}%.`,
        refs: [f.annualDebtService?.ref, f.pensionContribution?.ref, f.opebContribution?.ref, f.totalRevenues.ref, f.fixedCostBurdenPct.ref].filter(
          (r): r is SovereignMuniCellRef => Boolean(r),
        ),
      });
    } else {
      effFixedCostPct = compFixedPct;
    }
  }
  if (effFixedCostPct !== undefined) {
    const severe = effFixedCostPct > 30 + 1e-6;
    const watch = !severe && effFixedCostPct > 20 + 1e-6;
    if (severe) criticalBreach = true;
    pushCheck({
      kind: "MUNI_PENSION_BURDEN",
      sheetName: f.fixedCostBurdenPct?.ref.sheet ?? f.pensionContribution?.ref.sheet ?? primarySheetName,
      category: "Adjusted Debt & Fixed Costs",
      title: "Moody's Municipal Fixed-Cost Burden Gate (<= 20.0% of Revenues)",
      expectedValue: 20.0,
      actualValue: effFixedCostPct,
      variance: effFixedCostPct - 20.0,
      unit: "PCT",
      status: severe ? "FAIL" : watch ? "WARNING" : "PASS",
      detail: severe
        ? `SEVERE FIXED-COST CROWD-OUT: Debt Service + Pension + OPEB consumes ${effFixedCostPct.toFixed(1)}% of revenues (> 30%)!`
        : watch
          ? `Elevated Fixed-Cost Burden (${effFixedCostPct.toFixed(1)}% > 20% budget flexibility threshold).`
          : `Fixed-Cost Burden (${effFixedCostPct.toFixed(1)}% of revenues) preserves strong operating budget flexibility.`,
      refs: [f.fixedCostBurdenPct?.ref, f.annualDebtService?.ref, f.pensionContribution?.ref].filter((r): r is SovereignMuniCellRef => Boolean(r)),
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
      metrics: { currency, muniScore: 0, muniGrade: "F" },
      bondSchedule,
      checks: [],
      warnings: [...warnings, "Insufficient Sovereign/Municipal DSA or GASB 68 pension metrics to run deterministic proofs."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  let score = Math.max(0, Math.min(100, Math.round(100 - failCount * 16 - warningCount * 6)));
  if (criticalBreach) score = Math.min(score, 40);
  const muniGrade: SovereignMuniMetrics["muniGrade"] =
    score >= 95 ? "A+" : score >= 88 ? "A" : score >= 78 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  const overallStatus: SovereignMuniAuditReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const metrics: SovereignMuniMetrics = {
    currency,
    nominalGdp: f.nominalGdp?.value,
    nominalGdpGrowthPct: f.nominalGdpGrowthPct?.value,
    totalRevenues: f.totalRevenues?.value,
    totalExpenditures: f.totalExpenditures?.value,
    nonInterestExpenditures: f.nonInterestExpenditures?.value,
    interestExpense: f.interestExpense?.value,
    fiscalBalance: effFiscalBal,
    fiscalBalancePctGdp: effFiscalPctGdp,
    primaryBalance: effPrimaryBal,
    primaryBalancePctGdp: effPrimaryPctGdp,
    unassignedFundBalance: f.unassignedFundBalance?.value,
    unassignedFundBalancePct: effFundBalPct,
    grossPublicDebt: effGrossDebt,
    unrestrictedReserves: f.unrestrictedReserves?.value,
    netPublicDebt: f.netPublicDebt?.value,
    debtToGdpPct: effDebtGdpPct,
    debtToRevenuePct: effDebtRevPct,
    effectiveInterestRatePct: effRatePct,
    debtStabilizingPrimaryPct: effDebtStabPrimary,
    interestBurdenPct: effInterestBurden,
    fxExternalDebt: f.fxExternalDebt?.value,
    fxDebtSharePct: effFxShare,
    maturingPrincipal: f.maturingPrincipal?.value,
    grossFinancingNeed: effGfn,
    gfnPctGdp: effGfnPctGdp,
    grossPledgedRevenues: f.grossPledgedRevenues?.value,
    omOperatingExpenses: f.omOperatingExpenses?.value,
    netPledgedRevenues: effNetPledged,
    annualDebtService: effAnnualDs,
    mads: f.mads?.value,
    dscr: effDscr,
    madsCoverage: effMadsCov,
    dsrfBalance: f.dsrfBalance?.value,
    dsrfRequirement: f.dsrfRequirement?.value,
    totalPensionLiability: f.totalPensionLiability?.value,
    pensionPlanAssets: f.pensionPlanAssets?.value,
    netPensionLiability: effNpl,
    pensionFundedRatioPct: effFundedPct,
    unfundedOpebLiability: f.unfundedOpebLiability?.value,
    totalAdjustedDebt: f.totalAdjustedDebt?.value,
    pensionContribution: f.pensionContribution?.value,
    opebContribution: f.opebContribution?.value,
    fixedCostBurdenPct: effFixedCostPct,
    muniScore: score,
    muniGrade,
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
    bondSchedule,
    checks,
    warnings,
  };
}

function escapeMd(s: string): string {
  return s
    .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\r?\n/g, " ")
    .replace(/([\\|`*_{}[\]()#+\-!<>])/g, "\\$1");
}

export function renderSovereignMuniDsaMarkdown(
  report: SovereignMuniAuditReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fmtM = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? formatSovereignMuniMoney(v, ccy) : "—");
  const fmtP = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fmtX = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}×` : "—");

  const lines: string[] = [
    "# Crossfoot Institutional Sovereign & Municipal Credit, DSA & GASB 68 Pension Audit Memo",
    "",
    `- **Engine Version:** v${report.version}`,
    `- **Source:** ${escapeMd(report.sourceName)}`,
    ...(engagement?.clientName ? [`- **Issuer / Municipality:** ${escapeMd(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Fiscal Period:** ${escapeMd(engagement.engagementPeriod)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** — Sovereign/Muni Credit Score **${m.muniScore}/100 (${m.muniGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Sovereign DSA, MADS Coverage & GASB 68 Pension Metrics (${ccy})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Gross Public Debt / Net Public Debt | ${fmtM(m.grossPublicDebt)} / ${fmtM(m.netPublicDebt)} |`,
    `| Debt-to-GDP / Debt-to-Revenue | ${fmtP(m.debtToGdpPct)} / ${fmtP(m.debtToRevenuePct)} |`,
    `| Fiscal Balance / Primary Balance (% GDP) | ${fmtM(m.fiscalBalance)} (${fmtP(m.fiscalBalancePctGdp)}) / ${fmtM(m.primaryBalance)} (${fmtP(m.primaryBalancePctGdp)}) |`,
    `| IMF Debt-Stabilizing Primary Balance / Interest Burden | ${fmtP(m.debtStabilizingPrimaryPct)} / ${fmtP(m.interestBurdenPct)} |`,
    `| Revenue Bond DSCR / MADS Coverage | ${fmtX(m.dscr)} / ${fmtX(m.madsCoverage)} |`,
    `| GASB 68 Net Pension Liability / Funded Ratio / Fixed Costs | ${fmtM(m.netPensionLiability)} / ${fmtP(m.pensionFundedRatioPct)} / ${fmtP(m.fixedCostBurdenPct)} |`,
    "",
  ];

  if (report.bondSchedule.length > 0) {
    lines.push(`## Sovereign / Municipal Bond Maturity Schedule (${report.bondSchedule.length} Series)`, "");
    lines.push("| Series | Pledge | Par Outstanding | Coupon | Maturity | Annual Debt Service | DSCR |");
    lines.push("| --- | --- | --- | --- | --- | --- | --- |");
    for (const br of report.bondSchedule) {
      lines.push(
        `| ${escapeMd(br.seriesName)} | ${escapeMd(br.pledgeType ?? "—")} | ${fmtM(br.parOutstanding)} | ${fmtP(br.couponPct)} | ${br.maturityYear ?? "—"} | ${fmtM(br.annualDebtService)} | ${fmtX(br.dscr)} |`,
      );
    }
    lines.push("");
  }

  lines.push(`## Deterministic Audit Proofs (${report.checks.length} Checks)`, "");
  lines.push("| ID | Category | Proof | Expected | Actual | Status | Cells | Detail |");
  lines.push("| --- | --- | --- | --- | --- | --- | --- | --- |");
  for (const c of report.checks) {
    const fmtVal = (v: number | undefined) => {
      if (v === undefined || !Number.isFinite(v)) return "—";
      if (c.unit === "PCT") return `${v.toFixed(2)}%`;
      if (c.unit === "MULT") return `${v.toFixed(2)}×`;
      return formatSovereignMuniMoney(v, c.currency || ccy);
    };
    const refs = Array.from(new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`)))).join(", ");
    lines.push(
      `| ${c.id} | ${escapeMd(c.category)} | ${escapeMd(c.title)} | ${escapeMd(fmtVal(c.expectedValue))} | ${escapeMd(fmtVal(c.actualValue))} | **${c.status}** | ${escapeMd(refs || "—")} | ${escapeMd(c.detail)} |`,
    );
  }
  lines.push("");

  if (report.warnings.length > 0) {
    lines.push("## Scope Notes & Warnings", "");
    for (const w of report.warnings) lines.push(`- ${escapeMd(w)}`);
    lines.push("");
  }

  return lines.join("\n");
}
