/**
 * Crossfoot v14.0.0 — Enterprise Platform Super-Engine #18:
 * Institutional Convertible Bond Arbitrage, Parity, Conversion Premium,
 * Soft-Call / Make-Whole Fundamental Change Ratchet, Capped Call & Greeks Engine
 *
 * Deterministic, zero-upload verification of Convertible Bond / CB-Arb & ECM models:
 *  1. Conversion Ratio, Parity Value, Conversion Premium ($ & %), % of Par Quote Normalization,
 *     Bond Floor (Fractional-Tenor Straight Debt PV), No-Arbitrage Lower Bound, Current Yield & Breakeven
 *  2. Soft-Call Trigger Price (e.g. 130% × Conversion Price), Make-Whole Fundamental Change Ratchet
 *     (Base Ratio + Additional Shares = Total Ratio; Effective Conversion Price; Full-Sheet & PDF Ratchet Table)
 *     & Capped Call / Call Spread Overlay (Effective Cap Premium & Net Proceeds)
 *  3. Convertible Arbitrage Delta-Neutral Hedge (Short Shares = Bonds × Ratio × Delta),
 *     Short Proceeds, Coupon + Short Rebate − Short Dividend − Financing = Net Annual Carry,
 *     Greeks Bounds (0 <= Delta <= 1, Gamma >= 0, Vega >= 0, Implied Vol > 0) & Theoretical Cheapness
 *  4. Fail-Closed Formula Error Gate (zero false positives on generic corporate/IPO/put-option sheets),
 *     Hidden-Sheet Isolation, Currency-Guarded Multi-Sheet & Multi-Page PDF Parity
 */

import { detectRowScaleOverride, detectScaleBanner, parseFinancialNumber } from "./decimal.ts";
import {
  CROSSFOOT_VERSION,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export interface ConvertibleArbCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type ConvertibleArbCheckKind =
  | "CB_EVAL_ERROR"
  | "CB_PARITY_PREMIUM"
  | "CB_CALL_RATCHET"
  | "CB_GREEKS_HEDGE";

export interface ConvertibleArbAuditCheck {
  id: string;
  kind: ConvertibleArbCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "RATIO" | "SHARES" | "YEARS" | "PRICE";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: ConvertibleArbCellRef[];
}

export interface ConvertibleRatchetRow {
  tierLabel: string;
  col: number;
  stockPrice?: number;
  additionalShares?: number;
  totalConversionRatio?: number;
  ratchetValue?: number;
}

export interface ConvertibleArbMetrics {
  currency: string;
  parFaceValue?: number;
  totalIssueSize?: number;
  stockPrice?: number;
  conversionPrice?: number;
  conversionRatio?: number;
  parityValue?: number;
  parityPctOfPar?: number;
  bondPrice?: number;
  conversionPremiumDollars?: number;
  conversionPremiumPct?: number;
  couponRatePct?: number;
  annualCouponPerBond?: number;
  maturityYears?: number;
  riskFreeRatePct?: number;
  creditSpreadPct?: number;
  straightCreditYieldPct?: number;
  bondFloorValue?: number;
  investmentPremiumPct?: number;
  currentYieldPct?: number;
  stockDividendPerShare?: number;
  stockDividendYieldPct?: number;
  yieldAdvantagePct?: number;
  breakevenYears?: number;
  softCallTriggerPct?: number;
  softCallTriggerPrice?: number;
  makeWholeAddShares?: number;
  ratchetTotalRatio?: number;
  ratchetEffectiveConvPrice?: number;
  ratchetValue?: number;
  cappedCallCapPrice?: number;
  cappedCallEffectivePremiumPct?: number;
  cappedCallCost?: number;
  underwritingFees?: number;
  netProceeds?: number;
  delta?: number;
  gamma?: number;
  vega?: number;
  impliedVolPct?: number;
  theoreticalValue?: number;
  cheapnessDollars?: number;
  shortSharesPerBond?: number;
  totalShortShares?: number;
  shortSaleProceeds?: number;
  shortRebateRatePct?: number;
  annualCouponIncome?: number;
  annualShortRebateIncome?: number;
  annualShortDividendOutflow?: number;
  annualFinancingCost?: number;
  netAnnualCarry?: number;
  netCarryPct?: number;
  convArbScore: number;
  convArbGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface ConvertibleArbInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface ConvertibleArbOptions {
  maxConvPremiumPct?: number;
  maxImpliedVolPct?: number;
  minCarryPct?: number;
  materiality?: number;
  currency?: string;
}

export interface ConvertibleArbReport {
  engine: string;
  version: string;
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: ConvertibleArbMetrics;
  ratchetSchedule: ConvertibleRatchetRow[];
  checks: ConvertibleArbAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

const CCY_SYMBOLS: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  JPY: "¥",
  CNY: "¥",
  RMB: "¥",
  CAD: "C$",
  AUD: "A$",
  NZD: "NZ$",
  CHF: "CHF ",
  INR: "₹",
  KRW: "₩",
  SEK: "SEK ",
  NOK: "NOK ",
  DKK: "DKK ",
  HKD: "HK$",
  SGD: "S$",
  ZAR: "R",
  BRL: "R$",
  MXN: "MX$",
  TWD: "NT$",
  PLN: "PLN ",
  AED: "AED ",
  SAR: "SAR ",
};

const EXCEL_ERR_RE = /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|ERR!)$/i;

// RT130-16: Strictly sanitize untrusted currency codes (ISO-4217 uppercase letters only, max 8 chars, fallback USD)!
function sanitizeCurrency(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const cleaned = raw.replace(/[^A-Za-z]/g, "").toUpperCase().slice(0, 8);
  return cleaned.length >= 2 ? cleaned : undefined;
}

function ccySym(ccy: string): string {
  const safe = sanitizeCurrency(ccy) ?? "USD";
  return CCY_SYMBOLS[safe] ?? `${safe} `;
}

function cleanZero(n: number, eps = 1e-9): number {
  return Math.abs(n) < eps ? 0 : n;
}

export function formatConvertibleArbMoney(v: number, ccy: string): string {
  if (!Number.isFinite(v)) return "—";
  const n = cleanZero(v, 1e-4);
  const sign = n < 0 ? "-" : "";
  const abs = Math.abs(n);
  const sym = ccySym(ccy);
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(2)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

// RT130-20: Currency-aware per-bond / per-share PRICE formatter with thousands separators!
export function formatConvertibleArbPrice(v: number, ccy: string): string {
  if (!Number.isFinite(v)) return "—";
  const n = cleanZero(v, 1e-6);
  const sign = n < 0 ? "-" : "";
  const sym = ccySym(ccy);
  const formatted = Math.abs(n).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  return `${sign}${sym}${formatted}`;
}

export function formatConvertibleArbShares(v: number): string {
  if (!Number.isFinite(v)) return "—";
  const n = cleanZero(v, 1e-6);
  const sign = n < 0 ? "-" : "";
  const abs = Math.abs(n);
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M sh`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(2)}K sh`;
  return `${sign}${abs.toFixed(4)} sh`;
}

function fmtVal(v: number | undefined, unit: ConvertibleArbAuditCheck["unit"], ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const n = cleanZero(v);
  if (unit === "MONEY") return formatConvertibleArbMoney(n, ccy);
  if (unit === "PRICE") return formatConvertibleArbPrice(n, ccy);
  if (unit === "PCT") return `${n.toFixed(2)}%`;
  if (unit === "SHARES") return formatConvertibleArbShares(n);
  if (unit === "YEARS") return `${n.toFixed(2)}y`;
  return `${n.toFixed(4)}`;
}

function detectCurrency(text: string): string | undefined {
  if (/(?<![A-Za-z])US\$|\bUSD\b/i.test(text)) return "USD";
  if (/(?<![A-Za-z])NZ\$|\bNZD\b/i.test(text)) return "NZD";
  if (/(?<![A-Za-z])HK\$|\bHKD\b/i.test(text)) return "HKD";
  if (/(?<![A-Za-z])MX\$|\bMXN\b/i.test(text)) return "MXN";
  if (/(?<![A-Za-z])NT\$|\bTWD\b/i.test(text)) return "TWD";
  if (/(?<![A-Za-z])C\$|\bCAD\b/.test(text)) return "CAD";
  if (/(?<![A-Za-z])A\$|\bAUD\b/.test(text)) return "AUD";
  if (/(?<![A-Za-z])S\$|\bSGD\b/.test(text)) return "SGD";
  if (/(?<![A-Za-z])R\$|\bBRL\b/.test(text)) return "BRL";
  if (/\bEUR\b|€/.test(text)) return "EUR";
  if (/\bGBP\b|£/.test(text)) return "GBP";
  if (/\bJPY\b|¥/.test(text)) return "JPY";
  if (/\bCHF\b/.test(text)) return "CHF";
  if (/\bINR\b|₹/.test(text)) return "INR";
  if (/\bKRW\b|₩/.test(text)) return "KRW";
  if (/\b(?:SEK|NOK|DKK|PLN|ZAR|AED|SAR|CNY|RMB)\b/.test(text)) {
    const m = /\b(SEK|NOK|DKK|PLN|ZAR|AED|SAR|CNY|RMB)\b/.exec(text);
    return m ? m[1]!.toUpperCase() : undefined;
  }
  if (/(?<![A-Za-z])\$/.test(text)) return "USD";
  return undefined;
}

function detectBannerScaleFromCells(titleCells: string[]): number | undefined {
  for (const raw of titleCells) {
    const t = raw.trim();
    if (!t || t.length > 140) continue;
    const lower = t.toLowerCase();
    if (/\b(?:thousands?|millions?|billions?)\s+of\b/.test(lower)) continue;
    const fromCore = Number(detectScaleBanner(t));
    if (fromCore > 1) return fromCore;
    if (/\(\s*(?:(?:us|c|a|nz|hk|s|mx|nt|r)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|inr|hkd|sgd|krw|mxn|brl|twd)?\s*(?:in\s+)?(?:billions?|bn|b)\s*\)|\bin\s+billions?\b/i.test(lower)) {
      return 1e9;
    }
    if (/\(\s*(?:(?:us|c|a|nz|hk|s|mx|nt|r)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|inr|hkd|sgd|krw|mxn|brl|twd)?\s*(?:in\s+)?(?:millions?|mm|m)\s*\)|\bin\s+millions?\b/i.test(lower)) {
      return 1e6;
    }
    if (/\(\s*(?:(?:us|c|a|nz|hk|s|mx|nt|r)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|inr|hkd|sgd|krw|mxn|brl|twd)?\s*(?:in\s+)?(?:thousands?|'?000'?s?|k)\s*\)|\bin\s+thousands?\b/i.test(lower)) {
      return 1e3;
    }
  }
  return undefined;
}

// RT130-15: Strip quoted literals ("%") and backslash-escaped chars (\%) before testing Excel numFmt for real % scaling!
function isRealPercentNumFmt(numFmt: string | undefined): boolean {
  if (!numFmt) return false;
  const stripped = numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return /%/.test(stripped);
}

interface CellNumMeta {
  value: number;
  isPctFmt: boolean;
  wasPctText: boolean;
  wasBpsText: boolean;
}

// RT130-15: Never fall back to stale cachedValue when evaluatedValue is non-finite (Infinity/-Infinity/NaN)!
function cellNumMeta(cell: XlsxCellModel | undefined): CellNumMeta | undefined {
  if (!cell) return undefined;
  const numFmtPct = isRealPercentNumFmt(cell.numFmt);
  if (typeof cell.evaluatedValue === "number") {
    if (!Number.isFinite(cell.evaluatedValue)) return undefined;
    return { value: cell.evaluatedValue, isPctFmt: numFmtPct, wasPctText: false, wasBpsText: false };
  }
  if (typeof cell.cachedValue === "number") {
    if (!Number.isFinite(cell.cachedValue)) return undefined;
    return { value: cell.cachedValue, isPctFmt: numFmtPct, wasPctText: false, wasBpsText: false };
  }
  const strVal =
    typeof cell.evaluatedValue === "string"
      ? cell.evaluatedValue.trim()
      : typeof cell.cachedValue === "string"
        ? cell.cachedValue.trim()
        : "";
  if (strVal && !EXCEL_ERR_RE.test(strVal)) {
    const p = parseFinancialNumber(strVal, { allowYearLikeNumber: true });
    if (p) {
      const val = Number(p.displayedValueMicro) / 1_000_000;
      const scaled = Number(p.valueMicro) / 1_000_000;
      if (p.isPercent || /%/.test(strVal)) return { value: val, isPctFmt: false, wasPctText: true, wasBpsText: false };
      if (p.isBps || /\bbps\b|\bbasis\s*points?\b/i.test(strVal)) return { value: val, isPctFmt: false, wasPctText: false, wasBpsText: true };
      return { value: scaled, isPctFmt: numFmtPct, wasPctText: false, wasBpsText: false };
    }
  }
  return undefined;
}

function cellText(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  if (typeof cell.evaluatedValue === "string") return cell.evaluatedValue.trim();
  if (typeof cell.cachedValue === "string") return cell.cachedValue.trim();
  return "";
}

function colToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const rem = (c - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out;
}

interface ExtractedItem {
  value: number;
  rawValue: number;
  ref: ConvertibleArbCellRef;
  isPctFormatted?: boolean;
  wasPctText?: boolean;
  isBps?: boolean;
}

const SCALAR_KEYS = [
  "parFaceValue",
  "totalIssueSize",
  "stockPrice",
  "conversionPrice",
  "conversionRatio",
  "parityValue",
  "parityPctOfPar",
  "bondPrice",
  "bondPricePctOfPar",
  "conversionPremiumDollars",
  "conversionPremiumPct",
  "couponRatePct",
  "annualCouponPerBond",
  "maturityYears",
  "riskFreeRatePct",
  "creditSpreadPct",
  "straightCreditYieldPct",
  "bondFloorValue",
  "bondFloorPctOfPar",
  "investmentPremiumPct",
  "currentYieldPct",
  "stockDividendPerShare",
  "stockDividendYieldPct",
  "yieldAdvantagePct",
  "breakevenYears",
  "softCallTriggerPct",
  "softCallTriggerPrice",
  "makeWholeAddShares",
  "ratchetTotalRatio",
  "ratchetEffectiveConvPrice",
  "ratchetValue",
  "cappedCallCapPrice",
  "cappedCallEffectivePremiumPct",
  "cappedCallCost",
  "underwritingFees",
  "netProceeds",
  "delta",
  "gamma",
  "vega",
  "impliedVolPct",
  "theoreticalValue",
  "cheapnessDollars",
  "shortSharesPerBond",
  "totalShortShares",
  "shortSaleProceeds",
  "shortRebateRatePct",
  "annualCouponIncome",
  "annualShortRebateIncome",
  "annualShortDividendOutflow",
  "annualFinancingCost",
  "netAnnualCarry",
  "netCarryPct",
] as const;

type ScalarKey = (typeof SCALAR_KEYS)[number];

// RT130-08: Require at least one convertible-bond-specific anchor key so generic corporate / IPO / put-option sheets return INCOMPLETE!
const CONVERTIBLE_ANCHOR_KEYS: ReadonlySet<ScalarKey> = new Set([
  "conversionPrice",
  "conversionRatio",
  "parityValue",
  "parityPctOfPar",
  "conversionPremiumDollars",
  "conversionPremiumPct",
  "bondPrice",
  "bondPricePctOfPar",
  "bondFloorValue",
  "bondFloorPctOfPar",
  "softCallTriggerPct",
  "softCallTriggerPrice",
  "makeWholeAddShares",
  "ratchetTotalRatio",
  "ratchetEffectiveConvPrice",
  "ratchetValue",
  "cappedCallCapPrice",
  "cappedCallEffectivePremiumPct",
  "cappedCallCost",
  "shortSharesPerBond",
]);

const PCT_KEYS = new Set<ScalarKey>([
  "parityPctOfPar",
  "bondPricePctOfPar",
  "bondFloorPctOfPar",
  "conversionPremiumPct",
  "couponRatePct",
  "riskFreeRatePct",
  "creditSpreadPct",
  "straightCreditYieldPct",
  "investmentPremiumPct",
  "currentYieldPct",
  "stockDividendYieldPct",
  "yieldAdvantagePct",
  "softCallTriggerPct",
  "cappedCallEffectivePremiumPct",
  "impliedVolPct",
  "shortRebateRatePct",
  "netCarryPct",
]);

// Core rate keys used for sheet-level decimal-vs-percentage-point convention voting (excludes IV/ConvPrem/Parity/Quotes which can exceed 1.0 in decimal!)
const VOTE_RATE_KEYS = new Set<ScalarKey>([
  "couponRatePct",
  "riskFreeRatePct",
  "creditSpreadPct",
  "straightCreditYieldPct",
  "currentYieldPct",
  "stockDividendYieldPct",
  "yieldAdvantagePct",
  "shortRebateRatePct",
  "netCarryPct",
]);

const DEAL_MONEY_KEYS = new Set<ScalarKey>([
  "totalIssueSize",
  "cappedCallCost",
  "underwritingFees",
  "netProceeds",
  "shortSaleProceeds",
  "annualCouponIncome",
  "annualShortRebateIncome",
  "annualShortDividendOutflow",
  "annualFinancingCost",
  "netAnnualCarry",
]);

const UNSCALED_KEYS = new Set<ScalarKey>([
  ...PCT_KEYS,
  "parFaceValue",
  "stockPrice",
  "conversionPrice",
  "conversionRatio",
  "parityValue",
  "bondPrice",
  "conversionPremiumDollars",
  "annualCouponPerBond",
  "maturityYears",
  "bondFloorValue",
  "stockDividendPerShare",
  "breakevenYears",
  "softCallTriggerPrice",
  "makeWholeAddShares",
  "ratchetTotalRatio",
  "ratchetEffectiveConvPrice",
  "ratchetValue",
  "cappedCallCapPrice",
  "delta",
  "gamma",
  "vega",
  "theoreticalValue",
  "cheapnessDollars",
  "shortSharesPerBond",
  "totalShortShares",
]);

interface ExtractedConvData {
  sheetName: string;
  currency: string;
  scale: number;
  currencyExplicit: boolean;
  evalErrors: Array<{ sheet: string; address: string; code: string; formula?: string }>;
  items: Partial<Record<ScalarKey, ExtractedItem>>;
  ratchetSchedule: ConvertibleRatchetRow[];
  ratchetRefs: Map<string, ConvertibleArbCellRef>;
}

// RT130-07: Smarter rate-convention normalization preventing IV>1.0, sub-1% coupons, and busted parity <0.5 from 100x corruption!
function normalizeAllPctItems(items: Partial<Record<ScalarKey, ExtractedItem>>): void {
  let pctPointVotes = 0;
  let decimalVotes = 0;
  for (const k of VOTE_RATE_KEYS) {
    const item = items[k];
    if (!item || item.isPctFormatted || item.wasPctText || item.isBps) continue;
    const a = Math.abs(item.rawValue);
    if (a > 1.0 && a < 50) pctPointVotes++;
    else if (a > 0 && a <= 0.25) decimalVotes++;
  }
  const sheetUsesPctPoints = pctPointVotes > decimalVotes;

  const par = items.parFaceValue?.value ?? 1000;
  const annCpn = items.annualCouponPerBond?.value;
  const parityVal = items.parityValue?.value;

  for (const k of PCT_KEYS) {
    const item = items[k];
    if (!item) continue;
    const raw = item.rawValue;
    if (item.isBps) {
      item.value = raw / 100;
      continue;
    }
    if (item.wasPctText) {
      item.value = raw;
      continue;
    }
    if (item.isPctFormatted) {
      item.value = raw * 100;
      continue;
    }
    if (k === "bondPricePctOfPar" || k === "bondFloorPctOfPar") {
      item.value = raw > 0 && raw <= 3.0 ? raw * 100 : raw;
      continue;
    }
    if (k === "softCallTriggerPct") {
      item.value = raw >= 0.5 && raw <= 3.0 ? raw * 100 : raw;
      continue;
    }
    if (k === "parityPctOfPar") {
      if (parityVal !== undefined && par > 0) {
        const expectedPct = (parityVal / par) * 100;
        if (Math.abs(raw * 100 - expectedPct) < Math.abs(raw - expectedPct)) {
          item.value = raw * 100;
          continue;
        }
      }
      item.value = raw > 0 && raw <= 3.0 ? raw * 100 : raw;
      continue;
    }
    // Cross-check unformatted couponRatePct against annualCouponPerBond / par when available (handles 0.75% mixed with numFmt "%"!)
    if (k === "couponRatePct" && annCpn !== undefined && par > 0) {
      const impliedPct = (annCpn / par) * 100;
      if (Math.abs(raw - impliedPct) < Math.abs(raw * 100 - impliedPct)) {
        item.value = raw;
        continue;
      }
      item.value = raw * 100;
      continue;
    }
    // Cross-check unformatted netCarryPct against netAnnualCarry / totalIssueSize when available!
    if (k === "netCarryPct" && items.netAnnualCarry && items.totalIssueSize && items.totalIssueSize.value > 0) {
      const impliedCarry = (items.netAnnualCarry.value / items.totalIssueSize.value) * 100;
      if (Math.abs(raw - impliedCarry) < Math.abs(raw * 100 - impliedCarry)) {
        item.value = raw;
        continue;
      }
      item.value = raw * 100;
      continue;
    }
    // For IV or Conversion Premium, if sibling rates voted decimal (decimalVotes > 0 && pctPointVotes === 0), scale values <= 3.0 by 100!
    if ((k === "impliedVolPct" || k === "conversionPremiumPct") && decimalVotes > 0 && pctPointVotes === 0 && raw > 0 && raw <= 3.0) {
      item.value = raw * 100;
      continue;
    }
    if (sheetUsesPctPoints) {
      item.value = raw;
    } else if (Math.abs(raw) > 0 && Math.abs(raw) <= 0.5) {
      item.value = raw * 100;
    } else {
      item.value = raw;
    }
  }
}

// RT130-01 + RT130-08: Support % of Par quotes for Bond Price / Bond Floor & block variance "EBITDA Delta" / generic false positives!
function classifyConvLabel(rawLabel: string): ScalarKey | null {
  const s = rawLabel.toLowerCase().replace(/\s+/g, " ").trim();
  if (!s || s.length < 3) return null;

  // 1. Make-Whole Ratchet & Soft-Call
  if (/\bsoft[\s-]*call\s*(?:trigger\s*)?(?:price|threshold\s*price)\b/.test(s)) return "softCallTriggerPrice";
  if (/\bsoft[\s-]*call\s*(?:trigger|threshold)(?:\s*(?:%|pct|ratio))?\b/.test(s)) return "softCallTriggerPct";
  if (/\b(?:make[\s-]*whole\s*)?additional\s*shares\b|\bratchet\s*add(?:itional)?\s*shares\b/.test(s)) return "makeWholeAddShares";
  if (/\b(?:effective\s*)?ratchet\s*conversion\s*price\b|\bmake[\s-]*whole\s*(?:effective\s*)?conversion\s*price\b/.test(s)) return "ratchetEffectiveConvPrice";
  if (/\b(?:total\s*)?ratchet\s*(?:conversion\s*)?ratio\b|\bmake[\s-]*whole\s*(?:total\s*)?(?:conversion\s*)?ratio\b/.test(s)) return "ratchetTotalRatio";
  if (/\b(?:make[\s-]*whole\s*)?ratchet\s*(?:parity\s*)?value\b/.test(s)) return "ratchetValue";

  // 2. Capped Call / Call Spread Overlay
  if (/\b(?:capped\s*call|call\s*spread)\s*(?:cap|upper\s*strike)\s*price\b/.test(s)) return "cappedCallCapPrice";
  if (/\b(?:capped\s*call\s*)?effective\s*conversion\s*premium\b|\beffective\s*cap\s*premium\b/.test(s)) return "cappedCallEffectivePremiumPct";
  if (/\b(?:capped\s*call|call\s*spread)\s*(?:cost|premium|purchase\s*price)\b/.test(s) && !/%|\bpct\b/.test(s)) return "cappedCallCost";
  if (/\b(?:underwriting|initial\s*purchaser)\s*(?:fees?|discount|commissions?)\b/.test(s) && !/%|\brate\b/.test(s)) return "underwritingFees";
  if (/\bnet\s*(?:convertible\s*|offering\s*)?proceeds\b/.test(s)) return "netProceeds";

  // 3. Arbitrage Carry, Short Hedge & Greeks (RT130-08: reject EBITDA/Revenue/Cash/Margin/YoY Delta!)
  if (/\bshort\s*shares\s*per\s*bond\b|\bhedge\s*ratio\s*(?:\(shares\)|shares\s*per\s*bond)\b/.test(s)) return "shortSharesPerBond";
  if (/\btotal\s*short\s*(?:hedge\s*)?shares\b|\bdelta[\s-]*neutral\s*short\s*shares\b/.test(s)) return "totalShortShares";
  if (/\bshort\s*(?:sale\s*)?proceeds\b/.test(s)) return "shortSaleProceeds";
  if (/\bshort\s*rebate\s*(?:rate|%|pct)\b/.test(s)) return "shortRebateRatePct";
  if (/\bannual\s*short\s*rebate(?:\s*income)?\b|\bshort\s*rebate\s*income\b/.test(s)) return "annualShortRebateIncome";
  if (/\b(?:annual\s*)?short\s*dividend\s*(?:outflow|cost|expense|payment)\b/.test(s)) return "annualShortDividendOutflow";
  if (/\b(?:annual\s*)?(?:repo|margin|hedge|bond)\s*financing\s*cost\b/.test(s)) return "annualFinancingCost";
  if (/\bannual\s*coupon\s*income\b|\btotal\s*annual\s*coupon\b/.test(s)) return "annualCouponIncome";
  if (/\bnet\s*(?:annual\s*)?(?:arb(?:itrage)?\s*)?carry\s*(?:\(?%\)?|pct|rate|yield)\b/.test(s)) return "netCarryPct";
  if (/\bnet\s*(?:annual\s*)?(?:arb(?:itrage)?\s*)?carry\b/.test(s) && !/%|\bpct\b|\brate\b|\byield\b/.test(s)) return "netAnnualCarry";
  if (/\b(?:theoretical\s*(?:bond\s*)?(?:value|price)|fair\s*(?:convertible\s*)?value|model\s*bond\s*price)\b/.test(s)) return "theoreticalValue";
  if (/\b(?:theoretical\s*)?(?:cheapness|richness|arb(?:itrage)?\s*edge)\b/.test(s) && !/%|\bpct\b/.test(s)) return "cheapnessDollars";
  if (/\bimplied\s*vol(?:atility)?\b/.test(s)) return "impliedVolPct";
  const VARIANCE_DELTA_RE = /\b(?:ebitda|revenue|sales|margin|cash|cost|opex|capex|nwc|eps|fcf|profit|income|yoy|qoq|mom|budget|plan|forecast|price|volume|headcount|arr|mrr)\b/;
  if (/\b(?:bond\s*|convertible\s*|hedge\s*)?delta\b/.test(s) && !/\bshort\b|\bshares\b|\bneutral\b/.test(s) && !VARIANCE_DELTA_RE.test(s)) return "delta";
  if (/\b(?:bond\s*|convertible\s*)?gamma\b/.test(s)) return "gamma";
  if (/\b(?:bond\s*|convertible\s*)?vega\b/.test(s)) return "vega";

  // 4. Core Convertible Terms, Parity, Premium, Bond Floor & Yields (RT130-01: % of par quotes!)
  if (/\b(?:par\s*(?:face\s*)?value|bond\s*par|face\s*value\s*per\s*bond|principal\s*per\s*bond)\b/.test(s)) return "parFaceValue";
  if (/\b(?:total\s*(?:convertible\s*)?issue\s*size|total\s*(?:convertible\s*)?notional|gross\s*(?:convertible\s*)?proceeds|aggregate\s*principal\s*amount)\b/.test(s)) return "totalIssueSize";
  if (/\b(?:underlying\s*)?(?:stock|share|reference)\s*price\b/.test(s) && !/\bconversion\b|\btrigger\b|\bcap\b/.test(s)) return "stockPrice";
  if (/\b(?:initial\s*|base\s*)?conversion\s*price\b/.test(s) && !/\bratchet\b|\beffective\b|\badjustment\b|\breset\b/.test(s)) return "conversionPrice";
  if (/\b(?:initial\s*|base\s*)?conversion\s*ratio\b/.test(s) && !/\bratchet\b|\btotal\b/.test(s)) return "conversionRatio";
  if (/\bparity\s*(?:%|pct)\s*(?:of\s*par)?\b|\bparity\s*\(%\)\b/.test(s)) return "parityPctOfPar";
  if (/\b(?:conversion\s*value|parity\s*(?:value)?)\b/.test(s) && !/%|\bpct\b|\bpremium\b/.test(s)) return "parityValue";
  if (/\bconversion\s*premium\b/.test(s) && /\(\s*(?:us\$|c\$|a\$|[$€£¥₹₩]|usd|eur|gbp)\s*\)|\bdollars?\b|\bamount\b|\$/i.test(s)) {
    return "conversionPremiumDollars";
  }
  if (/\bconversion\s*premium\b/.test(s)) return "conversionPremiumPct";
  if (/\b(?:investment\s*(?:value\s*)?premium|premium\s*over\s*(?:bond\s*)?floor)\b/.test(s)) return "investmentPremiumPct";
  if (/\b(?:bond\s*floor|straight\s*(?:debt|bond)\s*value)\b/.test(s) && /%|\bpct\b|\bof\s*par\b/.test(s)) return "bondFloorPctOfPar";
  if (/\b(?:bond\s*floor|straight\s*(?:debt|bond)\s*value|investment\s*value)\b/.test(s) && !/\bpremium\b|\badjustment\b/.test(s)) return "bondFloorValue";
  if (/\b(?:convertible\s*)?(?:market\s*)?bond\s*price\b/.test(s) && /%|\bpct\b|\bof\s*par\b/.test(s)) return "bondPricePctOfPar";
  if (/\b(?:convertible\s*)?(?:market\s*)?bond\s*price\b/.test(s) && !/\bdiscount\b|\badjustment\b/.test(s)) return "bondPrice";
  if (/\bannual\s*coupon\s*per\s*bond\b|\bcoupon\s*per\s*bond\b/.test(s)) return "annualCouponPerBond";
  if (/\b(?:convertible\s*)?coupon\s*(?:rate|%|pct)\b/.test(s)) return "couponRatePct";
  if (/\b(?:maturity|tenor|time\s*to\s*maturity)\s*(?:\(?years?\)?)?\b/.test(s)) return "maturityYears";
  if (/\b(?:risk[\s-]*free\s*rate|treasury\s*yield)\b/.test(s)) return "riskFreeRatePct";
  if (/\b(?:credit\s*spread|oas)\b/.test(s)) return "creditSpreadPct";
  if (/\b(?:straight\s*(?:credit|debt)\s*yield|credit\s*discount\s*rate)\b/.test(s)) return "straightCreditYieldPct";
  if (/\bcurrent\s*yield\b/.test(s)) return "currentYieldPct";
  if (/\b(?:annual\s*)?(?:stock\s*)?dividend\s*per\s*share\b/.test(s)) return "stockDividendPerShare";
  if (/\b(?:stock\s*)?dividend\s*yield\b/.test(s)) return "stockDividendYieldPct";
  if (/\byield\s*advantage\b/.test(s)) return "yieldAdvantagePct";
  if (/\b(?:income\s*)?(?:breakeven|payback)\s*(?:time|years?|period)\b/.test(s)) return "breakevenYears";

  return null;
}

// RT130-13: Exact fractional-period straight-debt bond floor PV (handles <0.5y stubs and 5.25y fractional tenors + overflow guard!)
function computeStraightBondFloor(par: number, couponPct: number, creditYieldPct: number, maturityYears: number): number | undefined {
  if (!Number.isFinite(par) || par <= 0 || !Number.isFinite(maturityYears) || maturityYears <= 0) return undefined;
  if (!Number.isFinite(creditYieldPct) || creditYieldPct <= -99) return undefined;
  const nExact = maturityYears * 2;
  const yHalf = creditYieldPct / 100 / 2;
  const cHalf = (par * (couponPct / 100)) / 2;
  if (Math.abs(yHalf) < 1e-12) {
    const pv = par + cHalf * nExact;
    return Number.isFinite(pv) ? pv : undefined;
  }
  const discPar = Math.pow(1 + yHalf, -nExact);
  if (!Number.isFinite(discPar)) return undefined;
  const pvCoupons = cHalf * ((1 - discPar) / yHalf);
  const pv = pvCoupons + par * discPar;
  return Number.isFinite(pv) ? pv : undefined;
}

function classifyRatchetRow(lower: string): keyof ConvertibleRatchetRow | null {
  if (/\b(?:stock|takeout|acquisition)\s*price\b/.test(lower)) return "stockPrice";
  if (/\b(?:make[\s-]*whole\s*)?additional\s*shares\b/.test(lower)) return "additionalShares";
  if (/\b(?:total\s*)?(?:ratchet\s*)?conversion\s*ratio\b/.test(lower)) return "totalConversionRatio";
  if (/\b(?:make[\s-]*whole\s*)?ratchet\s*value\b/.test(lower)) return "ratchetValue";
  return null;
}

function isTierHeader(s: string): boolean {
  return /^(?:tier\s*\d+|case\s*\d+|scenario\s*\d+|year\s*\d+|yr\.?\s*\d+|y\d+|t\d+|level\s*\d+|20\d{2})$/i.test(s.trim());
}

function parseExplicitShareScale(label: string): number {
  if (/\(\s*in\s+billions?\s*\)|\bbillions?\s*(?:of\s*)?shares?\b|\bb\s*sh(?:ares?)?\b/i.test(label)) return 1e9;
  if (/\(\s*in\s+millions?\s*\)|\bmillions?\s*(?:of\s*)?shares?\b|\bm\s*sh(?:ares?)?\b|\(mm?\)/i.test(label)) return 1e6;
  if (/\(\s*in\s+thousands?\s*\)|\bthousands?\s*(?:of\s*)?shares?\b|\bk\s*sh(?:ares?)?\b|\(000s?\)/i.test(label)) return 1e3;
  return 1;
}

function extractSheetConv(sheet: XlsxSheetModel, explicitCurrency?: string): ExtractedConvData {
  const evalErrors: ExtractedConvData["evalErrors"] = [];
  let maxRow = 0;
  let maxCol = 0;
  let numFmtCcy: string | undefined;

  for (const c of sheet.cells.values()) {
    if (c.row > maxRow) maxRow = c.row;
    if (c.col > maxCol) maxCol = c.col;
    if (!numFmtCcy && c.numFmt) {
      const strippedFmt = c.numFmt.replace(/"[^"]*"/g, "");
      if (/€/.test(strippedFmt)) numFmtCcy = "EUR";
      else if (/£/.test(strippedFmt)) numFmtCcy = "GBP";
      else if (/¥/.test(strippedFmt)) numFmtCcy = "JPY";
      else if (/₹/.test(strippedFmt)) numFmtCcy = "INR";
      else if (/₩/.test(strippedFmt)) numFmtCcy = "KRW";
    }
    // RT130-15: Do not flag literal string notes like "#N/A" as Excel formula errors!
    const rawEval = typeof c.evaluatedValue === "string" ? c.evaluatedValue.trim() : typeof c.cachedValue === "string" ? c.cachedValue.trim() : "";
    const isErrCell =
      c.rawType === "error" ||
      c.staleCheckStatus === "EVAL_ERROR" ||
      (c.rawType !== "string" && EXCEL_ERR_RE.test(rawEval));
    if (isErrCell) {
      evalErrors.push({
        sheet: sheet.name,
        address: c.address,
        code: EXCEL_ERR_RE.test(rawEval) ? rawEval : (typeof c.evaluatedValue === "string" && c.evaluatedValue.startsWith("#") ? c.evaluatedValue : "#ERR!"),
        formula: c.formula,
      });
    }
  }

  const titleCells: string[] = [];
  for (let r = 1; r <= Math.min(6, maxRow); r++) {
    for (let col = 1; col <= Math.min(10, maxCol); col++) {
      const t = cellText(sheet.cells.get(`${colToLetter(col)}${r}`));
      if (t) titleCells.push(t);
    }
  }
  const detectedCcy = detectCurrency(titleCells.join(" ")) ?? numFmtCcy;
  const currency = sanitizeCurrency(explicitCurrency) ?? detectedCcy ?? "USD";
  const currencyExplicit = Boolean(sanitizeCurrency(explicitCurrency) || detectedCcy);
  const bannerScale = detectBannerScaleFromCells(titleCells) ?? 1;

  const out: ExtractedConvData = {
    sheetName: sheet.name,
    currency,
    scale: bannerScale,
    currencyExplicit,
    evalErrors,
    items: {},
    ratchetSchedule: [],
    ratchetRefs: new Map(),
  };

  // RT130-11: Scan FULL sheet (not capped at row 8!) for a tier header row followed by ratchet rows!
  const tierCols: Array<{ col: number; label: string }> = [];
  let tierHeaderRow = 0;
  let hasRatchetTable = false;
  for (let r = 1; r <= maxRow; r++) {
    const found: Array<{ col: number; label: string }> = [];
    for (let col = 2; col <= maxCol; col++) {
      const txt = cellText(sheet.cells.get(`${colToLetter(col)}${r}`));
      if (txt && isTierHeader(txt)) found.push({ col, label: txt });
    }
    if (found.length >= 2) {
      let hasRatchetBelow = false;
      for (let rr = r + 1; rr <= Math.min(maxRow, r + 8); rr++) {
        for (let c = 1; c <= Math.min(3, maxCol); c++) {
          const t = cellText(sheet.cells.get(`${colToLetter(c)}${rr}`));
          if (t && Number.isNaN(Number(t.replace(/[,$%]/g, "")))) {
            const rf = classifyRatchetRow(t.toLowerCase().trim());
            if (rf === "additionalShares" || rf === "ratchetValue") hasRatchetBelow = true;
            break;
          }
        }
        if (hasRatchetBelow) break;
      }
      if (hasRatchetBelow) {
        tierHeaderRow = r;
        tierCols.push(...found);
        hasRatchetTable = true;
        break;
      }
    }
  }

  const ratchetByCol = new Map<number, ConvertibleRatchetRow>();
  if (hasRatchetTable) {
    for (const tc of tierCols) ratchetByCol.set(tc.col, { tierLabel: tc.label, col: tc.col });
  }

  for (let r = 1; r <= maxRow; r++) {
    let label = "";
    let labelCol = 0;
    for (let c = 1; c <= Math.min(3, maxCol); c++) {
      const t = cellText(sheet.cells.get(`${colToLetter(c)}${r}`));
      if (t && Number.isNaN(Number(t.replace(/[,$%]/g, "")))) {
        label = t;
        labelCol = c;
        break;
      }
    }
    if (!label) continue;
    const lower = label.toLowerCase().trim();

    if (hasRatchetTable && r > tierHeaderRow && r <= tierHeaderRow + 10) {
      const rf = classifyRatchetRow(lower);
      if (rf) {
        for (const tc of tierCols) {
          const meta = cellNumMeta(sheet.cells.get(`${colToLetter(tc.col)}${r}`));
          if (!meta) continue;
          const rec = ratchetByCol.get(tc.col)!;
          (rec as unknown as Record<string, number>)[rf] = meta.value;
          out.ratchetRefs.set(`${tc.col}:${rf}`, {
            sheet: sheet.name,
            address: `${colToLetter(tc.col)}${r}`,
            label: `${label} (${tc.label})`,
            sourceKind: "xlsx",
          });
        }
        continue;
      }
    }

    const key = classifyConvLabel(label);
    if (!key || out.items[key] !== undefined) continue;

    for (let c = labelCol + 1; c <= maxCol; c++) {
      const meta = cellNumMeta(sheet.cells.get(`${colToLetter(c)}${r}`));
      if (!meta) continue;
      const isBps = /\bbps\b|\bbasis\s*points?\b/i.test(label) || meta.wasBpsText;
      let finalVal = meta.value;
      if (DEAL_MONEY_KEYS.has(key)) {
        const rowOv = detectRowScaleOverride(label);
        const effScale = rowOv !== undefined ? Number(rowOv) : bannerScale;
        finalVal = meta.value * effScale;
      } else if (key === "totalShortShares") {
        // RT130-09: NEVER apply dollar banner scale to share counts; only explicit share-unit labels!
        finalVal = meta.value * parseExplicitShareScale(label);
      }
      out.items[key] = {
        value: finalVal,
        rawValue: meta.value,
        ref: { sheet: sheet.name, address: `${colToLetter(c)}${r}`, label, sourceKind: "xlsx" },
        isPctFormatted: meta.isPctFmt,
        wasPctText: meta.wasPctText,
        isBps,
      };
      break;
    }
  }

  normalizeAllPctItems(out.items);

  if (hasRatchetTable) {
    for (const tc of tierCols) {
      const rec = ratchetByCol.get(tc.col)!;
      const pop = [rec.stockPrice, rec.additionalShares, rec.totalConversionRatio, rec.ratchetValue].filter((v) => v !== undefined).length;
      if (pop >= 2) out.ratchetSchedule.push(rec);
    }
  }

  return out;
}

function extractPdfConv(pdfDoc: PdfExtractionResult, explicitCurrency?: string): { data: ExtractedConvData; warnings: string[] } {
  const warnings: string[] = [];
  const titlePieces = pdfDoc.tables.flatMap((t) => [t.title ?? "", ...t.headers]).filter(Boolean);
  const docBannerScale = detectBannerScaleFromCells(titlePieces) ?? 1;
  const detectedCcy = detectCurrency(titlePieces.join(" "));
  const currency = sanitizeCurrency(explicitCurrency) ?? detectedCcy ?? "USD";
  const data: ExtractedConvData = {
    sheetName: "PDF",
    currency,
    scale: docBannerScale,
    currencyExplicit: Boolean(sanitizeCurrency(explicitCurrency) || detectedCcy),
    evalErrors: [],
    items: {},
    ratchetSchedule: [],
    ratchetRefs: new Map(),
  };

  for (const tbl of pdfDoc.tables) {
    const tblPieces = [tbl.title ?? "", ...tbl.headers].filter(Boolean);
    const tblCcy = detectCurrency(tblPieces.join(" "));
    if (tblCcy && tblCcy !== data.currency) {
      warnings.push(`Skipped PDF table '${tbl.title ?? tbl.id}' on p.${tbl.page} (${tblCcy}) to avoid cross-currency mixing with primary currency (${data.currency}).`);
      continue;
    }
    const localScale = Number(tbl.bannerScale ?? 1n) > 1 ? Number(tbl.bannerScale) : (detectBannerScaleFromCells(tblPieces) ?? docBannerScale);

    // RT130-11: Detect PDF Make-Whole Ratchet tables when headers contain tier columns & rows contain ratchet fields!
    const tierHeaderIndices: Array<{ idx: number; label: string }> = [];
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const h = tbl.headers[hi] ?? "";
      if (isTierHeader(h)) tierHeaderIndices.push({ idx: hi, label: h });
    }
    const isPdfRatchet =
      tierHeaderIndices.length >= 2 &&
      tbl.rows.some((r) => {
        const rf = classifyRatchetRow((r.label ?? "").toLowerCase().trim());
        return rf === "additionalShares" || rf === "ratchetValue";
      });

    if (isPdfRatchet && data.ratchetSchedule.length === 0) {
      const byTier = new Map<number, ConvertibleRatchetRow>();
      for (const th of tierHeaderIndices) byTier.set(th.idx, { tierLabel: th.label, col: th.idx + 1 });
      for (const row of tbl.rows) {
        const rf = classifyRatchetRow((row.label ?? "").toLowerCase().trim());
        if (!rf) continue;
        for (let ci = 0; ci < row.cells.length && ci < tierHeaderIndices.length; ci++) {
          const cell = row.cells[ci];
          const th = tierHeaderIndices[ci]!;
          if (!cell) continue;
          const v = cell.parsed ? Number(cell.parsed.displayedValueMicro) / 1_000_000 : undefined;
          if (v === undefined || !Number.isFinite(v)) continue;
          const rec = byTier.get(th.idx)!;
          (rec as unknown as Record<string, number>)[rf] = v;
          data.ratchetRefs.set(`${rec.col}:${rf}`, { sheet: `PDF p.${tbl.page}`, address: `p.${tbl.page}`, label: `${row.label} (${th.label})`, sourceKind: "pdf" });
        }
      }
      for (const th of tierHeaderIndices) {
        const rec = byTier.get(th.idx)!;
        const pop = [rec.stockPrice, rec.additionalShares, rec.totalConversionRatio, rec.ratchetValue].filter((v) => v !== undefined).length;
        if (pop >= 2) data.ratchetSchedule.push(rec);
      }
      continue;
    }

    for (const row of tbl.rows) {
      const label = (row.label ?? "").trim();
      if (!label) continue;
      const key = classifyConvLabel(label);
      if (!key || data.items[key] !== undefined) continue;

      // RT130-11: Scan across cells in row (not only row.cells[0]!) to skip blank/dash cells!
      for (const cell of row.cells) {
        const isBps = /\bbps\b|\bbasis\s*points?\b/i.test(label) || Boolean(cell.parsed?.isBps) || /\bbps\b|\bbasis\s*points?\b/i.test(cell.rawText);
        const isPctRaw = /%/.test(cell.rawText) || Boolean(cell.parsed?.isPercent);
        let rawNum: number | undefined;
        if (cell.parsed) {
          if (PCT_KEYS.has(key)) {
            rawNum = Number(cell.parsed.displayedValueMicro) / 1_000_000;
          } else if (UNSCALED_KEYS.has(key)) {
            // Preserve inline K/M suffix like "$1.08K" -> 1080 without applying table banner scale!
            const hasInlineSuffix = /[kmb]\s*$/i.test(cell.rawText.trim());
            rawNum = hasInlineSuffix
              ? Number(cell.parsed.valueMicro) / 1_000_000
              : Number(cell.parsed.displayedValueMicro) / 1_000_000;
          } else {
            rawNum = Number(cell.parsed.valueMicro) / 1_000_000;
            if (DEAL_MONEY_KEYS.has(key) && cell.parsed.scaleMultiplier === 1n && localScale > 1) {
              const rowOv = detectRowScaleOverride(label);
              if (rowOv === undefined) rawNum *= localScale;
            }
          }
        } else {
          const parsed = parseFinancialNumber(cell.rawText, {
            allowYearLikeNumber: true,
            bannerScale: DEAL_MONEY_KEYS.has(key) ? BigInt(localScale) : 1n,
          });
          if (parsed) {
            rawNum = PCT_KEYS.has(key)
              ? Number(parsed.displayedValueMicro) / 1_000_000
              : Number(parsed.valueMicro) / 1_000_000;
          }
        }
        if (rawNum === undefined || !Number.isFinite(rawNum)) continue;
        if (key === "totalShortShares") {
          rawNum *= parseExplicitShareScale(label);
        }
        data.items[key] = {
          value: rawNum,
          rawValue: rawNum,
          ref: { sheet: `PDF p.${tbl.page}`, address: `p.${tbl.page}`, label, sourceKind: "pdf" },
          isPctFormatted: false,
          wasPctText: isPctRaw,
          isBps,
        };
        break;
      }
    }
  }

  normalizeAllPctItems(data.items);
  return { data, warnings };
}

function mergeConvData(sheets: ExtractedConvData[], warnings: string[]): ExtractedConvData {
  if (sheets.length === 0) {
    return { sheetName: "Workbook", currency: "USD", scale: 1, currencyExplicit: false, evalErrors: [], items: {}, ratchetSchedule: [], ratchetRefs: new Map() };
  }
  const score = (d: ExtractedConvData) => Object.keys(d.items).length * 2 + d.ratchetSchedule.length * 3;
  const sorted = [...sheets].sort((a, b) => score(b) - score(a));
  const primary: ExtractedConvData = {
    ...sorted[0]!,
    evalErrors: [...sorted[0]!.evalErrors],
    items: { ...sorted[0]!.items },
    ratchetSchedule: [...sorted[0]!.ratchetSchedule],
    ratchetRefs: new Map(sorted[0]!.ratchetRefs),
  };

  for (let i = 1; i < sorted.length; i++) {
    const other = sorted[i]!;
    primary.evalErrors.push(...other.evalErrors);
    // RT130-10: Block merging explicit foreign currency, conflicting Par face values, OR currency-unlabeled deal-money sheets into explicit non-USD primary!
    if (other.currencyExplicit && other.currency !== primary.currency) {
      warnings.push(`Skipped merging metrics from sheet '${other.sheetName}' (${other.currency}) to avoid cross-currency mixing with primary sheet '${primary.sheetName}' (${primary.currency}).`);
      continue;
    }
    if (primary.items.parFaceValue && other.items.parFaceValue && Math.abs(primary.items.parFaceValue.value - other.items.parFaceValue.value) > 1e-6) {
      warnings.push(`Skipped merging sheet '${other.sheetName}' due to conflicting Par Face Value (${other.items.parFaceValue.value} vs ${primary.items.parFaceValue.value}).`);
      continue;
    }
    const otherHasDealMoney = Object.keys(other.items).some((k) => DEAL_MONEY_KEYS.has(k as ScalarKey));
    if (primary.currencyExplicit && primary.currency !== "USD" && !other.currencyExplicit && otherHasDealMoney) {
      warnings.push(`Skipped merging currency-unlabeled monetary sheet '${other.sheetName}' into explicit ${primary.currency} primary sheet '${primary.sheetName}'.`);
      continue;
    }
    for (const k of SCALAR_KEYS) {
      if (primary.items[k] === undefined && other.items[k] !== undefined) {
        primary.items[k] = other.items[k];
      }
    }
    if (primary.ratchetSchedule.length === 0 && other.ratchetSchedule.length > 0) {
      primary.ratchetSchedule = [...other.ratchetSchedule];
      for (const [rk, rv] of other.ratchetRefs.entries()) primary.ratchetRefs.set(rk, rv);
    }
  }
  return primary;
}

export function runConvertibleArbAudit(
  input: ConvertibleArbInput,
  opts?: ConvertibleArbOptions,
): ConvertibleArbReport {
  const maxConvPrem = opts?.maxConvPremiumPct ?? 45;
  const maxImpVol = opts?.maxImpliedVolPct ?? 80;
  const minCarryPct = opts?.minCarryPct ?? -2.0;
  const hasExplicitMat = opts?.materiality !== undefined;
  const materiality = Math.max(0, opts?.materiality ?? 0);
  const safeOptCcy = sanitizeCurrency(opts?.currency);
  const warnings: string[] = [];

  let data: ExtractedConvData;
  if (input.xlsxModel) {
    const visible = input.xlsxModel.sheets.filter((s) => !s.hidden);
    const hiddenCount = input.xlsxModel.sheets.length - visible.length;
    if (hiddenCount > 0) warnings.push(`Excluded ${hiddenCount} hidden sheet(s) from Convertible Arbitrage audit.`);
    data = mergeConvData(visible.map((s) => extractSheetConv(s, safeOptCcy)), warnings);
  } else if (input.pdfDoc) {
    const res = extractPdfConv(input.pdfDoc, safeOptCcy);
    data = res.data;
    warnings.push(...res.warnings);
  } else {
    data = { sheetName: "Empty", currency: safeOptCcy ?? "USD", scale: 1, currencyExplicit: Boolean(safeOptCcy), evalErrors: [], items: {}, ratchetSchedule: [], ratchetRefs: new Map() };
  }

  const ccy = data.currency;
  const it = data.items;
  const checks: ConvertibleArbAuditCheck[] = [];
  let seq = 1;
  const addCheck = (c: Omit<ConvertibleArbAuditCheck, "id" | "severity" | "currency">) => {
    const severity = c.status === "FAIL" ? "RED" : c.status === "WARNING" ? "AMBER" : "GREEN";
    checks.push({ ...c, id: `CB-${String(seq++).padStart(2, "0")}`, severity, currency: ccy });
  };

  // RT130-14: Honor explicit materiality: 0 with tight 1e-4 absolute fp epsilon (not 1e-6 * refMag = $500)!
  const moneyMatches = (expected: number, actual: number, refMag: number): boolean => {
    if (!Number.isFinite(expected) || !Number.isFinite(actual) || !Number.isFinite(refMag)) return false;
    const diff = actual - expected;
    const tol = hasExplicitMat ? Math.max(materiality, 1e-4) : Math.max(1, Math.abs(refMag) * 1e-4);
    return Number.isFinite(diff) && Math.abs(diff) <= tol;
  };
  const priceMatches = (expected: number, actual: number): boolean =>
    Number.isFinite(expected) && Number.isFinite(actual) && Math.abs(actual - expected) <= Math.max(0.05, Math.abs(expected) * 5e-4);
  const pctTol = 0.08;
  const ratioTol = 0.01;

  // RT130-08: Require at least ONE convertible-specific anchor key or ratchet schedule!
  const hasConvertibleAnchor =
    Object.keys(it).some((k) => CONVERTIBLE_ANCHOR_KEYS.has(k as ScalarKey)) ||
    data.ratchetSchedule.length > 0;

  if (!hasConvertibleAnchor) {
    if (data.evalErrors.length > 0) {
      const sample = data.evalErrors.slice(0, 6);
      warnings.push(`No Convertible Bond Arbitrage model detected (found ${data.evalErrors.length} unrelated formula error cell(s): ${sample.map((e) => `${e.sheet}!${e.address} (${e.code})`).join(", ")}).`);
    }
    return {
      engine: "Crossfoot Institutional Convertible Bond Arbitrage & Greeks Engine",
      version: CROSSFOOT_VERSION,
      sourceName: input.sourceName ?? data.sheetName,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: "INCOMPLETE",
      metrics: { currency: ccy, convArbScore: 0, convArbGrade: "N/A" },
      ratchetSchedule: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings,
    };
  }

  // ── 0. Fail-Closed Formula Error Gate ──
  if (data.evalErrors.length > 0) {
    const sample = data.evalErrors.slice(0, 6);
    addCheck({
      kind: "CB_EVAL_ERROR",
      sheetName: sample[0]!.sheet,
      category: "Formula Integrity",
      title: "Excel Formula Evaluation Error Gate",
      expectedValue: 0,
      actualValue: data.evalErrors.length,
      variance: data.evalErrors.length,
      unit: "RATIO",
      status: "FAIL",
      detail: `Detected ${data.evalErrors.length} formula error cell(s): ${sample.map((e) => `${e.sheet}!${e.address} (${e.code})`).join(", ")}.`,
      refs: sample.map((e) => ({ sheet: e.sheet, address: e.address, label: e.code, sourceKind: "xlsx" })),
    });
  }

  // RT130-12: Standalone validity checks on invalid par, maturity, coupon, softCallTriggerPct, makeWholeAddShares!
  if (it.parFaceValue && it.parFaceValue.value <= 0) {
    addCheck({
      kind: "CB_PARITY_PREMIUM",
      sheetName: it.parFaceValue.ref.sheet,
      category: "Parity & Conversion Premium",
      title: "Par Face Value Validity (> 0)",
      expectedValue: 1000,
      actualValue: it.parFaceValue.value,
      variance: it.parFaceValue.value,
      unit: "PRICE",
      status: "FAIL",
      detail: `Invalid Par Face Value (${fmtVal(it.parFaceValue.value, "PRICE", ccy)} <= 0).`,
      refs: [it.parFaceValue.ref],
    });
  }
  if (it.maturityYears && it.maturityYears.value <= 0) {
    addCheck({
      kind: "CB_PARITY_PREMIUM",
      sheetName: it.maturityYears.ref.sheet,
      category: "Bond Floor & Investment Value",
      title: "Convertible Maturity Validity (> 0 Years)",
      expectedValue: 5,
      actualValue: it.maturityYears.value,
      variance: it.maturityYears.value,
      unit: "YEARS",
      status: "FAIL",
      detail: `Invalid Maturity (${it.maturityYears.value.toFixed(2)}y <= 0).`,
      refs: [it.maturityYears.ref],
    });
  }
  if (it.couponRatePct && it.couponRatePct.value < -1e-9) {
    addCheck({
      kind: "CB_PARITY_PREMIUM",
      sheetName: it.couponRatePct.ref.sheet,
      category: "Yield & Breakeven Payback",
      title: "Convertible Coupon Rate Non-Negativity (>= 0%)",
      expectedValue: 0,
      actualValue: it.couponRatePct.value,
      variance: it.couponRatePct.value,
      unit: "PCT",
      status: "FAIL",
      detail: `Invalid negative Coupon Rate (${it.couponRatePct.value.toFixed(2)}%).`,
      refs: [it.couponRatePct.ref],
    });
  }

  const par = it.parFaceValue && it.parFaceValue.value > 0 ? it.parFaceValue.value : 1000;
  const stockPrice = it.stockPrice?.value;
  const convPrice = it.conversionPrice?.value;
  const totalIssueSize = it.totalIssueSize?.value;

  // RT130-01: Normalize Bond Price & Bond Floor from "% of Par" quotes (`108.0` -> `$1,080` on `$1,000` par)!
  let bondPrice: number | undefined;
  let bondPriceRef: ConvertibleArbCellRef | undefined;
  if (it.bondPrice) {
    bondPrice = it.bondPrice.value;
    bondPriceRef = it.bondPrice.ref;
  } else if (it.bondPricePctOfPar) {
    bondPrice = (it.bondPricePctOfPar.value / 100) * par;
    bondPriceRef = it.bondPricePctOfPar.ref;
  }

  let reportedBondFloor: number | undefined;
  let bondFloorRef: ConvertibleArbCellRef | undefined;
  if (it.bondFloorValue) {
    reportedBondFloor = it.bondFloorValue.value;
    bondFloorRef = it.bondFloorValue.ref;
  } else if (it.bondFloorPctOfPar) {
    reportedBondFloor = (it.bondFloorPctOfPar.value / 100) * par;
    bondFloorRef = it.bondFloorPctOfPar.ref;
  }

  // ── 1. Conversion Ratio, Parity, Conversion Premium, Bond Floor & Income Breakeven ──
  const computedConvRatio = convPrice !== undefined && convPrice > 0 && par > 0 ? par / convPrice : undefined;
  if (computedConvRatio !== undefined && it.conversionRatio) {
    const diff = it.conversionRatio.value - computedConvRatio;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= Math.max(ratioTol, computedConvRatio * 1e-3);
    addCheck({
      kind: "CB_PARITY_PREMIUM",
      sheetName: it.conversionRatio.ref.sheet,
      category: "Parity & Conversion Premium",
      title: "Conversion Ratio Tie-Out (Par Face Value / Conversion Price)",
      expectedValue: computedConvRatio,
      actualValue: it.conversionRatio.value,
      variance: diff,
      unit: "RATIO",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Conversion Ratio (${it.conversionRatio.value.toFixed(4)} sh/bond) ties to ${fmtVal(par, "PRICE", ccy)} / ${fmtVal(convPrice, "PRICE", ccy)}.`
        : `Conversion Ratio break: Par / Conv Price = ${computedConvRatio.toFixed(4)} vs reported ${it.conversionRatio.value.toFixed(4)}.`,
      refs: [...(it.parFaceValue ? [it.parFaceValue.ref] : []), it.conversionPrice!.ref, it.conversionRatio.ref],
    });
  }

  const effRatio = it.conversionRatio?.value ?? computedConvRatio;
  const computedParity = stockPrice !== undefined && effRatio !== undefined && stockPrice >= 0 && effRatio > 0 ? stockPrice * effRatio : undefined;
  if (computedParity !== undefined && it.parityValue) {
    const diff = it.parityValue.value - computedParity;
    const ok = priceMatches(computedParity, it.parityValue.value);
    addCheck({
      kind: "CB_PARITY_PREMIUM",
      sheetName: it.parityValue.ref.sheet,
      category: "Parity & Conversion Premium",
      title: "Parity / Conversion Value (Stock Price × Conversion Ratio)",
      expectedValue: computedParity,
      actualValue: it.parityValue.value,
      variance: diff,
      unit: "PRICE",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Parity (${fmtVal(it.parityValue.value, "PRICE", ccy)}) ties to ${fmtVal(stockPrice, "PRICE", ccy)} × ${effRatio!.toFixed(4)}.`
        : `Parity mismatch: Stock × Ratio = ${fmtVal(computedParity, "PRICE", ccy)} vs reported ${fmtVal(it.parityValue.value, "PRICE", ccy)}.`,
      refs: [it.stockPrice!.ref, ...(it.conversionRatio ? [it.conversionRatio.ref] : []), it.parityValue.ref],
    });
  }

  const effParity = it.parityValue?.value ?? computedParity;
  if (effParity !== undefined && par > 0 && it.parityPctOfPar) {
    const expPct = (effParity / par) * 100;
    const diff = it.parityPctOfPar.value - expPct;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= pctTol;
    addCheck({
      kind: "CB_PARITY_PREMIUM",
      sheetName: it.parityPctOfPar.ref.sheet,
      category: "Parity & Conversion Premium",
      title: "Parity % of Par (Parity / Par × 100)",
      expectedValue: expPct,
      actualValue: it.parityPctOfPar.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Parity % of Par (${it.parityPctOfPar.value.toFixed(2)}%) matches ${fmtVal(effParity, "PRICE", ccy)} / ${fmtVal(par, "PRICE", ccy)}.`
        : `Parity % mismatch: computed ${expPct.toFixed(2)}% vs reported ${it.parityPctOfPar.value.toFixed(2)}%.`,
      refs: [...(it.parityValue ? [it.parityValue.ref] : []), it.parityPctOfPar.ref],
    });
  }

  // No-Arbitrage Parity Lower Bound Gate (Bond Price >= Parity && Bond Price > 0!)
  if (bondPrice !== undefined && effParity !== undefined && bondPriceRef) {
    const premDollars = bondPrice - effParity;
    const okArb = bondPrice >= effParity - 0.05 && bondPrice > 0;
    addCheck({
      kind: "CB_PARITY_PREMIUM",
      sheetName: bondPriceRef.sheet,
      category: "No-Arbitrage Bounds",
      title: "No-Arbitrage Parity Floor (Bond Price >= Parity Value)",
      expectedValue: effParity,
      actualValue: bondPrice,
      variance: premDollars,
      unit: "PRICE",
      status: okArb ? "PASS" : "FAIL",
      detail: bondPrice <= 0
        ? `Invalid non-positive Bond Price (${fmtVal(bondPrice, "PRICE", ccy)} <= 0).`
        : okArb
          ? `Bond Price (${fmtVal(bondPrice, "PRICE", ccy)}) trades at or above Conversion Parity (${fmtVal(effParity, "PRICE", ccy)}).`
          : `Arbitrage floor violation: Bond Price (${fmtVal(bondPrice, "PRICE", ccy)}) trades below Conversion Parity (${fmtVal(effParity, "PRICE", ccy)}) by ${fmtVal(Math.abs(premDollars), "PRICE", ccy)}.`,
      refs: [bondPriceRef, ...(it.parityValue ? [it.parityValue.ref] : [])],
    });

    if (it.conversionPremiumDollars) {
      const diff = it.conversionPremiumDollars.value - premDollars;
      const ok = bondPrice > 0 && priceMatches(premDollars, it.conversionPremiumDollars.value);
      addCheck({
        kind: "CB_PARITY_PREMIUM",
        sheetName: it.conversionPremiumDollars.ref.sheet,
        category: "Parity & Conversion Premium",
        title: "Conversion Premium ($) (Bond Price − Parity)",
        expectedValue: premDollars,
        actualValue: it.conversionPremiumDollars.value,
        variance: diff,
        unit: "PRICE",
        status: ok ? "PASS" : "FAIL",
        detail: ok
          ? `Conversion Premium (${fmtVal(it.conversionPremiumDollars.value, "PRICE", ccy)}) ties to Bond Price − Parity.`
          : `Conversion Premium ($) break: expected ${fmtVal(premDollars, "PRICE", ccy)} vs reported ${fmtVal(it.conversionPremiumDollars.value, "PRICE", ccy)}.`,
        refs: [bondPriceRef, ...(it.parityValue ? [it.parityValue.ref] : []), it.conversionPremiumDollars.ref],
      });
    }

    if (effParity > 0) {
      const expPremPct = (premDollars / effParity) * 100;
      if (it.conversionPremiumPct) {
        const diff = it.conversionPremiumPct.value - expPremPct;
        const ok = bondPrice > 0 && Number.isFinite(diff) && Math.abs(diff) <= pctTol;
        addCheck({
          kind: "CB_PARITY_PREMIUM",
          sheetName: it.conversionPremiumPct.ref.sheet,
          category: "Parity & Conversion Premium",
          title: "Conversion Premium (%) ((Bond Price − Parity) / Parity)",
          expectedValue: expPremPct,
          actualValue: it.conversionPremiumPct.value,
          variance: diff,
          unit: "PCT",
          status: ok ? "PASS" : "FAIL",
          detail: ok
            ? `Conversion Premium (${it.conversionPremiumPct.value.toFixed(2)}%) ties to (${fmtVal(bondPrice, "PRICE", ccy)} − ${fmtVal(effParity, "PRICE", ccy)}) / ${fmtVal(effParity, "PRICE", ccy)}.`
            : `Conversion Premium % break: computed ${expPremPct.toFixed(2)}% vs reported ${it.conversionPremiumPct.value.toFixed(2)}%.`,
          refs: [bondPriceRef, ...(it.parityValue ? [it.parityValue.ref] : []), it.conversionPremiumPct.ref],
        });
      }
      // RT130-12: Negative bondPrice MUST fail Conversion Premium Discipline (never PASS because -112% <= 45%!)
      const effPremPct = it.conversionPremiumPct?.value ?? expPremPct;
      const status = bondPrice <= 0 ? "FAIL" : effPremPct <= maxConvPrem + 1e-6 ? "PASS" : "WARNING";
      addCheck({
        kind: "CB_PARITY_PREMIUM",
        sheetName: it.conversionPremiumPct?.ref.sheet ?? bondPriceRef.sheet,
        category: "Parity & Conversion Premium",
        title: `Conversion Premium Discipline (<= ${maxConvPrem.toFixed(1)}%)`,
        expectedValue: maxConvPrem,
        actualValue: effPremPct,
        variance: effPremPct - maxConvPrem,
        unit: "PCT",
        status,
        detail: bondPrice <= 0
          ? `Invalid Conversion Premium (${effPremPct.toFixed(2)}%) on non-positive Bond Price (${fmtVal(bondPrice, "PRICE", ccy)}).`
          : status === "PASS"
            ? `Conversion Premium (${effPremPct.toFixed(2)}%) sits within desk convexity mandate (<= ${maxConvPrem.toFixed(1)}%).`
            : `Elevated Conversion Premium (${effPremPct.toFixed(2)}% > ${maxConvPrem.toFixed(1)}%) indicates busted/credit-like profile.`,
        refs: [...(it.conversionPremiumPct ? [it.conversionPremiumPct.ref] : [bondPriceRef])],
      });
    }
  }

  // Straight Credit Yield & Bond Floor (Investment Value) DCF Proof
  const rf = it.riskFreeRatePct?.value;
  const cs = it.creditSpreadPct?.value;
  const computedCreditYield = rf !== undefined && cs !== undefined ? rf + cs : undefined;
  if (computedCreditYield !== undefined && it.straightCreditYieldPct) {
    const diff = it.straightCreditYieldPct.value - computedCreditYield;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= pctTol;
    addCheck({
      kind: "CB_PARITY_PREMIUM",
      sheetName: it.straightCreditYieldPct.ref.sheet,
      category: "Bond Floor & Investment Value",
      title: "Straight Credit Yield (Risk-Free Rate + Credit Spread)",
      expectedValue: computedCreditYield,
      actualValue: it.straightCreditYieldPct.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Straight Credit Yield (${it.straightCreditYieldPct.value.toFixed(2)}%) equals Risk-Free (${rf!.toFixed(2)}%) + Spread (${cs!.toFixed(2)}%).`
        : `Credit Yield mismatch: computed ${computedCreditYield.toFixed(2)}% vs reported ${it.straightCreditYieldPct.value.toFixed(2)}%.`,
      refs: [it.riskFreeRatePct!.ref, it.creditSpreadPct!.ref, it.straightCreditYieldPct.ref],
    });
  }

  const effCreditYield = it.straightCreditYieldPct?.value ?? computedCreditYield;
  const couponPct = it.couponRatePct?.value;
  const matYears = it.maturityYears?.value;
  const computedFloor =
    couponPct !== undefined && effCreditYield !== undefined && matYears !== undefined && matYears > 0
      ? computeStraightBondFloor(par, couponPct, effCreditYield, matYears)
      : undefined;
  if (reportedBondFloor !== undefined && bondFloorRef && couponPct !== undefined && effCreditYield !== undefined && matYears !== undefined && matYears > 0) {
    const diff = computedFloor !== undefined ? reportedBondFloor - computedFloor : undefined;
    const ok = computedFloor !== undefined && diff !== undefined && Number.isFinite(diff) && Math.abs(diff) <= Math.max(1.5, computedFloor * 0.003);
    addCheck({
      kind: "CB_PARITY_PREMIUM",
      sheetName: bondFloorRef.sheet,
      category: "Bond Floor & Investment Value",
      title: "Straight Debt Bond Floor PV (Semi-Annual DCF)",
      expectedValue: computedFloor,
      actualValue: reportedBondFloor,
      variance: diff,
      unit: "PRICE",
      status: ok ? "PASS" : "FAIL",
      detail: computedFloor === undefined
        ? `Bond Floor PV overflow / non-finite credit discount factor at yield ${effCreditYield.toFixed(2)}% over ${matYears}y.`
        : ok
          ? `Bond Floor (${fmtVal(reportedBondFloor, "PRICE", ccy)}) ties to semi-annual straight-debt PV (${fmtVal(computedFloor, "PRICE", ccy)}) at ${effCreditYield.toFixed(2)}%.`
          : `Bond Floor PV break: straight-debt DCF yields ${fmtVal(computedFloor, "PRICE", ccy)} vs reported ${fmtVal(reportedBondFloor, "PRICE", ccy)}.`,
      refs: [it.couponRatePct!.ref, it.maturityYears!.ref, bondFloorRef],
    });
  }

  const effFloor = reportedBondFloor ?? computedFloor;
  if (bondPrice !== undefined && bondPriceRef && effFloor !== undefined && effFloor > 0) {
    const invPremPct = ((bondPrice - effFloor) / effFloor) * 100;
    const okFloor = bondPrice >= effFloor - 0.5 && bondPrice > 0;
    addCheck({
      kind: "CB_PARITY_PREMIUM",
      sheetName: bondFloorRef?.sheet ?? bondPriceRef.sheet,
      category: "No-Arbitrage Bounds",
      title: "Bond Floor Support Check (Bond Price >= Straight Debt Floor)",
      expectedValue: effFloor,
      actualValue: bondPrice,
      variance: bondPrice - effFloor,
      unit: "PRICE",
      status: bondPrice <= 0 ? "FAIL" : okFloor ? "PASS" : "WARNING",
      detail: okFloor
        ? `Bond Price (${fmtVal(bondPrice, "PRICE", ccy)}) trades above Straight Bond Floor (${fmtVal(effFloor, "PRICE", ccy)}, +${invPremPct.toFixed(2)}% downside cushion).`
        : `Bond Price (${fmtVal(bondPrice, "PRICE", ccy)}) trades below Straight Bond Floor (${fmtVal(effFloor, "PRICE", ccy)}) — verify credit spread assumption.`,
      refs: [bondPriceRef, ...(bondFloorRef ? [bondFloorRef] : [])],
    });
    if (it.investmentPremiumPct) {
      const diff = it.investmentPremiumPct.value - invPremPct;
      const ok = Number.isFinite(diff) && Math.abs(diff) <= pctTol;
      addCheck({
        kind: "CB_PARITY_PREMIUM",
        sheetName: it.investmentPremiumPct.ref.sheet,
        category: "Bond Floor & Investment Value",
        title: "Investment Value Premium (%) ((Bond Price − Bond Floor) / Bond Floor)",
        expectedValue: invPremPct,
        actualValue: it.investmentPremiumPct.value,
        variance: diff,
        unit: "PCT",
        status: ok ? "PASS" : "FAIL",
        detail: ok
          ? `Investment Premium (${it.investmentPremiumPct.value.toFixed(2)}%) ties cleanly to Bond Floor.`
          : `Investment Premium mismatch: computed ${invPremPct.toFixed(2)}% vs reported ${it.investmentPremiumPct.value.toFixed(2)}%.`,
        refs: [bondPriceRef, ...(bondFloorRef ? [bondFloorRef] : []), it.investmentPremiumPct.ref],
      });
    }
  }

  // Annual Coupon Per Bond, Current Yield, Yield Advantage & Breakeven Time
  const computedCouponPerBond = couponPct !== undefined ? par * (couponPct / 100) : undefined;
  if (computedCouponPerBond !== undefined && it.annualCouponPerBond) {
    const diff = it.annualCouponPerBond.value - computedCouponPerBond;
    const ok = priceMatches(computedCouponPerBond, it.annualCouponPerBond.value);
    addCheck({
      kind: "CB_PARITY_PREMIUM",
      sheetName: it.annualCouponPerBond.ref.sheet,
      category: "Yield & Breakeven Payback",
      title: "Annual Coupon per Bond (Par × Coupon %)",
      expectedValue: computedCouponPerBond,
      actualValue: it.annualCouponPerBond.value,
      variance: diff,
      unit: "PRICE",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Annual Coupon (${fmtVal(it.annualCouponPerBond.value, "PRICE", ccy)}) ties to ${fmtVal(par, "PRICE", ccy)} × ${couponPct!.toFixed(2)}%.`
        : `Coupon per bond mismatch: expected ${fmtVal(computedCouponPerBond, "PRICE", ccy)} vs reported ${fmtVal(it.annualCouponPerBond.value, "PRICE", ccy)}.`,
      refs: [it.couponRatePct!.ref, it.annualCouponPerBond.ref],
    });
  }

  const effCouponPerBond = it.annualCouponPerBond?.value ?? computedCouponPerBond;
  const computedCurrYield = effCouponPerBond !== undefined && bondPrice !== undefined && bondPrice > 0 ? (effCouponPerBond / bondPrice) * 100 : undefined;
  if (computedCurrYield !== undefined && it.currentYieldPct && bondPriceRef) {
    const diff = it.currentYieldPct.value - computedCurrYield;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= pctTol;
    addCheck({
      kind: "CB_PARITY_PREMIUM",
      sheetName: it.currentYieldPct.ref.sheet,
      category: "Yield & Breakeven Payback",
      title: "Current Yield (Annual Coupon / Bond Price)",
      expectedValue: computedCurrYield,
      actualValue: it.currentYieldPct.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Current Yield (${it.currentYieldPct.value.toFixed(2)}%) ties to ${fmtVal(effCouponPerBond, "PRICE", ccy)} / ${fmtVal(bondPrice, "PRICE", ccy)}.`
        : `Current Yield break: computed ${computedCurrYield.toFixed(2)}% vs reported ${it.currentYieldPct.value.toFixed(2)}%.`,
      refs: [bondPriceRef, it.currentYieldPct.ref],
    });
  }

  const effCurrYield = it.currentYieldPct?.value ?? computedCurrYield;
  const divPerShare = it.stockDividendPerShare?.value ?? (it.stockDividendYieldPct && stockPrice !== undefined ? stockPrice * (it.stockDividendYieldPct.value / 100) : 0);
  const effDivYield = it.stockDividendYieldPct?.value ?? (stockPrice !== undefined && stockPrice > 0 ? (divPerShare / stockPrice) * 100 : undefined);
  if (effCurrYield !== undefined && effDivYield !== undefined && it.yieldAdvantagePct) {
    const expAdv = effCurrYield - effDivYield;
    const diff = it.yieldAdvantagePct.value - expAdv;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= pctTol;
    addCheck({
      kind: "CB_PARITY_PREMIUM",
      sheetName: it.yieldAdvantagePct.ref.sheet,
      category: "Yield & Breakeven Payback",
      title: "Yield Advantage (Current Yield − Stock Dividend Yield)",
      expectedValue: expAdv,
      actualValue: it.yieldAdvantagePct.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Yield Advantage (${it.yieldAdvantagePct.value.toFixed(2)}%) ties to ${effCurrYield.toFixed(2)}% − ${effDivYield.toFixed(2)}%.`
        : `Yield Advantage break: expected ${expAdv.toFixed(2)}% vs reported ${it.yieldAdvantagePct.value.toFixed(2)}%.`,
      refs: [...(it.currentYieldPct ? [it.currentYieldPct.ref] : []), ...(it.stockDividendYieldPct ? [it.stockDividendYieldPct.ref] : []), it.yieldAdvantagePct.ref],
    });
  }

  if (bondPrice !== undefined && bondPriceRef && effParity !== undefined && effCouponPerBond !== undefined && effRatio !== undefined && it.breakevenYears) {
    const annualIncomeDiff = effCouponPerBond - divPerShare * effRatio;
    if (annualIncomeDiff > 1e-6) {
      const expBe = (bondPrice - effParity) / annualIncomeDiff;
      const diff = it.breakevenYears.value - expBe;
      const ok = Number.isFinite(diff) && Math.abs(diff) <= Math.max(0.05, Math.abs(expBe) * 0.01);
      addCheck({
        kind: "CB_PARITY_PREMIUM",
        sheetName: it.breakevenYears.ref.sheet,
        category: "Yield & Breakeven Payback",
        title: "Conversion Premium Breakeven Time ((Bond − Parity) / Net Income Diff)",
        expectedValue: expBe,
        actualValue: it.breakevenYears.value,
        variance: diff,
        unit: "YEARS",
        status: ok ? "PASS" : "FAIL",
        detail: ok
          ? `Breakeven payback (${it.breakevenYears.value.toFixed(2)}y) ties to premium ${fmtVal(bondPrice - effParity, "PRICE", ccy)} / net income ${fmtVal(annualIncomeDiff, "PRICE", ccy)}.`
          : `Breakeven time mismatch: computed ${expBe.toFixed(2)}y vs reported ${it.breakevenYears.value.toFixed(2)}y.`,
        refs: [bondPriceRef, it.breakevenYears.ref],
      });
    }
  }

  // ── 2. Soft-Call Trigger, Make-Whole Fundamental Change Ratchet & Capped Call Overlay ──
  const softCallPct = it.softCallTriggerPct?.value;
  if (convPrice !== undefined && softCallPct !== undefined && it.softCallTriggerPrice) {
    const expTrig = convPrice * (softCallPct / 100);
    const diff = it.softCallTriggerPrice.value - expTrig;
    const belowPar = softCallPct < 100 - 1e-6;
    const ok = !belowPar && priceMatches(expTrig, it.softCallTriggerPrice.value);
    addCheck({
      kind: "CB_CALL_RATCHET",
      sheetName: it.softCallTriggerPrice.ref.sheet,
      category: "Soft-Call & Make-Whole Ratchet",
      title: "Soft-Call Trigger Price (Conversion Price × Trigger %)",
      expectedValue: expTrig,
      actualValue: it.softCallTriggerPrice.value,
      variance: diff,
      unit: "PRICE",
      status: ok ? "PASS" : "FAIL",
      detail: belowPar
        ? `Invalid Soft-Call Trigger (${softCallPct.toFixed(1)}% < 100%): provisional call trigger must be >= 100% of Conversion Price.`
        : ok
          ? `Soft-Call trigger (${fmtVal(it.softCallTriggerPrice.value, "PRICE", ccy)}) ties to ${fmtVal(convPrice, "PRICE", ccy)} × ${softCallPct.toFixed(1)}%.`
          : `Soft-Call trigger break: expected ${fmtVal(expTrig, "PRICE", ccy)} vs reported ${fmtVal(it.softCallTriggerPrice.value, "PRICE", ccy)}.`,
      refs: [it.conversionPrice!.ref, it.softCallTriggerPct!.ref, it.softCallTriggerPrice.ref],
    });
  } else if (softCallPct !== undefined && softCallPct < 100 - 1e-6) {
    // RT130-12: Standalone invalid softCallTriggerPct < 100%!
    addCheck({
      kind: "CB_CALL_RATCHET",
      sheetName: it.softCallTriggerPct!.ref.sheet,
      category: "Soft-Call & Make-Whole Ratchet",
      title: "Soft-Call Trigger Threshold (>= 100%)",
      expectedValue: 100,
      actualValue: softCallPct,
      variance: softCallPct - 100,
      unit: "PCT",
      status: "FAIL",
      detail: `Invalid Soft-Call Trigger (${softCallPct.toFixed(1)}% < 100%): provisional call trigger must be at or above 100%.`,
      refs: [it.softCallTriggerPct!.ref],
    });
  }

  const addShares = it.makeWholeAddShares?.value;
  if (effRatio !== undefined && addShares !== undefined && it.ratchetTotalRatio) {
    const expTotRatio = effRatio + addShares;
    const diff = it.ratchetTotalRatio.value - expTotRatio;
    const ok = addShares >= -1e-9 && Math.abs(diff) <= Math.max(ratioTol, expTotRatio * 1e-3);
    addCheck({
      kind: "CB_CALL_RATCHET",
      sheetName: it.ratchetTotalRatio.ref.sheet,
      category: "Soft-Call & Make-Whole Ratchet",
      title: "Make-Whole Ratchet Total Ratio (Base Ratio + Additional Shares)",
      expectedValue: expTotRatio,
      actualValue: it.ratchetTotalRatio.value,
      variance: diff,
      unit: "RATIO",
      status: ok ? "PASS" : "FAIL",
      detail: addShares < 0
        ? `Invalid negative Make-Whole Additional Shares (${addShares.toFixed(4)}).`
        : ok
          ? `Make-Whole Ratchet Ratio (${it.ratchetTotalRatio.value.toFixed(4)}) ties to Base (${effRatio.toFixed(4)}) + Additional (${addShares.toFixed(4)}).`
          : `Ratchet Ratio break: expected ${expTotRatio.toFixed(4)} vs reported ${it.ratchetTotalRatio.value.toFixed(4)}.`,
      refs: [...(it.conversionRatio ? [it.conversionRatio.ref] : []), it.makeWholeAddShares!.ref, it.ratchetTotalRatio.ref],
    });
  } else if (addShares !== undefined && addShares < -1e-9) {
    addCheck({
      kind: "CB_CALL_RATCHET",
      sheetName: it.makeWholeAddShares!.ref.sheet,
      category: "Soft-Call & Make-Whole Ratchet",
      title: "Make-Whole Additional Shares Non-Negativity (>= 0)",
      expectedValue: 0,
      actualValue: addShares,
      variance: addShares,
      unit: "RATIO",
      status: "FAIL",
      detail: `Invalid negative Make-Whole Additional Shares (${addShares.toFixed(4)}).`,
      refs: [it.makeWholeAddShares!.ref],
    });
  }

  const effRatchetRatio = it.ratchetTotalRatio?.value ?? (effRatio !== undefined && addShares !== undefined ? effRatio + addShares : undefined);
  if (effRatchetRatio !== undefined && effRatchetRatio > 0 && it.ratchetEffectiveConvPrice) {
    const expEffCp = par / effRatchetRatio;
    const diff = it.ratchetEffectiveConvPrice.value - expEffCp;
    const ok = priceMatches(expEffCp, it.ratchetEffectiveConvPrice.value);
    addCheck({
      kind: "CB_CALL_RATCHET",
      sheetName: it.ratchetEffectiveConvPrice.ref.sheet,
      category: "Soft-Call & Make-Whole Ratchet",
      title: "Make-Whole Effective Conversion Price (Par / Ratchet Ratio)",
      expectedValue: expEffCp,
      actualValue: it.ratchetEffectiveConvPrice.value,
      variance: diff,
      unit: "PRICE",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Effective Ratchet Conversion Price (${fmtVal(it.ratchetEffectiveConvPrice.value, "PRICE", ccy)}) ties to Par / ${effRatchetRatio.toFixed(4)}.`
        : `Effective Ratchet Conversion Price mismatch: expected ${fmtVal(expEffCp, "PRICE", ccy)} vs reported ${fmtVal(it.ratchetEffectiveConvPrice.value, "PRICE", ccy)}.`,
      refs: [...(it.ratchetTotalRatio ? [it.ratchetTotalRatio.ref] : []), it.ratchetEffectiveConvPrice.ref],
    });
  }

  if (effRatchetRatio !== undefined && stockPrice !== undefined && it.ratchetValue) {
    const expRv = stockPrice * effRatchetRatio;
    const diff = it.ratchetValue.value - expRv;
    const ok = priceMatches(expRv, it.ratchetValue.value);
    addCheck({
      kind: "CB_CALL_RATCHET",
      sheetName: it.ratchetValue.ref.sheet,
      category: "Soft-Call & Make-Whole Ratchet",
      title: "Make-Whole Ratchet Value (Stock Price × Ratchet Ratio)",
      expectedValue: expRv,
      actualValue: it.ratchetValue.value,
      variance: diff,
      unit: "PRICE",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Make-Whole Ratchet Value (${fmtVal(it.ratchetValue.value, "PRICE", ccy)}) ties to ${fmtVal(stockPrice, "PRICE", ccy)} × ${effRatchetRatio.toFixed(4)}.`
        : `Ratchet Value break: expected ${fmtVal(expRv, "PRICE", ccy)} vs reported ${fmtVal(it.ratchetValue.value, "PRICE", ccy)}.`,
      refs: [it.stockPrice!.ref, it.ratchetValue.ref],
    });
  }

  // Multi-Tier Make-Whole Ratchet Schedule Proofs
  for (const row of data.ratchetSchedule) {
    if (effRatio !== undefined && row.additionalShares !== undefined && row.totalConversionRatio !== undefined) {
      const expTot = effRatio + row.additionalShares;
      const diff = row.totalConversionRatio - expTot;
      const ok = row.additionalShares >= -1e-9 && Math.abs(diff) <= Math.max(ratioTol, expTot * 1e-3);
      const rRefs = [
        data.ratchetRefs.get(`${row.col}:additionalShares`),
        data.ratchetRefs.get(`${row.col}:totalConversionRatio`),
      ].filter((r): r is ConvertibleArbCellRef => Boolean(r));
      addCheck({
        kind: "CB_CALL_RATCHET",
        sheetName: rRefs[0]?.sheet ?? data.sheetName,
        category: "Make-Whole Ratchet Table",
        title: `${row.tierLabel} Ratchet Ratio (Base + Add'l Shares)`,
        expectedValue: expTot,
        actualValue: row.totalConversionRatio,
        variance: diff,
        unit: "RATIO",
        status: ok ? "PASS" : "FAIL",
        detail: ok
          ? `${row.tierLabel} Ratchet Ratio (${row.totalConversionRatio.toFixed(4)}) ties to Base (${effRatio.toFixed(4)}) + ${row.additionalShares.toFixed(4)}.`
          : `${row.tierLabel} Ratchet Ratio break: expected ${expTot.toFixed(4)} vs reported ${row.totalConversionRatio.toFixed(4)}.`,
        refs: rRefs,
      });
    }
    if (row.stockPrice !== undefined && row.totalConversionRatio !== undefined && row.ratchetValue !== undefined) {
      const expVal = row.stockPrice * row.totalConversionRatio;
      const diff = row.ratchetValue - expVal;
      const ok = priceMatches(expVal, row.ratchetValue);
      const rRefs = [
        data.ratchetRefs.get(`${row.col}:stockPrice`),
        data.ratchetRefs.get(`${row.col}:totalConversionRatio`),
        data.ratchetRefs.get(`${row.col}:ratchetValue`),
      ].filter((r): r is ConvertibleArbCellRef => Boolean(r));
      addCheck({
        kind: "CB_CALL_RATCHET",
        sheetName: rRefs[0]?.sheet ?? data.sheetName,
        category: "Make-Whole Ratchet Table",
        title: `${row.tierLabel} Make-Whole Value (Takeout Price × Ratchet Ratio)`,
        expectedValue: expVal,
        actualValue: row.ratchetValue,
        variance: diff,
        unit: "PRICE",
        status: ok ? "PASS" : "FAIL",
        detail: ok
          ? `${row.tierLabel} Ratchet Value (${fmtVal(row.ratchetValue, "PRICE", ccy)}) ties to ${fmtVal(row.stockPrice, "PRICE", ccy)} × ${row.totalConversionRatio.toFixed(4)}.`
          : `${row.tierLabel} Ratchet Value break: expected ${fmtVal(expVal, "PRICE", ccy)} vs reported ${fmtVal(row.ratchetValue, "PRICE", ccy)}.`,
        refs: rRefs,
      });
    }
  }

  // Capped Call / Call Spread Overlay (RT130-12: explicit error message when cap < conversionPrice!)
  if (it.cappedCallCapPrice && stockPrice !== undefined && stockPrice > 0 && it.cappedCallEffectivePremiumPct) {
    const expCapPrem = ((it.cappedCallCapPrice.value - stockPrice) / stockPrice) * 100;
    const diff = it.cappedCallEffectivePremiumPct.value - expCapPrem;
    const capBelowConv = convPrice !== undefined && it.cappedCallCapPrice.value < convPrice - 1e-6;
    const ok = !capBelowConv && it.cappedCallCapPrice.value >= stockPrice - 1e-6 && Math.abs(diff) <= pctTol;
    addCheck({
      kind: "CB_CALL_RATCHET",
      sheetName: it.cappedCallEffectivePremiumPct.ref.sheet,
      category: "Capped Call Overlay",
      title: "Capped Call Effective Conversion Premium ((Cap − Stock) / Stock)",
      expectedValue: expCapPrem,
      actualValue: it.cappedCallEffectivePremiumPct.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: capBelowConv
        ? `Invalid Capped Call Cap (${fmtVal(it.cappedCallCapPrice.value, "PRICE", ccy)}) sits below Conversion Price (${fmtVal(convPrice, "PRICE", ccy)}).`
        : ok
          ? `Capped Call Effective Premium (${it.cappedCallEffectivePremiumPct.value.toFixed(2)}%) ties to Cap ${fmtVal(it.cappedCallCapPrice.value, "PRICE", ccy)} vs Stock ${fmtVal(stockPrice, "PRICE", ccy)}.`
          : `Capped Call Premium mismatch: computed ${expCapPrem.toFixed(2)}% vs reported ${it.cappedCallEffectivePremiumPct.value.toFixed(2)}%.`,
      refs: [it.cappedCallCapPrice.ref, it.stockPrice!.ref, it.cappedCallEffectivePremiumPct.ref],
    });
  }

  if (totalIssueSize !== undefined && it.netProceeds && (it.cappedCallCost || it.underwritingFees)) {
    const ccCost = Math.abs(it.cappedCallCost?.value ?? 0);
    const uwFees = Math.abs(it.underwritingFees?.value ?? 0);
    const expNet = totalIssueSize - uwFees - ccCost;
    const diff = it.netProceeds.value - expNet;
    const badExceedsGross = it.netProceeds.value > totalIssueSize + Math.max(materiality, 1);
    const ok = !badExceedsGross && moneyMatches(expNet, it.netProceeds.value, totalIssueSize);
    addCheck({
      kind: "CB_CALL_RATCHET",
      sheetName: it.netProceeds.ref.sheet,
      category: "Capped Call Overlay",
      title: "Net Convertible Proceeds (Gross Issue − Underwriting Fees − Capped Call Cost)",
      expectedValue: expNet,
      actualValue: it.netProceeds.value,
      variance: diff,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Net Proceeds (${formatConvertibleArbMoney(it.netProceeds.value, ccy)}) tie to Gross (${formatConvertibleArbMoney(totalIssueSize, ccy)}) − Fees − Capped Call.`
        : `Net Proceeds break: expected ${formatConvertibleArbMoney(expNet, ccy)} vs reported ${formatConvertibleArbMoney(it.netProceeds.value, ccy)}.`,
      refs: [
        it.totalIssueSize!.ref,
        ...(it.underwritingFees ? [it.underwritingFees.ref] : []),
        ...(it.cappedCallCost ? [it.cappedCallCost.ref] : []),
        it.netProceeds.ref,
      ],
    });
  }

  // ── 3. Convertible Arbitrage Greeks, Delta-Neutral Hedge & Carry Proofs ──
  const delta = it.delta?.value;
  if (delta !== undefined) {
    const validDelta = delta >= -1e-6 && delta <= 1.0 + 1e-6;
    addCheck({
      kind: "CB_GREEKS_HEDGE",
      sheetName: it.delta!.ref.sheet,
      category: "Greeks & Hedge Discipline",
      title: "Convertible Delta Bounds (0.00 <= Delta <= 1.00)",
      expectedValue: Math.min(1, Math.max(0, delta)),
      actualValue: delta,
      variance: validDelta ? 0 : delta - Math.min(1, Math.max(0, delta)),
      unit: "RATIO",
      status: validDelta ? "PASS" : "FAIL",
      detail: validDelta
        ? `Convertible Delta (${delta.toFixed(4)}) sits within valid call-option bounds [0.00, 1.00].`
        : `Invalid Convertible Delta (${delta.toFixed(4)}): must lie in [0.00, 1.00].`,
      refs: [it.delta!.ref],
    });
  }

  if (it.gamma && it.gamma.value < -1e-9) {
    addCheck({
      kind: "CB_GREEKS_HEDGE",
      sheetName: it.gamma.ref.sheet,
      category: "Greeks & Hedge Discipline",
      title: "Convertible Gamma Non-Negativity (Gamma >= 0)",
      expectedValue: 0,
      actualValue: it.gamma.value,
      variance: it.gamma.value,
      unit: "RATIO",
      status: "FAIL",
      detail: `Negative Gamma (${it.gamma.value.toFixed(4)}): long convertible bond convexity must be non-negative.`,
      refs: [it.gamma.ref],
    });
  }

  if (it.vega && it.vega.value < -1e-9) {
    addCheck({
      kind: "CB_GREEKS_HEDGE",
      sheetName: it.vega.ref.sheet,
      category: "Greeks & Hedge Discipline",
      title: "Convertible Vega Non-Negativity (Vega >= 0)",
      expectedValue: 0,
      actualValue: it.vega.value,
      variance: it.vega.value,
      unit: "RATIO",
      status: "FAIL",
      detail: `Negative Vega (${it.vega.value.toFixed(4)}): long embedded call option must be long volatility.`,
      refs: [it.vega.ref],
    });
  }

  if (it.impliedVolPct) {
    const iv = it.impliedVolPct.value;
    const status = iv <= 0 ? "FAIL" : iv > maxImpVol + 1e-6 ? "WARNING" : "PASS";
    addCheck({
      kind: "CB_GREEKS_HEDGE",
      sheetName: it.impliedVolPct.ref.sheet,
      category: "Greeks & Hedge Discipline",
      title: `Implied Volatility Bounds (0% < IV <= ${maxImpVol.toFixed(0)}%)`,
      expectedValue: maxImpVol,
      actualValue: iv,
      variance: iv - maxImpVol,
      unit: "PCT",
      status,
      detail: status === "FAIL"
        ? `Invalid Implied Volatility (${iv.toFixed(2)}% <= 0%).`
        : status === "WARNING"
          ? `Rich Implied Volatility (${iv.toFixed(2)}% > ${maxImpVol.toFixed(0)}% threshold).`
          : `Implied Volatility (${iv.toFixed(2)}%) within convertible-arb cheapness discipline.`,
      refs: [it.impliedVolPct.ref],
    });
  }

  if (it.theoreticalValue && bondPrice !== undefined && bondPriceRef && it.cheapnessDollars) {
    const expCheap = it.theoreticalValue.value - bondPrice;
    const diff = it.cheapnessDollars.value - expCheap;
    const ok = priceMatches(expCheap, it.cheapnessDollars.value);
    addCheck({
      kind: "CB_GREEKS_HEDGE",
      sheetName: it.cheapnessDollars.ref.sheet,
      category: "Greeks & Hedge Discipline",
      title: "Theoretical Cheapness / Arb Edge (Theoretical Value − Bond Price)",
      expectedValue: expCheap,
      actualValue: it.cheapnessDollars.value,
      variance: diff,
      unit: "PRICE",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Theoretical Edge (${fmtVal(it.cheapnessDollars.value, "PRICE", ccy)}) ties to Fair Value (${fmtVal(it.theoreticalValue.value, "PRICE", ccy)}) − Market (${fmtVal(bondPrice, "PRICE", ccy)}).`
        : `Theoretical Edge break: expected ${fmtVal(expCheap, "PRICE", ccy)} vs reported ${fmtVal(it.cheapnessDollars.value, "PRICE", ccy)}.`,
      refs: [it.theoreticalValue.ref, bondPriceRef, it.cheapnessDollars.ref],
    });
  }

  // Delta-Neutral Short Hedge & Arbitrage Carry Waterfall (RT130-12: reject negative delta / negative short shares!)
  const computedShortPerBond = effRatio !== undefined && delta !== undefined ? effRatio * delta : undefined;
  if (computedShortPerBond !== undefined && it.shortSharesPerBond) {
    const diff = it.shortSharesPerBond.value - computedShortPerBond;
    const invalidNeg = delta! < -1e-6 || effRatio! <= 0 || it.shortSharesPerBond.value < -1e-6;
    const ok = !invalidNeg && Math.abs(diff) <= Math.max(ratioTol, Math.abs(computedShortPerBond) * 1e-3);
    addCheck({
      kind: "CB_GREEKS_HEDGE",
      sheetName: it.shortSharesPerBond.ref.sheet,
      category: "Delta-Neutral Hedge & Carry",
      title: "Short Hedge Shares per Bond (Conversion Ratio × Delta)",
      expectedValue: computedShortPerBond,
      actualValue: it.shortSharesPerBond.value,
      variance: diff,
      unit: "SHARES",
      status: ok ? "PASS" : "FAIL",
      detail: invalidNeg
        ? `Invalid negative hedge ratio (${it.shortSharesPerBond.value.toFixed(4)} sh/bond with Delta ${delta!.toFixed(4)}).`
        : ok
          ? `Short Hedge (${it.shortSharesPerBond.value.toFixed(4)} sh/bond) ties to Ratio (${effRatio!.toFixed(4)}) × Delta (${delta!.toFixed(4)}).`
          : `Short Hedge per bond mismatch: expected ${computedShortPerBond.toFixed(4)} vs reported ${it.shortSharesPerBond.value.toFixed(4)}.`,
      refs: [...(it.conversionRatio ? [it.conversionRatio.ref] : []), it.delta!.ref, it.shortSharesPerBond.ref],
    });
  }

  const numBonds = totalIssueSize !== undefined && par > 0 ? totalIssueSize / par : undefined;
  const effShortPerBond = it.shortSharesPerBond?.value ?? computedShortPerBond;
  const computedTotalShortShares = numBonds !== undefined && effShortPerBond !== undefined ? numBonds * effShortPerBond : undefined;
  if (computedTotalShortShares !== undefined && it.totalShortShares) {
    const diff = it.totalShortShares.value - computedTotalShortShares;
    const invalidNeg = it.totalShortShares.value < -1e-6 || computedTotalShortShares < -1e-6;
    const ok = !invalidNeg && Math.abs(diff) <= Math.max(10, Math.abs(computedTotalShortShares) * 1e-3);
    addCheck({
      kind: "CB_GREEKS_HEDGE",
      sheetName: it.totalShortShares.ref.sheet,
      category: "Delta-Neutral Hedge & Carry",
      title: "Total Delta-Neutral Short Shares ((Notional / Par) × Short Shares/Bond)",
      expectedValue: computedTotalShortShares,
      actualValue: it.totalShortShares.value,
      variance: diff,
      unit: "SHARES",
      status: ok ? "PASS" : "FAIL",
      detail: invalidNeg
        ? `Invalid negative Total Short Shares (${fmtVal(it.totalShortShares.value, "SHARES", ccy)}).`
        : ok
          ? `Total Short Shares (${fmtVal(it.totalShortShares.value, "SHARES", ccy)}) ties cleanly to Notional / Par × Hedge Ratio.`
          : `Total Short Shares mismatch: expected ${fmtVal(computedTotalShortShares, "SHARES", ccy)} vs reported ${fmtVal(it.totalShortShares.value, "SHARES", ccy)}.`,
      refs: [it.totalIssueSize!.ref, it.totalShortShares.ref],
    });
  }

  const effTotalShortShares = it.totalShortShares?.value ?? computedTotalShortShares;
  const computedShortProceeds = effTotalShortShares !== undefined && stockPrice !== undefined ? effTotalShortShares * stockPrice : undefined;
  if (computedShortProceeds !== undefined && it.shortSaleProceeds) {
    const diff = it.shortSaleProceeds.value - computedShortProceeds;
    const ok = computedShortProceeds >= -1e-6 && moneyMatches(computedShortProceeds, it.shortSaleProceeds.value, computedShortProceeds);
    addCheck({
      kind: "CB_GREEKS_HEDGE",
      sheetName: it.shortSaleProceeds.ref.sheet,
      category: "Delta-Neutral Hedge & Carry",
      title: "Short Sale Proceeds (Total Short Shares × Stock Price)",
      expectedValue: computedShortProceeds,
      actualValue: it.shortSaleProceeds.value,
      variance: diff,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Short Sale Proceeds (${formatConvertibleArbMoney(it.shortSaleProceeds.value, ccy)}) tie to Short Shares × Stock Price.`
        : `Short Sale Proceeds break: expected ${formatConvertibleArbMoney(computedShortProceeds, ccy)} vs reported ${formatConvertibleArbMoney(it.shortSaleProceeds.value, ccy)}.`,
      refs: [...(it.totalShortShares ? [it.totalShortShares.ref] : []), it.stockPrice!.ref, it.shortSaleProceeds.ref],
    });
  }

  const effShortProceeds = it.shortSaleProceeds?.value ?? computedShortProceeds;
  const computedCouponInc = totalIssueSize !== undefined && couponPct !== undefined ? totalIssueSize * (couponPct / 100) : undefined;
  if (computedCouponInc !== undefined && it.annualCouponIncome) {
    const diff = it.annualCouponIncome.value - computedCouponInc;
    const ok = moneyMatches(computedCouponInc, it.annualCouponIncome.value, Math.max(computedCouponInc, 1));
    addCheck({
      kind: "CB_GREEKS_HEDGE",
      sheetName: it.annualCouponIncome.ref.sheet,
      category: "Delta-Neutral Hedge & Carry",
      title: "Annual Coupon Income (Total Issue Size × Coupon %)",
      expectedValue: computedCouponInc,
      actualValue: it.annualCouponIncome.value,
      variance: diff,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Annual Coupon Income (${formatConvertibleArbMoney(it.annualCouponIncome.value, ccy)}) ties to Notional × ${couponPct!.toFixed(2)}%.`
        : `Annual Coupon Income mismatch: expected ${formatConvertibleArbMoney(computedCouponInc, ccy)} vs reported ${formatConvertibleArbMoney(it.annualCouponIncome.value, ccy)}.`,
      refs: [it.totalIssueSize!.ref, it.couponRatePct!.ref, it.annualCouponIncome.ref],
    });
  }

  const rebateRate = it.shortRebateRatePct?.value;
  const computedRebateInc = effShortProceeds !== undefined && rebateRate !== undefined ? effShortProceeds * (rebateRate / 100) : undefined;
  if (computedRebateInc !== undefined && it.annualShortRebateIncome) {
    const diff = it.annualShortRebateIncome.value - computedRebateInc;
    const ok = moneyMatches(computedRebateInc, it.annualShortRebateIncome.value, Math.max(Math.abs(computedRebateInc), 1));
    addCheck({
      kind: "CB_GREEKS_HEDGE",
      sheetName: it.annualShortRebateIncome.ref.sheet,
      category: "Delta-Neutral Hedge & Carry",
      title: "Annual Short Rebate Income (Short Proceeds × Rebate Rate)",
      expectedValue: computedRebateInc,
      actualValue: it.annualShortRebateIncome.value,
      variance: diff,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Short Rebate Income (${formatConvertibleArbMoney(it.annualShortRebateIncome.value, ccy)}) ties to Short Proceeds × ${rebateRate!.toFixed(2)}%.`
        : `Short Rebate Income break: expected ${formatConvertibleArbMoney(computedRebateInc, ccy)} vs reported ${formatConvertibleArbMoney(it.annualShortRebateIncome.value, ccy)}.`,
      refs: [...(it.shortSaleProceeds ? [it.shortSaleProceeds.ref] : []), it.shortRebateRatePct!.ref, it.annualShortRebateIncome.ref],
    });
  }

  const effCouponInc = it.annualCouponIncome?.value ?? computedCouponInc;
  const effRebateInc = it.annualShortRebateIncome?.value ?? computedRebateInc;
  const divOutflow = Math.abs(it.annualShortDividendOutflow?.value ?? (effTotalShortShares !== undefined ? effTotalShortShares * divPerShare : 0));
  const finCost = Math.abs(it.annualFinancingCost?.value ?? 0);
  const computedNetCarry =
    effCouponInc !== undefined && effRebateInc !== undefined
      ? effCouponInc + effRebateInc - divOutflow - finCost
      : undefined;
  if (computedNetCarry !== undefined && it.netAnnualCarry) {
    if (!it.annualFinancingCost) {
      warnings.push("Annual Repo/Bond Financing Cost row not found in model; Net Annual Arbitrage Carry verified assuming unlevered ($0) financing cost.");
    }
    const diff = it.netAnnualCarry.value - computedNetCarry;
    const ok = moneyMatches(computedNetCarry, it.netAnnualCarry.value, Math.max(Math.abs(effCouponInc!), Math.abs(computedNetCarry), 1));
    addCheck({
      kind: "CB_GREEKS_HEDGE",
      sheetName: it.netAnnualCarry.ref.sheet,
      category: "Delta-Neutral Hedge & Carry",
      title: "Net Annual Arbitrage Carry (Coupon + Short Rebate − |Short Div| − |Financing|)",
      expectedValue: computedNetCarry,
      actualValue: it.netAnnualCarry.value,
      variance: diff,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Net Annual Carry (${formatConvertibleArbMoney(it.netAnnualCarry.value, ccy)}) ties cleanly to Coupon + Short Rebate − Div Outflow − Financing.`
        : `Net Carry waterfall break: computed ${formatConvertibleArbMoney(computedNetCarry, ccy)} vs reported ${formatConvertibleArbMoney(it.netAnnualCarry.value, ccy)}.`,
      refs: [
        ...(it.annualCouponIncome ? [it.annualCouponIncome.ref] : []),
        ...(it.annualShortRebateIncome ? [it.annualShortRebateIncome.ref] : []),
        ...(it.annualShortDividendOutflow ? [it.annualShortDividendOutflow.ref] : []),
        ...(it.annualFinancingCost ? [it.annualFinancingCost.ref] : []),
        it.netAnnualCarry.ref,
      ],
    });
  }

  const effNetCarry = it.netAnnualCarry?.value ?? computedNetCarry;
  const computedCarryPct = effNetCarry !== undefined && totalIssueSize !== undefined && totalIssueSize > 0 ? (effNetCarry / totalIssueSize) * 100 : undefined;
  if (computedCarryPct !== undefined && it.netCarryPct) {
    const diff = it.netCarryPct.value - computedCarryPct;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= pctTol;
    addCheck({
      kind: "CB_GREEKS_HEDGE",
      sheetName: it.netCarryPct.ref.sheet,
      category: "Delta-Neutral Hedge & Carry",
      title: "Net Arbitrage Carry % (Net Annual Carry / Total Issue Size)",
      expectedValue: computedCarryPct,
      actualValue: it.netCarryPct.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Net Carry % (${it.netCarryPct.value.toFixed(2)}%) ties to Net Carry / Notional.`
        : `Net Carry % mismatch: computed ${computedCarryPct.toFixed(2)}% vs reported ${it.netCarryPct.value.toFixed(2)}%.`,
      refs: [...(it.netAnnualCarry ? [it.netAnnualCarry.ref] : []), it.totalIssueSize!.ref, it.netCarryPct.ref],
    });
  }

  const effCarryPct = it.netCarryPct?.value ?? computedCarryPct;
  if (effCarryPct !== undefined) {
    const okCarry = effCarryPct >= minCarryPct - 1e-6;
    addCheck({
      kind: "CB_GREEKS_HEDGE",
      sheetName: it.netCarryPct?.ref.sheet ?? it.netAnnualCarry?.ref.sheet ?? data.sheetName,
      category: "Delta-Neutral Hedge & Carry",
      title: `Arbitrage Carry Floor (>= ${minCarryPct.toFixed(2)}%)`,
      expectedValue: minCarryPct,
      actualValue: effCarryPct,
      variance: effCarryPct - minCarryPct,
      unit: "PCT",
      status: okCarry ? "PASS" : "WARNING",
      detail: okCarry
        ? `Net Arbitrage Carry (${effCarryPct.toFixed(2)}%) clears desk carry floor (${minCarryPct.toFixed(2)}%).`
        : `Negative Carry Drag (${effCarryPct.toFixed(2)}% < ${minCarryPct.toFixed(2)}% floor) erodes gamma-trading P&L.`,
      refs: [...(it.netCarryPct ? [it.netCarryPct.ref] : it.netAnnualCarry ? [it.netAnnualCarry.ref] : [])],
    });
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  let overallStatus: ConvertibleArbReport["overallStatus"];
  let convArbScore = 0;
  let convArbGrade: ConvertibleArbMetrics["convArbGrade"] = "N/A";
  if (checks.length === 0) {
    overallStatus = "INCOMPLETE";
  } else {
    convArbScore = Math.max(0, Math.min(100, Math.round(100 - failCount * 20 - warningCount * 8)));
    if (failCount > 0) {
      overallStatus = "FAIL";
      convArbScore = Math.min(convArbScore, 69);
    } else if (warningCount > 0) {
      overallStatus = "WARNING";
      convArbScore = Math.min(convArbScore, 89);
    } else {
      overallStatus = "PASS";
    }
    if (convArbScore >= 95) convArbGrade = "A+";
    else if (convArbScore >= 88) convArbGrade = "A";
    else if (convArbScore >= 80) convArbGrade = "B";
    else if (convArbScore >= 70) convArbGrade = "C";
    else if (convArbScore >= 60) convArbGrade = "D";
    else convArbGrade = "F";
  }

  const metrics: ConvertibleArbMetrics = {
    currency: ccy,
    parFaceValue: it.parFaceValue?.value ?? par,
    totalIssueSize,
    stockPrice,
    conversionPrice: convPrice,
    conversionRatio: effRatio,
    parityValue: effParity,
    parityPctOfPar: it.parityPctOfPar?.value ?? (effParity !== undefined && par > 0 ? (effParity / par) * 100 : undefined),
    bondPrice,
    conversionPremiumDollars: it.conversionPremiumDollars?.value ?? (bondPrice !== undefined && effParity !== undefined ? bondPrice - effParity : undefined),
    conversionPremiumPct: it.conversionPremiumPct?.value ?? (bondPrice !== undefined && effParity !== undefined && effParity > 0 ? ((bondPrice - effParity) / effParity) * 100 : undefined),
    couponRatePct: couponPct,
    annualCouponPerBond: effCouponPerBond,
    maturityYears: matYears,
    riskFreeRatePct: rf,
    creditSpreadPct: cs,
    straightCreditYieldPct: effCreditYield,
    bondFloorValue: effFloor,
    investmentPremiumPct: it.investmentPremiumPct?.value ?? (bondPrice !== undefined && effFloor !== undefined && effFloor > 0 ? ((bondPrice - effFloor) / effFloor) * 100 : undefined),
    currentYieldPct: effCurrYield,
    stockDividendPerShare: it.stockDividendPerShare?.value,
    stockDividendYieldPct: effDivYield,
    yieldAdvantagePct: it.yieldAdvantagePct?.value ?? (effCurrYield !== undefined && effDivYield !== undefined ? effCurrYield - effDivYield : undefined),
    breakevenYears: it.breakevenYears?.value,
    softCallTriggerPct: softCallPct,
    softCallTriggerPrice: it.softCallTriggerPrice?.value,
    makeWholeAddShares: addShares,
    ratchetTotalRatio: effRatchetRatio,
    ratchetEffectiveConvPrice: it.ratchetEffectiveConvPrice?.value,
    ratchetValue: it.ratchetValue?.value,
    cappedCallCapPrice: it.cappedCallCapPrice?.value,
    cappedCallEffectivePremiumPct: it.cappedCallEffectivePremiumPct?.value,
    cappedCallCost: it.cappedCallCost?.value,
    underwritingFees: it.underwritingFees?.value,
    netProceeds: it.netProceeds?.value,
    delta,
    gamma: it.gamma?.value,
    vega: it.vega?.value,
    impliedVolPct: it.impliedVolPct?.value,
    theoreticalValue: it.theoreticalValue?.value,
    cheapnessDollars: it.cheapnessDollars?.value,
    shortSharesPerBond: effShortPerBond,
    totalShortShares: effTotalShortShares,
    shortSaleProceeds: effShortProceeds,
    shortRebateRatePct: rebateRate,
    annualCouponIncome: effCouponInc,
    annualShortRebateIncome: effRebateInc,
    annualShortDividendOutflow: it.annualShortDividendOutflow?.value,
    annualFinancingCost: it.annualFinancingCost?.value,
    netAnnualCarry: effNetCarry,
    netCarryPct: effCarryPct,
    convArbScore,
    convArbGrade,
  };

  return {
    engine: "Crossfoot Institutional Convertible Bond Arbitrage & Greeks Engine",
    version: CROSSFOOT_VERSION,
    sourceName: input.sourceName ?? data.sheetName,
    evaluatedAtIso: new Date().toISOString(),
    overallStatus,
    metrics,
    ratchetSchedule: data.ratchetSchedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

// RT130-16: Escape pipes, newlines, BiDi/invisible controls, HTML brackets, and Markdown link brackets!
function escMdCell(raw: string): string {
  return raw
    .replace(/[\r\n\u2028\u2029]+/g, " ")
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\|/g, "\\|")
    .replace(/`/g, "\\`")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\[/g, "\\[")
    .replace(/\]/g, "\\]")
    .trim();
}

export function renderConvertibleArbMarkdown(report: ConvertibleArbReport, engagement?: EngagementMetadata): string {
  const m = report.metrics;
  const safeCcy = sanitizeCurrency(m.currency) ?? "USD";
  const f = (v: number | undefined, u: ConvertibleArbAuditCheck["unit"]) => escMdCell(fmtVal(v, u, safeCcy));
  const engBits: string[] = [];
  if (engagement?.clientName?.trim()) engBits.push(`Client: ${escMdCell(engagement.clientName)}`);
  if (engagement?.engagementPeriod?.trim()) engBits.push(`Period: ${escMdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy?.trim()) engBits.push(`Prepared By: ${escMdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer?.trim()) engBits.push(`Reviewer: ${escMdCell(engagement.reviewer)}`);
  const lines: string[] = [
    `# Convertible Bond Arbitrage, Parity, Ratchet & Greeks Audit Memo`,
    ``,
    `- **Source:** ${escMdCell(report.sourceName)}`,
    ...(engBits.length > 0 ? [`- **Engagement:** ${engBits.join(" · ")}`] : []),
    `- **Engine:** ${escMdCell(report.engine)} (v${escMdCell(report.version)})`,
    `- **Status:** **${report.overallStatus}** — Score **${m.convArbScore}/100 (${m.convArbGrade})** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    `- **Currency:** ${safeCcy}`,
    ``,
    `## Key Convertible Arbitrage & Structuring Metrics`,
    `| Metric | Value |`,
    `| --- | ---: |`,
    `| Bond Price / Parity / Bond Floor | ${f(m.bondPrice, "PRICE")} / ${f(m.parityValue, "PRICE")} / ${f(m.bondFloorValue, "PRICE")} |`,
    `| Conversion Ratio / Conversion Premium | ${f(m.conversionRatio, "RATIO")} / ${f(m.conversionPremiumPct, "PCT")} |`,
    `| Soft-Call Trigger / Ratchet Ratio | ${f(m.softCallTriggerPrice, "PRICE")} / ${f(m.ratchetTotalRatio, "RATIO")} |`,
    `| Delta / Implied Vol / Cheapness | ${f(m.delta, "RATIO")} / ${f(m.impliedVolPct, "PCT")} / ${f(m.cheapnessDollars, "PRICE")} |`,
    `| Net Annual Arbitrage Carry | ${f(m.netAnnualCarry, "MONEY")} (${f(m.netCarryPct, "PCT")}) |`,
    ``,
    `## Audit Check Ledger`,
    `| ID | Category | Check | Expected | Actual | Status |`,
    `| --- | --- | --- | ---: | ---: | :---: |`,
  ];

  for (const c of report.checks) {
    lines.push(
      `| ${escMdCell(c.id)} | ${escMdCell(c.category)} | ${escMdCell(c.title)} | ${f(c.expectedValue, c.unit)} | ${f(c.actualValue, c.unit)} | **${c.status}** |`,
    );
  }

  if (report.ratchetSchedule.length > 0) {
    lines.push(
      ``,
      `## Make-Whole Fundamental Change Ratchet Schedule`,
      `| Tier | Takeout Stock Price | Additional Shares | Total Conversion Ratio | Make-Whole Ratchet Value |`,
      `| --- | ---: | ---: | ---: | ---: |`,
    );
    for (const r of report.ratchetSchedule) {
      lines.push(
        `| ${escMdCell(r.tierLabel)} | ${f(r.stockPrice, "PRICE")} | ${f(r.additionalShares, "RATIO")} | ${f(r.totalConversionRatio, "RATIO")} | ${f(r.ratchetValue, "PRICE")} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings`);
    for (const w of report.warnings) lines.push(`- ${escMdCell(w)}`);
  }

  return lines.join("\n");
}
