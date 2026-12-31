/**
 * Crossfoot v13.9.0 — Enterprise Platform Super-Engine #17:
 * Institutional Direct Lending, Unitranche First-Out / Last-Out (FOLO) AAL Waterfall
 * & Private Credit Deal Pricing Audit Engine
 *
 * Deterministic, zero-upload verification of Direct Lending / Private Credit Unitranche models:
 *  1. Unitranche Tranche Split, Ownership Shares & Attachment/Detachment Leverage Proofs
 *     (First-Out + Last-Out === Total Unitranche; FO Leverage, Total Leverage, Net Leverage)
 *  2. All-In Coupon, SOFR Floor, OID Amortization Yield-to-3Y-Takeout & AAL Skim Conservation
 *     (Effective Base === max(SOFR, Floor); Blended Coupon; FO Yield; LO Enhanced Spread & Yield;
 *      FO Interest + LO Interest === Gross Unitranche Interest; Net Funded Proceeds === Principal - OID)
 *  3. Delayed-Draw Term Loan (DDTL) Commitment/Ticking Fees, Multi-Period Draw/Amort Schedule,
 *     Call Protection / Prepayment Penalty & Maintenance Covenants (FCCR & Max Leverage Cushion)
 *  4. Agreement Among Lenders (AAL) Enforcement / Distress Waterfall Recovery Proofs
 *     (First-Out Priority Recovery -> Last-Out Residual Recovery; Zero Value Leakage)
 *  5. Fail-Closed Formula Error Gate, Hidden-Sheet Isolation, Currency-Guarded Multi-Sheet & Multi-Page PDF Parity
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

export interface DirectLendingCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type DirectLendingCheckKind =
  | "DL_EVAL_ERROR"
  | "DL_FOLO_STRUCTURE"
  | "DL_AAL_SKIM_YIELD"
  | "DL_DDTL_COVENANTS"
  | "DL_AAL_ENFORCEMENT";

export interface DirectLendingAuditCheck {
  id: string;
  kind: DirectLendingCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "YEARS";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: DirectLendingCellRef[];
}

export interface DirectLendingSchedulePeriod {
  periodLabel: string;
  col: number;
  openingDrawn?: number;
  newDdtlDraws?: number;
  scheduledAmort?: number;
  endingDrawn?: number;
  undrawnDdtl?: number;
  cashInterest?: number;
  tickingFee?: number;
  totalInterestAndFees?: number;
  totalDebtService?: number;
}

export interface DirectLendingMetrics {
  currency: string;
  adjustedEbitda?: number;
  unrestrictedCash?: number;
  totalUnitranchePrincipal?: number;
  firstOutPrincipal?: number;
  lastOutPrincipal?: number;
  firstOutSharePct?: number;
  lastOutSharePct?: number;
  firstOutLeverageX?: number;
  totalLeverageX?: number;
  netLeverageX?: number;
  sofrRatePct?: number;
  sofrFloorPct?: number;
  effectiveBaseRatePct?: number;
  unitrancheSpreadPct?: number;
  allInUnitrancheCouponPct?: number;
  grossAnnualInterest?: number;
  firstOutSpreadPct?: number;
  aalSkimPct?: number;
  firstOutYieldPct?: number;
  firstOutAnnualInterest?: number;
  lastOutEnhancedSpreadPct?: number;
  lastOutEnhancedYieldPct?: number;
  lastOutAnnualInterest?: number;
  oidPct?: number;
  oidDiscountAmount?: number;
  upfrontFees?: number;
  netFundedProceeds?: number;
  takeoutYears?: number;
  yieldToTakeoutPct?: number;
  ddtlCommitment?: number;
  ddtlDrawn?: number;
  ddtlUndrawn?: number;
  ddtlTickingFeePct?: number;
  ddtlAnnualTickingFee?: number;
  maintenanceCapex?: number;
  cashTaxes?: number;
  scheduledAmortization?: number;
  fccrX?: number;
  maxLeverageCovenantX?: number;
  leverageCushionPct?: number;
  callPricePct?: number;
  prepaymentPenalty?: number;
  enforcementRecoveryPool?: number;
  firstOutRecovery?: number;
  firstOutRecoveryPct?: number;
  lastOutRecovery?: number;
  lastOutRecoveryPct?: number;
  totalUnitrancheRecovery?: number;
  unitrancheScore: number;
  unitrancheGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface DirectLendingInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface DirectLendingOptions {
  maxFirstOutLeverageX?: number;
  maxTotalLeverageX?: number;
  minFccrX?: number;
  materiality?: number;
  currency?: string;
}

export interface DirectLendingReport {
  engine: string;
  version: string;
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: DirectLendingMetrics;
  ddtlSchedule: DirectLendingSchedulePeriod[];
  checks: DirectLendingAuditCheck[];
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

function ccySym(ccy: string): string {
  return CCY_SYMBOLS[ccy.toUpperCase()] ?? `${ccy.toUpperCase()} `;
}

function cleanZero(n: number, eps = 1e-9): number {
  return Math.abs(n) < eps ? 0 : n;
}

export function formatDirectLendingMoney(v: number, ccy: string): string {
  if (!Number.isFinite(v)) return "—";
  const n = cleanZero(v, 1e-4);
  const sign = n < 0 ? "-" : "";
  const abs = Math.abs(n);
  const sym = ccySym(ccy);
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function fmtMoney(v: number, ccy: string): string {
  return formatDirectLendingMoney(v, ccy);
}

function fmtVal(v: number | undefined, unit: DirectLendingAuditCheck["unit"], ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const n = cleanZero(v);
  if (unit === "MONEY") return fmtMoney(n, ccy);
  if (unit === "PCT") return `${n.toFixed(2)}%`;
  if (unit === "MULTIPLE") return `${n.toFixed(2)}×`;
  return `${n.toFixed(2)}y`;
}

// RT129-01: Check US$/USD BEFORE S$, and anchor every currency token with (?<![A-Za-z]) so
// "US$" never matches SGD ("S$") and "EBITDA$"/"ARR$"/"LOC$"/"INT$" never false-trigger AUD/BRL/CAD/TWD!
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

// RT129-10: Reuse decimal.ts hardened detectScaleBanner() per title cell + extended currency prefixes,
// rejecting prose like "operates in millions of households" and supporting shorthand ($M)/($K)/($B)!
function detectBannerScaleFromCells(titleCells: string[]): number | undefined {
  for (const raw of titleCells) {
    const t = raw.trim();
    if (!t || t.length > 140) continue;
    const lower = t.toLowerCase();
    if (/\b(?:thousands?|millions?|billions?)\s+of\b/.test(lower)) continue;
    const fromCore = Number(detectScaleBanner(t));
    if (fromCore > 1) return fromCore;
    // Extended currency shorthand prefixes (C$M, A$M, NZ$M, HK$M, S$M, ₹M, CHF mm, etc.)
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

function isHiddenSheet(s: XlsxSheetModel): boolean {
  return Boolean(s.hidden);
}

interface CellNumMeta {
  value: number;
  isPctFmt: boolean;
  wasPctText: boolean;
  wasBpsText: boolean;
}

// RT129-03: Track whether value came from "%"-suffixed text ("5.25%") or "bps"-suffixed text ("50 bps")
// so text-stored percent strings are NEVER double-multiplied by 100!
function cellNumMeta(cell: XlsxCellModel | undefined): CellNumMeta | undefined {
  if (!cell) return undefined;
  const numFmtPct = Boolean(cell.numFmt && /%/.test(cell.numFmt));
  if (typeof cell.evaluatedValue === "number" && Number.isFinite(cell.evaluatedValue)) {
    return { value: cell.evaluatedValue, isPctFmt: numFmtPct, wasPctText: false, wasBpsText: false };
  }
  if (typeof cell.cachedValue === "number" && Number.isFinite(cell.cachedValue)) {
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
      if (p.isPercent || /%/.test(strVal)) {
        return { value: val, isPctFmt: false, wasPctText: true, wasBpsText: false };
      }
      if (p.isBps || /\bbps\b|\bbasis\s*points?\b/i.test(strVal)) {
        return { value: val, isPctFmt: false, wasPctText: false, wasBpsText: true };
      }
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
  ref: DirectLendingCellRef;
  isPctFormatted?: boolean;
  wasPctText?: boolean;
  isBps?: boolean;
}

interface ExtractedDealData {
  sheetName: string;
  currency: string;
  scale: number;
  currencyExplicit: boolean;
  evalErrors: Array<{ sheet: string; address: string; code: string; formula?: string }>;
  adjustedEbitda?: ExtractedItem;
  unrestrictedCash?: ExtractedItem;
  totalUnitranchePrincipal?: ExtractedItem;
  firstOutPrincipal?: ExtractedItem;
  lastOutPrincipal?: ExtractedItem;
  firstOutSharePct?: ExtractedItem;
  lastOutSharePct?: ExtractedItem;
  firstOutLeverageX?: ExtractedItem;
  totalLeverageX?: ExtractedItem;
  netLeverageX?: ExtractedItem;
  sofrRatePct?: ExtractedItem;
  sofrFloorPct?: ExtractedItem;
  effectiveBaseRatePct?: ExtractedItem;
  unitrancheSpreadPct?: ExtractedItem;
  allInUnitrancheCouponPct?: ExtractedItem;
  grossAnnualInterest?: ExtractedItem;
  firstOutSpreadPct?: ExtractedItem;
  aalSkimPct?: ExtractedItem;
  firstOutYieldPct?: ExtractedItem;
  firstOutAnnualInterest?: ExtractedItem;
  lastOutEnhancedSpreadPct?: ExtractedItem;
  lastOutEnhancedYieldPct?: ExtractedItem;
  lastOutAnnualInterest?: ExtractedItem;
  oidPct?: ExtractedItem;
  oidDiscountAmount?: ExtractedItem;
  upfrontFees?: ExtractedItem;
  netFundedProceeds?: ExtractedItem;
  takeoutYears?: ExtractedItem;
  yieldToTakeoutPct?: ExtractedItem;
  ddtlCommitment?: ExtractedItem;
  ddtlDrawn?: ExtractedItem;
  ddtlUndrawn?: ExtractedItem;
  ddtlTickingFeePct?: ExtractedItem;
  ddtlAnnualTickingFee?: ExtractedItem;
  maintenanceCapex?: ExtractedItem;
  cashTaxes?: ExtractedItem;
  scheduledAmortization?: ExtractedItem;
  fccrX?: ExtractedItem;
  maxLeverageCovenantX?: ExtractedItem;
  leverageCushionPct?: ExtractedItem;
  callPricePct?: ExtractedItem;
  prepaymentPenalty?: ExtractedItem;
  enforcementRecoveryPool?: ExtractedItem;
  firstOutRecovery?: ExtractedItem;
  firstOutRecoveryPct?: ExtractedItem;
  lastOutRecovery?: ExtractedItem;
  lastOutRecoveryPct?: ExtractedItem;
  totalUnitrancheRecovery?: ExtractedItem;
  ddtlSchedule: DirectLendingSchedulePeriod[];
  scheduleRefs: Map<string, DirectLendingCellRef>;
}

const SCALAR_KEYS = [
  "adjustedEbitda",
  "unrestrictedCash",
  "totalUnitranchePrincipal",
  "firstOutPrincipal",
  "lastOutPrincipal",
  "firstOutSharePct",
  "lastOutSharePct",
  "firstOutLeverageX",
  "totalLeverageX",
  "netLeverageX",
  "sofrRatePct",
  "sofrFloorPct",
  "effectiveBaseRatePct",
  "unitrancheSpreadPct",
  "allInUnitrancheCouponPct",
  "grossAnnualInterest",
  "firstOutSpreadPct",
  "aalSkimPct",
  "firstOutYieldPct",
  "firstOutAnnualInterest",
  "lastOutEnhancedSpreadPct",
  "lastOutEnhancedYieldPct",
  "lastOutAnnualInterest",
  "oidPct",
  "oidDiscountAmount",
  "upfrontFees",
  "netFundedProceeds",
  "takeoutYears",
  "yieldToTakeoutPct",
  "ddtlCommitment",
  "ddtlDrawn",
  "ddtlUndrawn",
  "ddtlTickingFeePct",
  "ddtlAnnualTickingFee",
  "maintenanceCapex",
  "cashTaxes",
  "scheduledAmortization",
  "fccrX",
  "maxLeverageCovenantX",
  "leverageCushionPct",
  "callPricePct",
  "prepaymentPenalty",
  "enforcementRecoveryPool",
  "firstOutRecovery",
  "firstOutRecoveryPct",
  "lastOutRecovery",
  "lastOutRecoveryPct",
  "totalUnitrancheRecovery",
] as const;

type ScalarKey = (typeof SCALAR_KEYS)[number];

const RATE_PCT_KEYS = new Set<ScalarKey>([
  "sofrRatePct",
  "sofrFloorPct",
  "effectiveBaseRatePct",
  "unitrancheSpreadPct",
  "allInUnitrancheCouponPct",
  "firstOutSpreadPct",
  "aalSkimPct",
  "firstOutYieldPct",
  "lastOutEnhancedSpreadPct",
  "lastOutEnhancedYieldPct",
  "oidPct",
  "yieldToTakeoutPct",
  "ddtlTickingFeePct",
]);

const SHARE_PCT_KEYS = new Set<ScalarKey>([
  "firstOutSharePct",
  "lastOutSharePct",
  "firstOutRecoveryPct",
  "lastOutRecoveryPct",
  "leverageCushionPct",
]);

const PCT_KEYS = new Set<ScalarKey>([
  ...RATE_PCT_KEYS,
  ...SHARE_PCT_KEYS,
  "callPricePct",
]);

const UNSCALED_KEYS = new Set<ScalarKey>([
  ...PCT_KEYS,
  "firstOutLeverageX",
  "totalLeverageX",
  "netLeverageX",
  "takeoutYears",
  "fccrX",
  "maxLeverageCovenantX",
]);

// RT129-02 + RT129-03 + RT129-14: Rate-convention aware percent normalization!
//  - Text "%" cells ("5.25%") stay 5.25 (never multiplied by 100 again)
//  - Text/label bps cells ("50 bps") divide by 100 -> 0.50%
//  - Excel %-formatted numeric cells (numFmt "%", value 0.0525) multiply by 100 -> 5.25%
//  - Unformatted numeric rate cells: if sheetUsesPctPoints (any sibling unformatted rate > 1 && < 50), keep raw (0.50 -> 0.50%); else decimal in (0, 0.5] scales * 100
//  - Call price: scale by 100 ONLY if numFmt "%" and raw in [0.5, 2.5], OR unformatted raw in [0.8, 1.5] (so raw=2.0 stays 2.0 and fails >=100% check!)
function normalizePctValue(
  raw: number,
  key: ScalarKey,
  isPctFmt: boolean,
  wasPctText: boolean,
  isBps: boolean,
  sheetUsesPctPoints: boolean,
): number {
  if (isBps) return raw / 100;
  if (wasPctText) return raw;
  if (key === "callPricePct") {
    if (isPctFmt && raw >= 0.5 && raw <= 2.5) return raw * 100;
    if (!isPctFmt && raw >= 0.8 && raw <= 1.5) return raw * 100;
    return raw;
  }
  if (isPctFmt) return raw * 100;
  if (SHARE_PCT_KEYS.has(key)) {
    if (Math.abs(raw) <= 1.0 && raw !== 0) return raw * 100;
    return raw;
  }
  if (sheetUsesPctPoints) return raw;
  if (Math.abs(raw) > 0 && Math.abs(raw) <= 0.5) return raw * 100;
  return raw;
}

// RT129-12: Tightened label classifier preventing fee/coverage/growth-capex hijacks & supporting reversed word orders + currency-suffixed ticking fees!
function classifyDealLabel(rawLabel: string): ScalarKey | null {
  const s = rawLabel.toLowerCase().replace(/\s+/g, " ").trim();
  if (!s || s.length < 3) return null;

  // 1. Enforcement / Distress Recovery Waterfall
  if (/\b(?:distressed\s*(?:enterprise\s*value|ev)|enforcement\s*(?:recovery\s*)?(?:pool|value|proceeds)|collateral\s*recovery\s*(?:pool|value)|waterfall\s*(?:recovery\s*)?pool)\b/.test(s)) {
    return "enforcementRecoveryPool";
  }
  if (/\b(?:first[\s-]*out|fo)\b.*\brecovery\b/.test(s)) {
    if (/%|\brate\b|\bpct\b/.test(s)) return "firstOutRecoveryPct";
    return "firstOutRecovery";
  }
  if (/\b(?:last[\s-]*out|lo)\b.*\brecovery\b/.test(s)) {
    if (/%|\brate\b|\bpct\b/.test(s)) return "lastOutRecoveryPct";
    return "lastOutRecovery";
  }
  if (/\btotal\s*(?:unitranche\s*)?recovery\b/.test(s) && !/%|\brate\b|\bpct\b/.test(s)) {
    return "totalUnitrancheRecovery";
  }

  // 2. Maintenance Covenants, FCCR & Call Protection
  if (/\b(?:fixed\s*charge\s*coverage(?:\s*ratio)?|fccr)\b/.test(s)) return "fccrX";
  if (/\b(?:max(?:imum)?\s*(?:total\s*)?leverage\s*covenant|leverage\s*covenant\s*(?:cap|limit|max))\b/.test(s)) {
    return "maxLeverageCovenantX";
  }
  if (/\b(?:leverage\s*(?:covenant\s*)?cushion|covenant\s*headroom)\b/.test(s)) {
    return "leverageCushionPct";
  }
  if (/\b(?:call\s*(?:protection\s*)?price|redemption\s*price|prepayment\s*price)\b/.test(s)) {
    return "callPricePct";
  }
  if (/\b(?:prepayment\s*(?:penalty|fee|premium)|call\s*(?:premium|penalty)|make[\s-]*whole\s*(?:penalty|premium))\b/.test(s)) {
    return "prepaymentPenalty";
  }

  // 3. DDTL Commitment, Drawn, Undrawn & Ticking Fee (RT129-12: match "(USD)"/"($M)" suffixes!)
  if (/\bddtl\b.*\b(?:ticking|commitment|unused)\s*(?:fee\s*)?(?:rate|%|bps)\b|\b(?:ticking|unused\s*commitment)\s*fee\s*(?:rate|%|bps)\b/.test(s)) {
    return "ddtlTickingFeePct";
  }
  if (/\b(?:annual\s*)?(?:ddtl\s*)?(?:ticking|unused\s*commitment)\s*fee\b/.test(s) && !/%|\brate\b|\bbps\b/.test(s)) {
    return "ddtlAnnualTickingFee";
  }
  if (/\bddtl\b.*\bundrawn\b|\bundrawn\s*ddtl\b/.test(s)) return "ddtlUndrawn";
  if (/\bddtl\b.*\bdrawn\b|\bdrawn\s*ddtl\b/.test(s)) return "ddtlDrawn";
  if (/\bddtl\b.*\b(?:total\s*)?(?:commitment|facility|size)\b|\bdelayed[\s-]*draw\s*(?:term\s*loan\s*)?(?:commitment|facility)\b/.test(s)) {
    return "ddtlCommitment";
  }

  // 4. OID, Upfront Fees, Net Funded Proceeds & Yield-to-Takeout
  if (/\b(?:yield[\s-]*to[\s-]*(?:3y[\s-]*|3[\s-]*year[\s-]*)?takeout|ytm[\s-]*3y|3[\s-]*year\s*yield|effective\s*yield[\s-]*to[\s-]*takeout)\b/.test(s)) {
    return "yieldToTakeoutPct";
  }
  if (/\b(?:assumed\s*takeout\s*(?:term|years?)|oid\s*amort(?:ization)?\s*(?:term|years?|life)|takeout\s*(?:horizon|years?))\b/.test(s)) {
    return "takeoutYears";
  }
  if (/\b(?:net\s*funded\s*proceeds|net\s*loan\s*proceeds|funded\s*net\s*proceeds)\b/.test(s)) {
    return "netFundedProceeds";
  }
  if (/\b(?:upfront\s*(?:arrangement\s*)?fees?|closing\s*fees?|arrangement\s*fees?)\b/.test(s) && !/%|\brate\b/.test(s)) {
    return "upfrontFees";
  }
  if (/\b(?:oid|original\s*issue\s*discount)\b/.test(s)) {
    if (/\b(?:dollar|amount|discount\s*\$|value)\b|\(\s*(?:us\$|c\$|a\$|[$€£¥₹₩]|usd|eur|gbp)\s*(?:mm|m|k)?\s*\)/.test(s) || (/\bdiscount\b/.test(s) && !/%|\bpct\b|\bpts?\b|\bpoints?\b/.test(s) && !/\boriginal\s*issue\s*discount\s*\(?%\)?$/.test(s))) {
      return "oidDiscountAmount";
    }
    return "oidPct";
  }

  // 5. AAL Skim, SOFR, Floor, Spreads, Yields & Interest Cash Flows (RT129-12: exclude "coverage"!)
  if (/\bsofr\s*floor\b|\bbase\s*rate\s*floor\b/.test(s)) return "sofrFloorPct";
  if (/\b(?:effective\s*base\s*rate|effective\s*sofr|floored\s*sofr)\b/.test(s)) return "effectiveBaseRatePct";
  if ((/\b(?:term\s*)?sofr(?:\s*rate)?\b|\bbase\s*rate\b/.test(s)) && !/\bfloor\b|\beffective\b|\bspread\b|\bcap\b|\bpayment\b/.test(s)) {
    return "sofrRatePct";
  }
  if (/\b(?:aal\s*(?:fee\s*)?skim|first[\s-]*out\s*skim|fee\s*skim)\b/.test(s) && !/\b(?:usd|eur|gbp|dollar|amount)\b/.test(s)) return "aalSkimPct";
  if (/\b(?:first[\s-]*out|fo)\b.*\b(?:annual\s*)?interest\b/.test(s) && !/%|\brate\b|\byield\b|\bspread\b|\bcoverage\b|\bratio\b/.test(s)) {
    return "firstOutAnnualInterest";
  }
  if (/\b(?:last[\s-]*out|lo)\b.*\b(?:annual\s*)?interest\b/.test(s) && !/%|\brate\b|\byield\b|\bspread\b|\bcoverage\b|\bratio\b/.test(s)) {
    return "lastOutAnnualInterest";
  }
  if (/\b(?:annual\s*gross\s*(?:unitranche\s*)?interest|gross\s*(?:annual\s*)?unitranche\s*interest|total\s*(?:annual\s*)?(?:unitranche\s*|cash\s*)?interest)\b/.test(s) && !/%|\brate\b|\bcoverage\b|\bratio\b/.test(s)) {
    return "grossAnnualInterest";
  }
  if (/\b(?:first[\s-]*out|fo)\b.*\b(?:all[\s-]*in\s*)?(?:yield|coupon|rate)\b/.test(s) && !/\bincome\b|\bpayment\b|\bfee\b/.test(s)) return "firstOutYieldPct";
  if (/\b(?:first[\s-]*out|fo)\b.*\bspread\b/.test(s) && !/\bincome\b|\bpayment\b|\bfee\b/.test(s)) return "firstOutSpreadPct";
  if (/\b(?:last[\s-]*out|lo)\b.*\b(?:enhanced\s*|all[\s-]*in\s*)?(?:yield|coupon|rate)\b/.test(s) && !/\bincome\b|\bpayment\b|\bfee\b/.test(s)) return "lastOutEnhancedYieldPct";
  if (/\b(?:last[\s-]*out|lo)\b.*\b(?:enhanced\s*)?spread\b/.test(s) && !/\bincome\b|\bpayment\b|\bfee\b/.test(s)) return "lastOutEnhancedSpreadPct";
  if (/\b(?:all[\s-]*in\s*(?:unitranche\s*)?(?:coupon|rate|yield)|blended\s*(?:unitranche\s*)?(?:coupon|rate|yield)|unitranche\s*(?:all[\s-]*in\s*)?coupon)\b/.test(s) && !/\bincome\b|\bpayment\b/.test(s)) {
    return "allInUnitrancheCouponPct";
  }
  if (/\b(?:unitranche|blended|facility)\s*(?:cash\s*)?spread\b/.test(s) && !/\bincome\b|\bpayment\b/.test(s)) return "unitrancheSpreadPct";

  // 6. Leverage & Attachment / Detachment Points (RT129-12: match "Unitranche Total Leverage" too!)
  if (/\b(?:first[\s-]*out|fo)\b.*\b(?:leverage|detachment|debt\s*\/\s*ebitda)\b/.test(s) && !/\bfee\b/.test(s)) return "firstOutLeverageX";
  if (/\b(?:unitranche\s*)?net\s*leverage\b|\bnet\s*debt\s*\/\s*ebitda\b/.test(s)) return "netLeverageX";
  if (/\b(?:total\s*(?:unitranche\s*)?leverage|unitranche\s*(?:total\s*|gross\s*)?leverage|last[\s-]*out\s*detachment|total\s*debt\s*\/\s*ebitda)\b/.test(s)) {
    return "totalLeverageX";
  }

  // 7. Tranche Shares & Principal Amounts (RT129-12: exclude fees/admin/monitoring/drawn/undrawn/amort/service/coverage!)
  if (/\b(?:first[\s-]*out|fo)\b.*\b(?:share|mix|%|pct|allocation)\b/.test(s)) return "firstOutSharePct";
  if (/\b(?:last[\s-]*out|lo)\b.*\b(?:share|mix|%|pct|allocation)\b/.test(s)) return "lastOutSharePct";
  const NON_PRINCIPAL_RE = /\b(?:spread|yield|interest|leverage|recovery|share|skim|coupon|detachment|fee|fees|admin|monitoring|drawn|undrawn|amort|amortization|service|capex|tax|oid|cost|expense|income|coverage|ratio|rate|price|penalty|cushion|covenant)\b/;
  if (/^(?:first[\s-]*out|fo)(?:\s*(?:tranche|principal|debt|loan|facility|balance|term\s*loan|note|notes|piece))?(?:\s*\([^)]*\))?$/.test(s) || (/\b(?:first[\s-]*out|fo)\b.*\b(?:tranche|principal|debt|loan|facility|balance)\b/.test(s) && !NON_PRINCIPAL_RE.test(s))) {
    return "firstOutPrincipal";
  }
  if (/^(?:last[\s-]*out|lo)(?:\s*(?:tranche|principal|debt|loan|facility|balance|term\s*loan|note|notes|piece))?(?:\s*\([^)]*\))?$/.test(s) || (/\b(?:last[\s-]*out|lo)\b.*\b(?:tranche|principal|debt|loan|facility|balance)\b/.test(s) && !NON_PRINCIPAL_RE.test(s))) {
    return "lastOutPrincipal";
  }
  if (/\b(?:total\s*unitranche(?:\s*(?:principal|facility|debt|loan|size))?|unitranche\s*(?:total\s*)?(?:principal|facility|debt|loan))\b/.test(s) && !NON_PRINCIPAL_RE.test(s)) {
    return "totalUnitranchePrincipal";
  }

  // 8. Borrower Cash Flow / FCCR Ingredients (RT129-12: exclude Growth/Expansion/Discretionary CapEx!)
  if (/\b(?:adjusted\s*ebitda|ltm\s*(?:adjusted\s*)?ebitda|borrower\s*ebitda|consolidated\s*ebitda)\b/.test(s) && !/\bmargin\b|\bleverage\b|\bmultiple\b/.test(s)) {
    return "adjustedEbitda";
  }
  if (/\b(?:unrestricted\s*cash|closing\s*cash|balance\s*sheet\s*cash|cash\s*(?:&|and)\s*(?:cash\s*)?equivalents)\b/.test(s)) {
    return "unrestrictedCash";
  }
  if (/\b(?:maintenance\s*capex|maint\.?\s*capex|maintenance\s*capital\s*expenditures?)\b/.test(s)) return "maintenanceCapex";
  if (/\bcapital\s*expenditures?\b/.test(s) && !/\b(?:growth|expansion|discretionary|strategic|development|project)\b/.test(s)) return "maintenanceCapex";
  if (/\b(?:cash\s*(?:income\s*)?taxes|income\s*taxes\s*paid)\b/.test(s)) return "cashTaxes";
  if (/\b(?:scheduled\s*(?:principal\s*)?amortization|annual\s*(?:mandatory\s*)?amortization|mandatory\s*amortization)\b/.test(s)) {
    return "scheduledAmortization";
  }

  return null;
}

function isSchedulePeriodHeader(s: string): boolean {
  return /^(?:year\s*\d+|yr\.?\s*\d+|y\d+|q[1-4](?:\s*(?:20|19)?\d{2})?|fy\s*(?:20|19)?\d{2}|20\d{2}|h[12]\s*\d{2,4})$/i.test(s.trim());
}

function classifyScheduleRow(lower: string): keyof DirectLendingSchedulePeriod | null {
  if (/\b(?:opening|beginning)\s*(?:drawn|unitranche|debt|loan)\b/.test(lower)) return "openingDrawn";
  if (/\b(?:new\s*)?ddtl\s*draws?\b|\bdelayed[\s-]*draw\s*funding\b/.test(lower)) return "newDdtlDraws";
  if (/\b(?:scheduled\s*|mandatory\s*)?amortization\b/.test(lower)) return "scheduledAmort";
  if (/\b(?:ending|closing)\s*(?:drawn|unitranche|debt|loan)\b/.test(lower)) return "endingDrawn";
  if (/\bundrawn\s*ddtl\b|\bremaining\s*ddtl\b/.test(lower)) return "undrawnDdtl";
  if (/\b(?:cash\s*|unitranche\s*)?interest(?:\s*expense)?\b/.test(lower) && !/%|\brate\b|\bcoverage\b|\bratio\b/.test(lower)) return "cashInterest";
  if (/\b(?:ddtl\s*)?(?:ticking|unused\s*commitment)\s*fee\b/.test(lower) && !/%|\brate\b|\bbps\b/.test(lower)) return "tickingFee";
  if (/\btotal\s*(?:cash\s*)?interest\s*(?:&|and)\s*fees?\b/.test(lower)) return "totalInterestAndFees";
  if (/\btotal\s*(?:cash\s*)?debt\s*service\b/.test(lower)) return "totalDebtService";
  return null;
}

function extractSheetDeal(sheet: XlsxSheetModel, explicitCurrency?: string): ExtractedDealData {
  const evalErrors: ExtractedDealData["evalErrors"] = [];
  let maxRow = 0;
  let maxCol = 0;
  for (const c of sheet.cells.values()) {
    if (c.row > maxRow) maxRow = c.row;
    if (c.col > maxCol) maxCol = c.col;
    const rawEval = typeof c.evaluatedValue === "string" ? c.evaluatedValue.trim() : typeof c.cachedValue === "string" ? c.cachedValue.trim() : "";
    if (c.rawType === "error" || c.staleCheckStatus === "EVAL_ERROR" || EXCEL_ERR_RE.test(rawEval)) {
      evalErrors.push({
        sheet: sheet.name,
        address: c.address,
        code: EXCEL_ERR_RE.test(rawEval) ? rawEval : (typeof c.evaluatedValue === "string" && c.evaluatedValue.startsWith("#") ? c.evaluatedValue : "#ERR!"),
        formula: c.formula,
      });
    }
  }

  // Title-only banner scan (rows 1..4) for currency and unit scale
  const titleCells: string[] = [];
  for (let r = 1; r <= Math.min(4, maxRow); r++) {
    for (let col = 1; col <= Math.min(8, maxCol); col++) {
      const t = cellText(sheet.cells.get(`${colToLetter(col)}${r}`));
      if (t) titleCells.push(t);
    }
  }
  const titleText = titleCells.join(" ");
  const detectedCcy = detectCurrency(titleText);
  const currency = (explicitCurrency ?? detectedCcy ?? "USD").toUpperCase();
  const currencyExplicit = Boolean(explicitCurrency || detectedCcy);
  const bannerScale = detectBannerScaleFromCells(titleCells) ?? 1;

  const out: ExtractedDealData = {
    sheetName: sheet.name,
    currency,
    scale: bannerScale,
    currencyExplicit,
    evalErrors,
    ddtlSchedule: [],
    scheduleRefs: new Map(),
  };

  // Detect multi-period DDTL Draw / Interest Schedule headers
  const periodCols: Array<{ col: number; label: string }> = [];
  let schedHeaderRow = 0;
  for (let r = 1; r <= Math.min(8, maxRow); r++) {
    const found: Array<{ col: number; label: string }> = [];
    for (let col = 2; col <= maxCol; col++) {
      const txt = cellText(sheet.cells.get(`${colToLetter(col)}${r}`));
      if (txt && isSchedulePeriodHeader(txt)) {
        found.push({ col, label: txt });
      }
    }
    if (found.length >= 2) {
      schedHeaderRow = r;
      periodCols.push(...found);
      break;
    }
  }

  // RT129-11: Only treat multi-column rows as a DDTL schedule (and suppress scalar extraction)
  // if the sheet actually contains a DDTL roll-forward indicator (openingDrawn / newDdtlDraws / endingDrawn)!
  let hasRollForwardIndicator = false;
  if (periodCols.length >= 2) {
    for (let r = schedHeaderRow + 1; r <= maxRow; r++) {
      for (let c = 1; c <= Math.min(3, maxCol); c++) {
        const t = cellText(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (t && Number.isNaN(Number(t.replace(/[,$%]/g, "")))) {
          const sf = classifyScheduleRow(t.toLowerCase().trim());
          if (sf === "openingDrawn" || sf === "newDdtlDraws" || sf === "endingDrawn") {
            hasRollForwardIndicator = true;
          }
          break;
        }
      }
      if (hasRollForwardIndicator) break;
    }
  }

  const schedByCol = new Map<number, DirectLendingSchedulePeriod>();
  if (hasRollForwardIndicator) {
    for (const p of periodCols) {
      schedByCol.set(p.col, { periodLabel: p.label, col: p.col });
    }
  }

  // Scan rows for scalar deal fields & schedule rows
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

    if (hasRollForwardIndicator && r > schedHeaderRow) {
      const schedField = classifyScheduleRow(lower);
      if (schedField) {
        const rowOverride = detectRowScaleOverride(label);
        const effScale = rowOverride !== undefined ? Number(rowOverride) : bannerScale;
        for (const p of periodCols) {
          const cell = sheet.cells.get(`${colToLetter(p.col)}${r}`);
          const meta = cellNumMeta(cell);
          if (!meta) continue;
          const period = schedByCol.get(p.col)!;
          (period as unknown as Record<string, number>)[schedField] = meta.value * effScale;
          out.scheduleRefs.set(`${p.col}:${schedField}`, {
            sheet: sheet.name,
            address: `${colToLetter(p.col)}${r}`,
            label: `${label} (${p.label})`,
            sourceKind: "xlsx",
          });
        }
        continue;
      }
    }

    const key = classifyDealLabel(label);
    if (!key || out[key] !== undefined) continue;

    for (let c = labelCol + 1; c <= maxCol; c++) {
      const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
      const meta = cellNumMeta(cell);
      if (!meta) continue;
      const isBpsLbl = /\bbps\b|\bbasis\s*points?\b/i.test(label);
      const isBps = isBpsLbl || meta.wasBpsText;
      let finalVal = meta.value;
      if (!PCT_KEYS.has(key) && !UNSCALED_KEYS.has(key)) {
        const rowOverride = detectRowScaleOverride(label);
        const effScale = rowOverride !== undefined ? Number(rowOverride) : bannerScale;
        finalVal = meta.value * effScale;
      }
      out[key] = {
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

  // RT129-02: Two-pass rate-convention vote across all unformatted rate/spread/coupon/skim/oid/ticking cells!
  // If any sibling unformatted rate cell has 1 < |raw| < 50 (e.g. 5.25 for 5.25%), then unformatted 0.50 = 0.50% (50 bps), NOT 50%!
  let sheetUsesPctPoints = false;
  for (const k of RATE_PCT_KEYS) {
    const item = out[k];
    if (!item || item.isPctFormatted || item.wasPctText || item.isBps) continue;
    if (Math.abs(item.rawValue) > 1.0 && Math.abs(item.rawValue) < 50) {
      sheetUsesPctPoints = true;
      break;
    }
  }
  for (const k of PCT_KEYS) {
    const item = out[k];
    if (!item) continue;
    item.value = normalizePctValue(
      item.rawValue,
      k,
      Boolean(item.isPctFormatted),
      Boolean(item.wasPctText),
      Boolean(item.isBps),
      sheetUsesPctPoints,
    );
  }

  if (hasRollForwardIndicator) {
    for (const p of periodCols) {
      const rec = schedByCol.get(p.col)!;
      const populated = [rec.openingDrawn, rec.newDdtlDraws, rec.scheduledAmort, rec.endingDrawn, rec.undrawnDdtl, rec.cashInterest, rec.tickingFee, rec.totalInterestAndFees, rec.totalDebtService].filter((v) => v !== undefined).length;
      if (populated >= 2) out.ddtlSchedule.push(rec);
    }
  }

  return out;
}

function extractPdfDeal(pdfDoc: PdfExtractionResult, explicitCurrency?: string): { data: ExtractedDealData; warnings: string[] } {
  const warnings: string[] = [];
  const titlePieces = pdfDoc.tables.flatMap((t) => [t.title ?? "", ...t.headers]).filter(Boolean);
  const allTitles = titlePieces.join(" ");
  const docBannerScale = detectBannerScaleFromCells(titlePieces) ?? 1;
  const detectedCcy = detectCurrency(allTitles);
  const currency = (explicitCurrency ?? detectedCcy ?? "USD").toUpperCase();
  const data: ExtractedDealData = {
    sheetName: "PDF",
    currency,
    scale: docBannerScale,
    currencyExplicit: Boolean(explicitCurrency || detectedCcy),
    evalErrors: [],
    ddtlSchedule: [],
    scheduleRefs: new Map(),
  };

  for (const tbl of pdfDoc.tables) {
    const tblPieces = [tbl.title ?? "", ...tbl.headers].filter(Boolean);
    const tblHeaderText = tblPieces.join(" ");
    const tblCcy = detectCurrency(tblHeaderText);
    if (tblCcy && tblCcy !== data.currency) {
      warnings.push(`Skipped PDF table '${tbl.title ?? tbl.id}' on p.${tbl.page} (${tblCcy}) to avoid cross-currency mixing with primary currency (${data.currency}).`);
      continue;
    }
    const localScale = Number(tbl.bannerScale ?? 1n) > 1 ? Number(tbl.bannerScale) : (detectBannerScaleFromCells(tblPieces) ?? docBannerScale);

    for (const row of tbl.rows) {
      const label = (row.label ?? "").trim();
      if (!label) continue;
      const key = classifyDealLabel(label);
      if (!key || data[key] !== undefined) continue;

      const first = row.cells[0];
      if (!first) continue;
      // RT129-04: Detect bps in cell parsed flag OR rawText OR row label!
      const isBpsCell = /\bbps\b|\bbasis\s*points?\b/i.test(label) || Boolean(first.parsed?.isBps) || /\bbps\b|\bbasis\s*points?\b/i.test(first.rawText);
      const isPctRaw = /%/.test(first.rawText) || Boolean(first.parsed?.isPercent);
      let rawNum: number | undefined;
      if (first.parsed) {
        rawNum = PCT_KEYS.has(key) || UNSCALED_KEYS.has(key)
          ? Number(first.parsed.displayedValueMicro) / 1_000_000
          : Number(first.parsed.valueMicro) / 1_000_000;
        if (!PCT_KEYS.has(key) && !UNSCALED_KEYS.has(key) && first.parsed.scaleMultiplier === 1n && localScale > 1) {
          const rowOv = detectRowScaleOverride(label);
          if (rowOv === undefined) rawNum *= localScale;
        }
      } else {
        const parsed = parseFinancialNumber(first.rawText, {
          allowYearLikeNumber: true,
          bannerScale: PCT_KEYS.has(key) || UNSCALED_KEYS.has(key) ? 1n : BigInt(localScale),
        });
        if (parsed) {
          rawNum = PCT_KEYS.has(key) || UNSCALED_KEYS.has(key)
            ? Number(parsed.displayedValueMicro) / 1_000_000
            : Number(parsed.valueMicro) / 1_000_000;
        }
      }
      if (rawNum === undefined || !Number.isFinite(rawNum)) continue;

      data[key] = {
        value: rawNum,
        rawValue: rawNum,
        ref: { sheet: `PDF p.${tbl.page}`, address: `p.${tbl.page}`, label, sourceKind: "pdf" },
        isPctFormatted: false,
        wasPctText: isPctRaw,
        isBps: isBpsCell,
      };
    }
  }

  let pdfUsesPctPoints = false;
  for (const k of RATE_PCT_KEYS) {
    const item = data[k];
    if (!item || item.wasPctText || item.isBps) continue;
    if (Math.abs(item.rawValue) > 1.0 && Math.abs(item.rawValue) < 50) {
      pdfUsesPctPoints = true;
      break;
    }
  }
  for (const k of PCT_KEYS) {
    const item = data[k];
    if (!item) continue;
    item.value = normalizePctValue(item.rawValue, k, false, Boolean(item.wasPctText), Boolean(item.isBps), pdfUsesPctPoints);
  }

  return { data, warnings };
}

function mergeDealData(sheets: ExtractedDealData[], warnings: string[]): ExtractedDealData {
  if (sheets.length === 0) {
    return {
      sheetName: "Workbook",
      currency: "USD",
      scale: 1,
      currencyExplicit: false,
      evalErrors: [],
      ddtlSchedule: [],
      scheduleRefs: new Map(),
    };
  }
  const scoreSheet = (d: ExtractedDealData): number => {
    let sc = d.ddtlSchedule.length * 3;
    for (const k of SCALAR_KEYS) {
      if (d[k] !== undefined) sc += 2;
    }
    return sc;
  };
  const sorted = [...sheets].sort((a, b) => scoreSheet(b) - scoreSheet(a));
  const primary = { ...sorted[0]!, evalErrors: [...sorted[0]!.evalErrors], ddtlSchedule: [...sorted[0]!.ddtlSchedule], scheduleRefs: new Map(sorted[0]!.scheduleRefs) };

  for (let i = 1; i < sorted.length; i++) {
    const other = sorted[i]!;
    primary.evalErrors.push(...other.evalErrors);
    // RT129-13: Block cross-currency merge whenever secondary sheet has an explicit currency differing from primary (even when primary is implicit USD)!
    if (other.currencyExplicit && other.currency !== primary.currency) {
      warnings.push(`Skipped merging metrics from sheet '${other.sheetName}' (${other.currency}) to avoid cross-currency mixing with primary sheet '${primary.sheetName}' (${primary.currency}).`);
      continue;
    }
    for (const k of SCALAR_KEYS) {
      if (primary[k] === undefined && other[k] !== undefined) {
        (primary as unknown as Record<string, ExtractedItem | undefined>)[k] = other[k];
      }
    }
    if (primary.ddtlSchedule.length === 0 && other.ddtlSchedule.length > 0) {
      primary.ddtlSchedule = [...other.ddtlSchedule];
      for (const [rk, rv] of other.scheduleRefs.entries()) {
        primary.scheduleRefs.set(rk, rv);
      }
    }
  }
  return primary;
}

export function runDirectLendingUnitrancheAudit(
  input: DirectLendingInput,
  opts?: DirectLendingOptions,
): DirectLendingReport {
  const maxFoLev = opts?.maxFirstOutLeverageX ?? 2.5;
  const maxTotLev = opts?.maxTotalLeverageX ?? 6.0;
  const minFccr = opts?.minFccrX ?? 1.15;
  const hasExplicitMat = opts?.materiality !== undefined;
  const materiality = Math.max(0, opts?.materiality ?? 0);
  const warnings: string[] = [];

  if (maxFoLev > maxTotLev) {
    warnings.push(`Configured maxFirstOutLeverageX (${maxFoLev.toFixed(2)}×) exceeds maxTotalLeverageX (${maxTotLev.toFixed(2)}×).`);
  }

  let data: ExtractedDealData;
  if (input.xlsxModel) {
    const visibleSheets = input.xlsxModel.sheets.filter((s) => !isHiddenSheet(s));
    const hiddenCount = input.xlsxModel.sheets.length - visibleSheets.length;
    if (hiddenCount > 0) {
      warnings.push(`Excluded ${hiddenCount} hidden sheet(s) from Direct Lending Unitranche audit.`);
    }
    const perSheet = visibleSheets.map((s) => extractSheetDeal(s, opts?.currency));
    data = mergeDealData(perSheet, warnings);
  } else if (input.pdfDoc) {
    const res = extractPdfDeal(input.pdfDoc, opts?.currency);
    data = res.data;
    warnings.push(...res.warnings);
  } else {
    data = {
      sheetName: "Empty",
      currency: (opts?.currency ?? "USD").toUpperCase(),
      scale: 1,
      currencyExplicit: Boolean(opts?.currency),
      evalErrors: [],
      ddtlSchedule: [],
      scheduleRefs: new Map(),
    };
  }

  const ccy = data.currency;
  const checks: DirectLendingAuditCheck[] = [];
  let seq = 1;
  const addCheck = (c: Omit<DirectLendingAuditCheck, "id" | "severity" | "currency">) => {
    const severity = c.status === "FAIL" ? "RED" : c.status === "WARNING" ? "AMBER" : "GREEN";
    checks.push({
      ...c,
      id: `DL-${String(seq++).padStart(2, "0")}`,
      severity,
      currency: ccy,
    });
  };

  // RT129-05 + RT129-08: Guard against Infinity overflow AND respect explicit materiality (0 => tight 1e-6 relative fp eps, never 1e-4)!
  const moneyTol = (refMag: number): number => {
    if (!Number.isFinite(refMag)) return -1;
    if (hasExplicitMat) return Math.max(materiality, 1e-6 * Math.max(1, Math.abs(refMag)));
    return Math.max(1, Math.abs(refMag) * 1e-5);
  };
  const moneyMatches = (expected: number, actual: number, refMag: number): boolean => {
    if (!Number.isFinite(expected) || !Number.isFinite(actual) || !Number.isFinite(refMag)) return false;
    const diff = actual - expected;
    const tol = moneyTol(refMag);
    return Number.isFinite(diff) && tol >= 0 && Math.abs(diff) <= tol;
  };
  const pctTol = 0.05;
  const multTol = 0.02;

  const hasDomainSignal =
    SCALAR_KEYS.some((k) => data[k] !== undefined) || data.ddtlSchedule.length > 0;

  // ── 0. Fail-Closed Formula Error Gate (RT129-15: unrelated workbooks with 0 domain metrics stay INCOMPLETE!) ──
  if (data.evalErrors.length > 0) {
    const sample = data.evalErrors.slice(0, 6);
    if (!hasDomainSignal) {
      warnings.push(
        `No Direct Lending Unitranche metrics detected (found ${data.evalErrors.length} unrelated formula error cell(s): ${sample.map((e) => `${e.sheet}!${e.address} (${e.code})`).join(", ")}).`,
      );
    } else {
      addCheck({
        kind: "DL_EVAL_ERROR",
        sheetName: sample[0]!.sheet,
        category: "Formula Integrity",
        title: "Excel Formula Evaluation Error Gate",
        expectedValue: 0,
        actualValue: data.evalErrors.length,
        variance: data.evalErrors.length,
        unit: "MULTIPLE",
        status: "FAIL",
        detail: `Detected ${data.evalErrors.length} formula error cell(s): ${sample.map((e) => `${e.sheet}!${e.address} (${e.code})`).join(", ")}.`,
        refs: sample.map((e) => ({ sheet: e.sheet, address: e.address, label: e.code, sourceKind: "xlsx" })),
      });
    }
  }

  const ebitda = data.adjustedEbitda?.value;
  const cash = data.unrestrictedCash?.value;
  const totalUnitranche = data.totalUnitranchePrincipal?.value;
  const foPrincipal = data.firstOutPrincipal?.value;
  const loPrincipal = data.lastOutPrincipal?.value;

  // ── 1. Unitranche FOLO Tranche Split & Leverage Proofs ──
  if (foPrincipal !== undefined && loPrincipal !== undefined && totalUnitranche !== undefined) {
    const expectedTotal = foPrincipal + loPrincipal;
    const diff = totalUnitranche - expectedTotal;
    const badSign = foPrincipal < 0 || loPrincipal < 0 || totalUnitranche <= 0;
    const ok = !badSign && moneyMatches(expectedTotal, totalUnitranche, expectedTotal);
    addCheck({
      kind: "DL_FOLO_STRUCTURE",
      sheetName: data.totalUnitranchePrincipal!.ref.sheet,
      category: "FOLO Tranche Structure",
      title: "Unitranche Principal Split (First-Out + Last-Out = Total)",
      expectedValue: Number.isFinite(expectedTotal) ? expectedTotal : undefined,
      actualValue: Number.isFinite(totalUnitranche) ? totalUnitranche : undefined,
      variance: Number.isFinite(diff) ? diff : undefined,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: !Number.isFinite(expectedTotal) || !Number.isFinite(totalUnitranche)
        ? `Numeric overflow in Unitranche principal split (FO + LO overflows finite range).`
        : badSign
          ? `Invalid negative/zero tranche principal (FO=${fmtMoney(foPrincipal, ccy)}, LO=${fmtMoney(loPrincipal, ccy)}, Total=${fmtMoney(totalUnitranche, ccy)}).`
          : ok
            ? `First-Out (${fmtMoney(foPrincipal, ccy)}) + Last-Out (${fmtMoney(loPrincipal, ccy)}) ties exactly to Total Unitranche (${fmtMoney(totalUnitranche, ccy)}).`
            : `FOLO principal break: FO + LO = ${fmtMoney(expectedTotal, ccy)} vs reported Total Unitranche ${fmtMoney(totalUnitranche, ccy)} (Δ ${fmtMoney(diff, ccy)}).`,
      refs: [data.firstOutPrincipal!.ref, data.lastOutPrincipal!.ref, data.totalUnitranchePrincipal!.ref],
    });
  }

  const effTotal = totalUnitranche ?? (foPrincipal !== undefined && loPrincipal !== undefined ? foPrincipal + loPrincipal : undefined);

  if (data.firstOutSharePct && data.lastOutSharePct) {
    const sumPct = data.firstOutSharePct.value + data.lastOutSharePct.value;
    const diff = sumPct - 100;
    const ok = Number.isFinite(sumPct) && Math.abs(diff) <= pctTol && data.firstOutSharePct.value >= 0 && data.lastOutSharePct.value >= 0;
    addCheck({
      kind: "DL_FOLO_STRUCTURE",
      sheetName: data.firstOutSharePct.ref.sheet,
      category: "FOLO Tranche Structure",
      title: "FOLO Tranche Share Allocation (FO % + LO % = 100%)",
      expectedValue: 100,
      actualValue: sumPct,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `First-Out (${data.firstOutSharePct.value.toFixed(2)}%) + Last-Out (${data.lastOutSharePct.value.toFixed(2)}%) = 100.00%.`
        : `FOLO share allocation sums to ${sumPct.toFixed(2)}% instead of 100.00%.`,
      refs: [data.firstOutSharePct.ref, data.lastOutSharePct.ref],
    });
  }

  if (data.firstOutSharePct && foPrincipal !== undefined && effTotal !== undefined && effTotal > 0) {
    const expShare = (foPrincipal / effTotal) * 100;
    const diff = data.firstOutSharePct.value - expShare;
    const ok = Number.isFinite(expShare) && Math.abs(diff) <= pctTol && data.firstOutSharePct.value >= 0 && data.firstOutSharePct.value <= 100;
    addCheck({
      kind: "DL_FOLO_STRUCTURE",
      sheetName: data.firstOutSharePct.ref.sheet,
      category: "FOLO Tranche Structure",
      title: "First-Out Tranche Share % Tie-Out (FO / Total Unitranche)",
      expectedValue: expShare,
      actualValue: data.firstOutSharePct.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Reported First-Out share (${data.firstOutSharePct.value.toFixed(2)}%) matches FO / Total (${expShare.toFixed(2)}%).`
        : `First-Out share mismatch: computed ${expShare.toFixed(2)}% vs reported ${data.firstOutSharePct.value.toFixed(2)}%.`,
      refs: [data.firstOutPrincipal!.ref, ...(data.totalUnitranchePrincipal ? [data.totalUnitranchePrincipal.ref] : []), data.firstOutSharePct.ref],
    });
  }

  // RT129-14: Validate standalone Last-Out Share % even when First-Out Share % row is absent!
  if (data.lastOutSharePct && !data.firstOutSharePct && loPrincipal !== undefined && effTotal !== undefined && effTotal > 0) {
    const expShare = (loPrincipal / effTotal) * 100;
    const diff = data.lastOutSharePct.value - expShare;
    const ok = Number.isFinite(expShare) && Math.abs(diff) <= pctTol && data.lastOutSharePct.value >= 0 && data.lastOutSharePct.value <= 100;
    addCheck({
      kind: "DL_FOLO_STRUCTURE",
      sheetName: data.lastOutSharePct.ref.sheet,
      category: "FOLO Tranche Structure",
      title: "Last-Out Tranche Share % Tie-Out (LO / Total Unitranche)",
      expectedValue: expShare,
      actualValue: data.lastOutSharePct.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Reported Last-Out share (${data.lastOutSharePct.value.toFixed(2)}%) matches LO / Total (${expShare.toFixed(2)}%).`
        : `Last-Out share mismatch: computed ${expShare.toFixed(2)}% vs reported ${data.lastOutSharePct.value.toFixed(2)}%.`,
      refs: [data.lastOutPrincipal!.ref, ...(data.totalUnitranchePrincipal ? [data.totalUnitranchePrincipal.ref] : []), data.lastOutSharePct.ref],
    });
  }

  const computedFoLev = foPrincipal !== undefined && ebitda !== undefined && ebitda > 0 ? foPrincipal / ebitda : undefined;
  if (computedFoLev !== undefined && data.firstOutLeverageX) {
    const diff = data.firstOutLeverageX.value - computedFoLev;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= multTol;
    addCheck({
      kind: "DL_FOLO_STRUCTURE",
      sheetName: data.firstOutLeverageX.ref.sheet,
      category: "FOLO Attachment / Detachment",
      title: "First-Out Detachment Leverage (FO Principal / Adj. EBITDA)",
      expectedValue: computedFoLev,
      actualValue: data.firstOutLeverageX.value,
      variance: diff,
      unit: "MULTIPLE",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `First-Out detachment leverage (${data.firstOutLeverageX.value.toFixed(2)}×) ties to ${fmtMoney(foPrincipal!, ccy)} / ${fmtMoney(ebitda!, ccy)}.`
        : `First-Out leverage mismatch: computed ${computedFoLev.toFixed(2)}× vs reported ${data.firstOutLeverageX.value.toFixed(2)}×.`,
      refs: [data.firstOutPrincipal!.ref, data.adjustedEbitda!.ref, data.firstOutLeverageX.ref],
    });
  }

  // RT129-07: Negative EBITDA or negative leverage MUST fail guardrails/covenants (never silently PASS <= maxLev)!
  const effFoLev = data.firstOutLeverageX?.value ?? computedFoLev;
  if (effFoLev !== undefined || (ebitda !== undefined && ebitda <= 0 && foPrincipal !== undefined && foPrincipal > 0)) {
    const invalidEbitdaOrNeg = (ebitda !== undefined && ebitda <= 0) || (effFoLev !== undefined && effFoLev < 0);
    const within = !invalidEbitdaOrNeg && effFoLev !== undefined && effFoLev <= maxFoLev + 1e-6;
    const status = invalidEbitdaOrNeg ? "FAIL" : within ? "PASS" : "WARNING";
    addCheck({
      kind: "DL_FOLO_STRUCTURE",
      sheetName: data.firstOutLeverageX?.ref.sheet ?? data.firstOutPrincipal?.ref.sheet ?? data.sheetName,
      category: "FOLO Attachment / Detachment",
      title: `First-Out Leverage Guardrail (<= ${maxFoLev.toFixed(2)}×)`,
      expectedValue: maxFoLev,
      actualValue: effFoLev,
      variance: effFoLev !== undefined ? effFoLev - maxFoLev : undefined,
      unit: "MULTIPLE",
      status,
      detail: invalidEbitdaOrNeg
        ? `Distressed / invalid First-Out leverage (${effFoLev !== undefined ? `${effFoLev.toFixed(2)}×` : "N/M"}; Adj. EBITDA ${ebitda !== undefined ? fmtMoney(ebitda, ccy) : "—"} <= 0).`
        : within
          ? `First-Out detachment (${effFoLev!.toFixed(2)}×) sits cleanly within AAL senior bank guardrail (${maxFoLev.toFixed(2)}×).`
          : `First-Out detachment (${effFoLev!.toFixed(2)}×) exceeds institutional AAL bank threshold (${maxFoLev.toFixed(2)}×) by ${(effFoLev! - maxFoLev).toFixed(2)}×.`,
      refs: [...(data.firstOutLeverageX ? [data.firstOutLeverageX.ref] : []), ...(data.firstOutPrincipal ? [data.firstOutPrincipal.ref] : []), ...(data.adjustedEbitda ? [data.adjustedEbitda.ref] : [])],
    });
  }

  const computedTotLev = effTotal !== undefined && ebitda !== undefined && ebitda > 0 ? effTotal / ebitda : undefined;
  if (computedTotLev !== undefined && data.totalLeverageX) {
    const diff = data.totalLeverageX.value - computedTotLev;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= multTol;
    addCheck({
      kind: "DL_FOLO_STRUCTURE",
      sheetName: data.totalLeverageX.ref.sheet,
      category: "FOLO Attachment / Detachment",
      title: "Total Unitranche / LO Detachment Leverage (Total / Adj. EBITDA)",
      expectedValue: computedTotLev,
      actualValue: data.totalLeverageX.value,
      variance: diff,
      unit: "MULTIPLE",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Total Unitranche detachment (${data.totalLeverageX.value.toFixed(2)}×) ties to ${fmtMoney(effTotal!, ccy)} / ${fmtMoney(ebitda!, ccy)}.`
        : `Total Unitranche leverage mismatch: computed ${computedTotLev.toFixed(2)}× vs reported ${data.totalLeverageX.value.toFixed(2)}×.`,
      refs: [...(data.totalUnitranchePrincipal ? [data.totalUnitranchePrincipal.ref] : []), data.adjustedEbitda!.ref, data.totalLeverageX.ref],
    });
  }

  const effTotLev = data.totalLeverageX?.value ?? computedTotLev;
  if (effTotLev !== undefined || (ebitda !== undefined && ebitda <= 0 && effTotal !== undefined && effTotal > 0)) {
    const invalidEbitdaOrNeg = (ebitda !== undefined && ebitda <= 0) || (effTotLev !== undefined && effTotLev < 0);
    const within = !invalidEbitdaOrNeg && effTotLev !== undefined && effTotLev <= maxTotLev + 1e-6;
    const status = invalidEbitdaOrNeg ? "FAIL" : within ? "PASS" : "WARNING";
    addCheck({
      kind: "DL_FOLO_STRUCTURE",
      sheetName: data.totalLeverageX?.ref.sheet ?? data.totalUnitranchePrincipal?.ref.sheet ?? data.sheetName,
      category: "FOLO Attachment / Detachment",
      title: `Total Unitranche Leverage Policy (<= ${maxTotLev.toFixed(2)}×)`,
      expectedValue: maxTotLev,
      actualValue: effTotLev,
      variance: effTotLev !== undefined ? effTotLev - maxTotLev : undefined,
      unit: "MULTIPLE",
      status,
      detail: invalidEbitdaOrNeg
        ? `Distressed / invalid Total Unitranche leverage (${effTotLev !== undefined ? `${effTotLev.toFixed(2)}×` : "N/M"}; Adj. EBITDA ${ebitda !== undefined ? fmtMoney(ebitda, ccy) : "—"} <= 0).`
        : within
          ? `Total Unitranche leverage (${effTotLev!.toFixed(2)}×) is within IC credit policy (${maxTotLev.toFixed(2)}×).`
          : `Total Unitranche leverage (${effTotLev!.toFixed(2)}×) exceeds IC credit policy (${maxTotLev.toFixed(2)}×) by ${(effTotLev! - maxTotLev).toFixed(2)}×.`,
      refs: [...(data.totalLeverageX ? [data.totalLeverageX.ref] : []), ...(data.totalUnitranchePrincipal ? [data.totalUnitranchePrincipal.ref] : []), ...(data.adjustedEbitda ? [data.adjustedEbitda.ref] : [])],
    });
  }

  const computedNetLev = effTotal !== undefined && cash !== undefined && ebitda !== undefined && ebitda > 0 ? (effTotal - cash) / ebitda : undefined;
  if (computedNetLev !== undefined && data.netLeverageX) {
    const diff = data.netLeverageX.value - computedNetLev;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= multTol;
    addCheck({
      kind: "DL_FOLO_STRUCTURE",
      sheetName: data.netLeverageX.ref.sheet,
      category: "FOLO Attachment / Detachment",
      title: "Unitranche Net Leverage ((Total Debt - Cash) / Adj. EBITDA)",
      expectedValue: computedNetLev,
      actualValue: data.netLeverageX.value,
      variance: diff,
      unit: "MULTIPLE",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Net leverage (${data.netLeverageX.value.toFixed(2)}×) ties to (${fmtMoney(effTotal!, ccy)} - ${fmtMoney(cash!, ccy)}) / ${fmtMoney(ebitda!, ccy)}.`
        : `Net leverage mismatch: computed ${computedNetLev.toFixed(2)}× vs reported ${data.netLeverageX.value.toFixed(2)}×.`,
      refs: [...(data.totalUnitranchePrincipal ? [data.totalUnitranchePrincipal.ref] : []), data.unrestrictedCash!.ref, data.adjustedEbitda!.ref, data.netLeverageX.ref],
    });
  }

  // ── 2. All-In Coupon, SOFR Floor, AAL Skim & Yield-to-3Y-Takeout Proofs ──
  const sofr = data.sofrRatePct?.value;
  const floor = data.sofrFloorPct?.value;
  const computedEffBase = sofr !== undefined && floor !== undefined ? Math.max(sofr, floor) : sofr ?? floor;
  if (sofr !== undefined && floor !== undefined && data.effectiveBaseRatePct) {
    const diff = data.effectiveBaseRatePct.value - computedEffBase!;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= pctTol;
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.effectiveBaseRatePct.ref.sheet,
      category: "Pricing & AAL Skim Economics",
      title: "Effective Base Rate (max(SOFR, SOFR Floor))",
      expectedValue: computedEffBase,
      actualValue: data.effectiveBaseRatePct.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Effective base rate (${data.effectiveBaseRatePct.value.toFixed(2)}%) equals max(SOFR ${sofr.toFixed(2)}%, Floor ${floor.toFixed(2)}%).`
        : `SOFR floor break: max(${sofr.toFixed(2)}%, ${floor.toFixed(2)}%) = ${computedEffBase!.toFixed(2)}% vs reported ${data.effectiveBaseRatePct.value.toFixed(2)}%.`,
      refs: [data.sofrRatePct!.ref, data.sofrFloorPct!.ref, data.effectiveBaseRatePct.ref],
    });
  }

  const effBase = data.effectiveBaseRatePct?.value ?? computedEffBase;
  const unitSpread = data.unitrancheSpreadPct?.value;
  const computedAllInCoupon = effBase !== undefined && unitSpread !== undefined ? effBase + unitSpread : undefined;
  if (computedAllInCoupon !== undefined && data.allInUnitrancheCouponPct) {
    const diff = data.allInUnitrancheCouponPct.value - computedAllInCoupon;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= pctTol;
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.allInUnitrancheCouponPct.ref.sheet,
      category: "Pricing & AAL Skim Economics",
      title: "All-In Unitranche Coupon (Effective Base + Unitranche Spread)",
      expectedValue: computedAllInCoupon,
      actualValue: data.allInUnitrancheCouponPct.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `All-In Unitranche Coupon (${data.allInUnitrancheCouponPct.value.toFixed(2)}%) ties to Base (${effBase!.toFixed(2)}%) + Spread (${unitSpread!.toFixed(2)}%).`
        : `Coupon mismatch: Base + Spread = ${computedAllInCoupon.toFixed(2)}% vs reported ${data.allInUnitrancheCouponPct.value.toFixed(2)}%.`,
      refs: [...(data.effectiveBaseRatePct ? [data.effectiveBaseRatePct.ref] : data.sofrRatePct ? [data.sofrRatePct.ref] : []), data.unitrancheSpreadPct!.ref, data.allInUnitrancheCouponPct.ref],
    });
  }

  const effCoupon = data.allInUnitrancheCouponPct?.value ?? computedAllInCoupon;
  const computedGrossInt = effTotal !== undefined && effCoupon !== undefined ? effTotal * (effCoupon / 100) : undefined;
  if (computedGrossInt !== undefined && data.grossAnnualInterest) {
    const diff = data.grossAnnualInterest.value - computedGrossInt;
    const ok = moneyMatches(computedGrossInt, data.grossAnnualInterest.value, computedGrossInt);
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.grossAnnualInterest.ref.sheet,
      category: "Pricing & AAL Skim Economics",
      title: "Annual Gross Unitranche Interest (Principal × All-In Coupon)",
      expectedValue: Number.isFinite(computedGrossInt) ? computedGrossInt : undefined,
      actualValue: data.grossAnnualInterest.value,
      variance: Number.isFinite(diff) ? diff : undefined,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Gross annual interest (${fmtMoney(data.grossAnnualInterest.value, ccy)}) ties to ${fmtMoney(effTotal!, ccy)} × ${effCoupon!.toFixed(2)}%.`
        : `Gross interest break: computed ${fmtMoney(computedGrossInt, ccy)} vs reported ${fmtMoney(data.grossAnnualInterest.value, ccy)} (Δ ${fmtMoney(diff, ccy)}).`,
      refs: [...(data.totalUnitranchePrincipal ? [data.totalUnitranchePrincipal.ref] : []), ...(data.allInUnitrancheCouponPct ? [data.allInUnitrancheCouponPct.ref] : []), data.grossAnnualInterest.ref],
    });
  }

  const foSpread = data.firstOutSpreadPct?.value;
  const computedSkim = unitSpread !== undefined && foSpread !== undefined ? unitSpread - foSpread : undefined;
  if (computedSkim !== undefined && data.aalSkimPct) {
    const diff = data.aalSkimPct.value - computedSkim;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= pctTol && computedSkim >= -1e-6;
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.aalSkimPct.ref.sheet,
      category: "Pricing & AAL Skim Economics",
      title: "AAL Fee Skim (Unitranche Spread − First-Out Spread)",
      expectedValue: computedSkim,
      actualValue: data.aalSkimPct.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: computedSkim < -1e-6
        ? `Inverted AAL Fee Skim (${computedSkim.toFixed(2)}%): First-Out Spread (${foSpread!.toFixed(2)}%) exceeds Unitranche Spread (${unitSpread!.toFixed(2)}%).`
        : ok
          ? `AAL Fee Skim (${data.aalSkimPct.value.toFixed(2)}%) ties to Unitranche (${unitSpread!.toFixed(2)}%) − First-Out (${foSpread!.toFixed(2)}%).`
          : `AAL Fee Skim mismatch: expected ${computedSkim.toFixed(2)}% vs reported ${data.aalSkimPct.value.toFixed(2)}%.`,
      refs: [data.unitrancheSpreadPct!.ref, data.firstOutSpreadPct!.ref, data.aalSkimPct.ref],
    });
  } else if (computedSkim !== undefined && computedSkim < -1e-6) {
    // RT129-14: Flag inverted AAL skim even when no explicit aalSkimPct row is reported!
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.firstOutSpreadPct!.ref.sheet,
      category: "Pricing & AAL Skim Economics",
      title: "AAL Spread Priority Check (First-Out Spread <= Unitranche Spread)",
      expectedValue: unitSpread,
      actualValue: foSpread,
      variance: foSpread! - unitSpread!,
      unit: "PCT",
      status: "FAIL",
      detail: `Inverted AAL Fee Skim (${computedSkim.toFixed(2)}%): senior First-Out Spread (${foSpread!.toFixed(2)}%) exceeds blended Unitranche Spread (${unitSpread!.toFixed(2)}%).`,
      refs: [data.unitrancheSpreadPct!.ref, data.firstOutSpreadPct!.ref],
    });
  }

  const computedFoYield = effBase !== undefined && foSpread !== undefined ? effBase + foSpread : undefined;
  if (computedFoYield !== undefined && data.firstOutYieldPct) {
    const diff = data.firstOutYieldPct.value - computedFoYield;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= pctTol;
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.firstOutYieldPct.ref.sheet,
      category: "Pricing & AAL Skim Economics",
      title: "First-Out All-In Yield (Effective Base + FO Spread)",
      expectedValue: computedFoYield,
      actualValue: data.firstOutYieldPct.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `First-Out Yield (${data.firstOutYieldPct.value.toFixed(2)}%) ties to Base (${effBase!.toFixed(2)}%) + FO Spread (${foSpread!.toFixed(2)}%).`
        : `First-Out Yield mismatch: computed ${computedFoYield.toFixed(2)}% vs reported ${data.firstOutYieldPct.value.toFixed(2)}%.`,
      refs: [data.firstOutSpreadPct!.ref, data.firstOutYieldPct.ref],
    });
  }

  const computedLoSpread =
    unitSpread !== undefined && foSpread !== undefined && foPrincipal !== undefined && loPrincipal !== undefined && loPrincipal > 0
      ? unitSpread + (foPrincipal / loPrincipal) * (unitSpread - foSpread)
      : undefined;
  if (computedLoSpread !== undefined && data.lastOutEnhancedSpreadPct) {
    const diff = data.lastOutEnhancedSpreadPct.value - computedLoSpread;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= pctTol;
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.lastOutEnhancedSpreadPct.ref.sheet,
      category: "Pricing & AAL Skim Economics",
      title: "Last-Out Enhanced Spread (Blended + (FO/LO) × AAL Skim)",
      expectedValue: computedLoSpread,
      actualValue: data.lastOutEnhancedSpreadPct.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Last-Out Enhanced Spread (${data.lastOutEnhancedSpreadPct.value.toFixed(2)}%) matches exact AAL skim enhancement (${computedLoSpread.toFixed(2)}%).`
        : `Last-Out Enhanced Spread break: AAL formula yields ${computedLoSpread.toFixed(2)}% vs reported ${data.lastOutEnhancedSpreadPct.value.toFixed(2)}%.`,
      refs: [data.unitrancheSpreadPct!.ref, data.firstOutSpreadPct!.ref, data.firstOutPrincipal!.ref, data.lastOutPrincipal!.ref, data.lastOutEnhancedSpreadPct.ref],
    });
  }

  const effLoSpread = data.lastOutEnhancedSpreadPct?.value ?? computedLoSpread;
  const computedLoYield = effBase !== undefined && effLoSpread !== undefined ? effBase + effLoSpread : undefined;
  if (computedLoYield !== undefined && data.lastOutEnhancedYieldPct) {
    const diff = data.lastOutEnhancedYieldPct.value - computedLoYield;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= pctTol;
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.lastOutEnhancedYieldPct.ref.sheet,
      category: "Pricing & AAL Skim Economics",
      title: "Last-Out All-In Enhanced Yield (Effective Base + LO Spread)",
      expectedValue: computedLoYield,
      actualValue: data.lastOutEnhancedYieldPct.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Last-Out Enhanced Yield (${data.lastOutEnhancedYieldPct.value.toFixed(2)}%) ties to Base (${effBase!.toFixed(2)}%) + LO Enhanced Spread (${effLoSpread!.toFixed(2)}%).`
        : `Last-Out Yield break: computed ${computedLoYield.toFixed(2)}% vs reported ${data.lastOutEnhancedYieldPct.value.toFixed(2)}%.`,
      refs: [...(data.lastOutEnhancedSpreadPct ? [data.lastOutEnhancedSpreadPct.ref] : []), data.lastOutEnhancedYieldPct.ref],
    });
  }

  const effFoYield = data.firstOutYieldPct?.value ?? computedFoYield;
  const effLoYield = data.lastOutEnhancedYieldPct?.value ?? computedLoYield;
  const computedFoInt = foPrincipal !== undefined && effFoYield !== undefined ? foPrincipal * (effFoYield / 100) : undefined;
  const computedLoInt = loPrincipal !== undefined && effLoYield !== undefined ? loPrincipal * (effLoYield / 100) : undefined;

  if (computedFoInt !== undefined && data.firstOutAnnualInterest) {
    const diff = data.firstOutAnnualInterest.value - computedFoInt;
    const ok = moneyMatches(computedFoInt, data.firstOutAnnualInterest.value, computedFoInt);
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.firstOutAnnualInterest.ref.sheet,
      category: "Pricing & AAL Skim Economics",
      title: "First-Out Annual Interest (FO Principal × FO Yield)",
      expectedValue: Number.isFinite(computedFoInt) ? computedFoInt : undefined,
      actualValue: data.firstOutAnnualInterest.value,
      variance: Number.isFinite(diff) ? diff : undefined,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `First-Out annual interest (${fmtMoney(data.firstOutAnnualInterest.value, ccy)}) ties to ${fmtMoney(foPrincipal!, ccy)} × ${effFoYield!.toFixed(2)}%.`
        : `First-Out interest mismatch: computed ${fmtMoney(computedFoInt, ccy)} vs reported ${fmtMoney(data.firstOutAnnualInterest.value, ccy)}.`,
      refs: [data.firstOutPrincipal!.ref, data.firstOutAnnualInterest.ref],
    });
  }

  if (computedLoInt !== undefined && data.lastOutAnnualInterest) {
    const diff = data.lastOutAnnualInterest.value - computedLoInt;
    const ok = moneyMatches(computedLoInt, data.lastOutAnnualInterest.value, computedLoInt);
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.lastOutAnnualInterest.ref.sheet,
      category: "Pricing & AAL Skim Economics",
      title: "Last-Out Annual Interest (LO Principal × LO Enhanced Yield)",
      expectedValue: Number.isFinite(computedLoInt) ? computedLoInt : undefined,
      actualValue: data.lastOutAnnualInterest.value,
      variance: Number.isFinite(diff) ? diff : undefined,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Last-Out annual interest (${fmtMoney(data.lastOutAnnualInterest.value, ccy)}) ties to ${fmtMoney(loPrincipal!, ccy)} × ${effLoYield!.toFixed(2)}%.`
        : `Last-Out interest mismatch: computed ${fmtMoney(computedLoInt, ccy)} vs reported ${fmtMoney(data.lastOutAnnualInterest.value, ccy)}.`,
      refs: [data.lastOutPrincipal!.ref, data.lastOutAnnualInterest.ref],
    });
  }

  const effGrossInt = data.grossAnnualInterest?.value ?? computedGrossInt;
  const effFoInt = data.firstOutAnnualInterest?.value ?? computedFoInt;
  const effLoInt = data.lastOutAnnualInterest?.value ?? computedLoInt;
  if (effFoInt !== undefined && effLoInt !== undefined && effGrossInt !== undefined) {
    const sumLenderInt = effFoInt + effLoInt;
    const diff = sumLenderInt - effGrossInt;
    const ok = moneyMatches(effGrossInt, sumLenderInt, effGrossInt);
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.grossAnnualInterest?.ref.sheet ?? data.lastOutAnnualInterest?.ref.sheet ?? data.sheetName,
      category: "Pricing & AAL Skim Economics",
      title: "AAL Cash Flow Conservation (FO Interest + LO Interest = Gross Unitranche Interest)",
      expectedValue: Number.isFinite(effGrossInt) ? effGrossInt : undefined,
      actualValue: Number.isFinite(sumLenderInt) ? sumLenderInt : undefined,
      variance: Number.isFinite(diff) ? diff : undefined,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `AAL waterfall conserves 100% of borrower cash interest: FO (${fmtMoney(effFoInt, ccy)}) + LO (${fmtMoney(effLoInt, ccy)}) = ${fmtMoney(effGrossInt, ccy)}.`
        : `AAL interest conservation break: FO + LO = ${fmtMoney(sumLenderInt, ccy)} vs Borrower Gross Interest ${fmtMoney(effGrossInt, ccy)} (Δ ${fmtMoney(diff, ccy)}).`,
      refs: [
        ...(data.firstOutAnnualInterest ? [data.firstOutAnnualInterest.ref] : []),
        ...(data.lastOutAnnualInterest ? [data.lastOutAnnualInterest.ref] : []),
        ...(data.grossAnnualInterest ? [data.grossAnnualInterest.ref] : []),
      ],
    });
  }

  // RT129-06 + RT129-14: OID Discount, Upfront Fees, Net Funded Proceeds & Yield-to-Takeout (reject negative OID/fees & normalize outflows!)
  const oidPct = data.oidPct?.value;
  if (oidPct !== undefined && oidPct < -1e-6) {
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.oidPct!.ref.sheet,
      category: "OID & Net Funded Proceeds",
      title: "Original Issue Discount (%) Sign Check (>= 0%)",
      expectedValue: 0,
      actualValue: oidPct,
      variance: oidPct,
      unit: "PCT",
      status: "FAIL",
      detail: `Invalid negative OID (${oidPct.toFixed(2)}%): Original Issue Discount cannot be negative.`,
      refs: [data.oidPct!.ref],
    });
  }

  const computedOidAmt = effTotal !== undefined && oidPct !== undefined ? effTotal * (Math.max(0, oidPct) / 100) : undefined;
  if (computedOidAmt !== undefined && data.oidDiscountAmount) {
    const absOid = Math.abs(data.oidDiscountAmount.value);
    const badNegOid = oidPct !== undefined && oidPct < -1e-6;
    const diff = absOid - computedOidAmt;
    const ok = !badNegOid && moneyMatches(computedOidAmt, absOid, Math.max(computedOidAmt, 1));
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.oidDiscountAmount.ref.sheet,
      category: "OID & Net Funded Proceeds",
      title: "OID Dollar Discount (Total Unitranche × OID %)",
      expectedValue: computedOidAmt,
      actualValue: data.oidDiscountAmount.value,
      variance: diff,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: badNegOid
        ? `Invalid negative OID % (${oidPct!.toFixed(2)}%) produces non-economic OID discount.`
        : ok
          ? `OID discount (${fmtMoney(absOid, ccy)}) ties to ${fmtMoney(effTotal!, ccy)} × ${oidPct!.toFixed(2)}%.`
          : `OID dollar mismatch: computed ${fmtMoney(computedOidAmt, ccy)} vs reported ${fmtMoney(data.oidDiscountAmount.value, ccy)}.`,
      refs: [...(data.totalUnitranchePrincipal ? [data.totalUnitranchePrincipal.ref] : []), data.oidPct!.ref, data.oidDiscountAmount.ref],
    });
  }

  const effOidAmt = data.oidDiscountAmount ? Math.abs(data.oidDiscountAmount.value) : computedOidAmt;
  const upfrontFeesAbs = data.upfrontFees ? Math.abs(data.upfrontFees.value) : 0;
  if (effTotal !== undefined && effOidAmt !== undefined && data.netFundedProceeds) {
    const expectedNet = effTotal - effOidAmt - upfrontFeesAbs;
    const diff = data.netFundedProceeds.value - expectedNet;
    const invalidExceedsPar = data.netFundedProceeds.value > effTotal + Math.max(materiality, 1);
    const ok = !invalidExceedsPar && (oidPct === undefined || oidPct >= -1e-6) && moneyMatches(expectedNet, data.netFundedProceeds.value, Math.max(effTotal, 1));
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.netFundedProceeds.ref.sheet,
      category: "OID & Net Funded Proceeds",
      title: "Net Funded Loan Proceeds (Principal − |OID| − |Upfront Fees|)",
      expectedValue: expectedNet,
      actualValue: data.netFundedProceeds.value,
      variance: diff,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: invalidExceedsPar
        ? `Inflated Net Funded Proceeds (${fmtMoney(data.netFundedProceeds.value, ccy)}) exceed par Principal (${fmtMoney(effTotal, ccy)}) — check OID / upfront fee sign convention.`
        : ok
          ? `Net funded proceeds (${fmtMoney(data.netFundedProceeds.value, ccy)}) tie exactly to Principal − OID${upfrontFeesAbs > 0 ? " − Fees" : ""}.`
          : `Net funded proceeds break: expected ${fmtMoney(expectedNet, ccy)} vs reported ${fmtMoney(data.netFundedProceeds.value, ccy)} (Δ ${fmtMoney(diff, ccy)}).`,
      refs: [
        ...(data.totalUnitranchePrincipal ? [data.totalUnitranchePrincipal.ref] : []),
        ...(data.oidDiscountAmount ? [data.oidDiscountAmount.ref] : []),
        ...(data.upfrontFees ? [data.upfrontFees.ref] : []),
        data.netFundedProceeds.ref,
      ],
    });
  }

  // RT129-14: Fail explicitly when takeoutYears <= 0!
  if (data.takeoutYears && data.takeoutYears.value <= 0) {
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.takeoutYears.ref.sheet,
      category: "OID & Net Funded Proceeds",
      title: "Assumed Takeout Term Validity (> 0 Years)",
      expectedValue: 3,
      actualValue: data.takeoutYears.value,
      variance: data.takeoutYears.value,
      unit: "YEARS",
      status: "FAIL",
      detail: `Invalid Assumed Takeout Term (${data.takeoutYears.value.toFixed(2)}y): OID amortization horizon must be strictly positive.`,
      refs: [data.takeoutYears.ref],
    });
  }

  const takeoutYears = data.takeoutYears?.value ?? 3;
  const computedYtm3 = effCoupon !== undefined && oidPct !== undefined && takeoutYears > 0 ? effCoupon + oidPct / takeoutYears : undefined;
  if (computedYtm3 !== undefined && data.yieldToTakeoutPct) {
    const diff = data.yieldToTakeoutPct.value - computedYtm3;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= pctTol && oidPct! >= -1e-6;
    addCheck({
      kind: "DL_AAL_SKIM_YIELD",
      sheetName: data.yieldToTakeoutPct.ref.sheet,
      category: "OID & Net Funded Proceeds",
      title: `Yield-to-${takeoutYears}Y-Takeout (All-In Coupon + OID / ${takeoutYears}y)`,
      expectedValue: computedYtm3,
      actualValue: data.yieldToTakeoutPct.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Yield-to-${takeoutYears}Y-Takeout (${data.yieldToTakeoutPct.value.toFixed(2)}%) ties to ${effCoupon!.toFixed(2)}% + (${oidPct!.toFixed(2)}% / ${takeoutYears}y).`
        : `Yield-to-takeout break: computed ${computedYtm3.toFixed(2)}% vs reported ${data.yieldToTakeoutPct.value.toFixed(2)}%.`,
      refs: [
        ...(data.allInUnitrancheCouponPct ? [data.allInUnitrancheCouponPct.ref] : []),
        data.oidPct!.ref,
        ...(data.takeoutYears ? [data.takeoutYears.ref] : []),
        data.yieldToTakeoutPct.ref,
      ],
    });
  }

  // ── 3. DDTL Commitment / Ticking Fees, Call Protection & Maintenance Covenants ──
  const ddtlComm = data.ddtlCommitment?.value;
  const ddtlDrawn = data.ddtlDrawn?.value;
  if (ddtlComm !== undefined && ddtlDrawn !== undefined && data.ddtlUndrawn) {
    const expectedUndrawn = ddtlComm - ddtlDrawn;
    const diff = data.ddtlUndrawn.value - expectedUndrawn;
    const ok = expectedUndrawn >= -1e-6 && moneyMatches(expectedUndrawn, data.ddtlUndrawn.value, ddtlComm);
    addCheck({
      kind: "DL_DDTL_COVENANTS",
      sheetName: data.ddtlUndrawn.ref.sheet,
      category: "DDTL & Ticking Fees",
      title: "DDTL Undrawn Availability (Commitment − Drawn)",
      expectedValue: expectedUndrawn,
      actualValue: data.ddtlUndrawn.value,
      variance: diff,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `DDTL undrawn availability (${fmtMoney(data.ddtlUndrawn.value, ccy)}) ties to Commitment (${fmtMoney(ddtlComm, ccy)}) − Drawn (${fmtMoney(ddtlDrawn, ccy)}).`
        : `DDTL undrawn break: expected ${fmtMoney(expectedUndrawn, ccy)} vs reported ${fmtMoney(data.ddtlUndrawn.value, ccy)}.`,
      refs: [data.ddtlCommitment!.ref, data.ddtlDrawn!.ref, data.ddtlUndrawn.ref],
    });
  }

  const effUndrawn = data.ddtlUndrawn?.value ?? (ddtlComm !== undefined && ddtlDrawn !== undefined ? ddtlComm - ddtlDrawn : undefined);
  const tickingPct = data.ddtlTickingFeePct?.value;
  if (effUndrawn !== undefined && tickingPct !== undefined && data.ddtlAnnualTickingFee) {
    const expectedFee = effUndrawn * (tickingPct / 100);
    const diff = data.ddtlAnnualTickingFee.value - expectedFee;
    const ok = moneyMatches(expectedFee, data.ddtlAnnualTickingFee.value, Math.max(expectedFee, 1));
    addCheck({
      kind: "DL_DDTL_COVENANTS",
      sheetName: data.ddtlAnnualTickingFee.ref.sheet,
      category: "DDTL & Ticking Fees",
      title: "DDTL Annual Ticking / Unused Commitment Fee",
      expectedValue: expectedFee,
      actualValue: data.ddtlAnnualTickingFee.value,
      variance: diff,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `DDTL ticking fee (${fmtMoney(data.ddtlAnnualTickingFee.value, ccy)}) ties to Undrawn (${fmtMoney(effUndrawn, ccy)}) × ${tickingPct.toFixed(2)}%.`
        : `DDTL ticking fee break: expected ${fmtMoney(expectedFee, ccy)} vs reported ${fmtMoney(data.ddtlAnnualTickingFee.value, ccy)}.`,
      refs: [...(data.ddtlUndrawn ? [data.ddtlUndrawn.ref] : []), data.ddtlTickingFeePct!.ref, data.ddtlAnnualTickingFee.ref],
    });
  }

  // RT129-06: Normalize outflow magnitudes with Math.abs() in FCCR so negative CapEx/Taxes/Amort NEVER inflate FCCR!
  const capex = Math.abs(data.maintenanceCapex?.value ?? 0);
  const taxes = Math.abs(data.cashTaxes?.value ?? 0);
  const amort = Math.abs(data.scheduledAmortization?.value ?? 0);
  const fccrDenom = effGrossInt !== undefined ? Math.abs(effGrossInt) + amort : undefined;
  const computedFccr = ebitda !== undefined && fccrDenom !== undefined && fccrDenom > 0 ? (ebitda - capex - taxes) / fccrDenom : undefined;
  if (computedFccr !== undefined && data.fccrX) {
    const diff = data.fccrX.value - computedFccr;
    const ok = Number.isFinite(diff) && Math.abs(diff) <= multTol;
    addCheck({
      kind: "DL_DDTL_COVENANTS",
      sheetName: data.fccrX.ref.sheet,
      category: "Maintenance Covenants",
      title: "Fixed Charge Coverage Ratio (FCCR) Tie-Out",
      expectedValue: computedFccr,
      actualValue: data.fccrX.value,
      variance: diff,
      unit: "MULTIPLE",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `FCCR (${data.fccrX.value.toFixed(2)}×) ties to (EBITDA − |CapEx| − |Cash Taxes|) / (Cash Interest + |Scheduled Amort|).`
        : `FCCR formula break: computed ${computedFccr.toFixed(2)}× vs reported ${data.fccrX.value.toFixed(2)}×.`,
      refs: [
        data.adjustedEbitda!.ref,
        ...(data.maintenanceCapex ? [data.maintenanceCapex.ref] : []),
        ...(data.cashTaxes ? [data.cashTaxes.ref] : []),
        ...(data.grossAnnualInterest ? [data.grossAnnualInterest.ref] : []),
        ...(data.scheduledAmortization ? [data.scheduledAmortization.ref] : []),
        data.fccrX.ref,
      ],
    });
  }

  // Evaluate FCCR gate against computed FCCR when lower than misreported FCCR so covenant breaches aren't masked!
  const effFccr = computedFccr !== undefined && data.fccrX !== undefined ? Math.min(computedFccr, data.fccrX.value) : (data.fccrX?.value ?? computedFccr);
  if (effFccr !== undefined) {
    const cushion = (effFccr - minFccr) / Math.max(0.01, minFccr);
    const status = effFccr < minFccr - 1e-6 ? "FAIL" : cushion < 0.1 ? "WARNING" : "PASS";
    addCheck({
      kind: "DL_DDTL_COVENANTS",
      sheetName: data.fccrX?.ref.sheet ?? data.sheetName,
      category: "Maintenance Covenants",
      title: `FCCR Maintenance Covenant Gate (>= ${minFccr.toFixed(2)}×)`,
      expectedValue: minFccr,
      actualValue: effFccr,
      variance: effFccr - minFccr,
      unit: "MULTIPLE",
      status,
      detail:
        status === "FAIL"
          ? `FCCR covenant BREACH: ${effFccr.toFixed(2)}× falls below minimum ${minFccr.toFixed(2)}×.`
          : status === "WARNING"
            ? `Thin FCCR cushion (${(cushion * 100).toFixed(1)}%): ${effFccr.toFixed(2)}× vs minimum ${minFccr.toFixed(2)}×.`
            : `Healthy FCCR coverage (${effFccr.toFixed(2)}× vs ${minFccr.toFixed(2)}× covenant, +${(cushion * 100).toFixed(1)}% cushion).`,
      refs: [...(data.fccrX ? [data.fccrX.ref] : [])],
    });
  }

  // Max Total Leverage Maintenance Covenant & Headroom Cushion % (RT129-07: negative EBITDA/leverage -> FAIL!)
  const maxCovLev = data.maxLeverageCovenantX?.value;
  const invalidLevNeg = (ebitda !== undefined && ebitda <= 0) || (effTotLev !== undefined && effTotLev < 0);
  const computedCushionPct = !invalidLevNeg && maxCovLev !== undefined && maxCovLev > 0 && effTotLev !== undefined ? ((maxCovLev - effTotLev) / maxCovLev) * 100 : undefined;
  if (data.leverageCushionPct && (computedCushionPct !== undefined || invalidLevNeg)) {
    const diff = computedCushionPct !== undefined ? data.leverageCushionPct.value - computedCushionPct : undefined;
    const ok = !invalidLevNeg && diff !== undefined && Number.isFinite(diff) && Math.abs(diff) <= 0.15;
    addCheck({
      kind: "DL_DDTL_COVENANTS",
      sheetName: data.leverageCushionPct.ref.sheet,
      category: "Maintenance Covenants",
      title: "Leverage Covenant Cushion % ((Max Cov − Actual) / Max Cov)",
      expectedValue: computedCushionPct,
      actualValue: data.leverageCushionPct.value,
      variance: diff,
      unit: "PCT",
      status: ok ? "PASS" : "FAIL",
      detail: invalidLevNeg
        ? `Invalid leverage cushion (${data.leverageCushionPct.value.toFixed(2)}%) on negative EBITDA / negative leverage.`
        : ok
          ? `Leverage cushion (${data.leverageCushionPct.value.toFixed(2)}%) ties to (${maxCovLev!.toFixed(2)}× − ${effTotLev!.toFixed(2)}×) / ${maxCovLev!.toFixed(2)}×.`
          : `Leverage cushion mismatch: computed ${computedCushionPct!.toFixed(2)}% vs reported ${data.leverageCushionPct.value.toFixed(2)}%.`,
      refs: [...(data.maxLeverageCovenantX ? [data.maxLeverageCovenantX.ref] : []), ...(data.totalLeverageX ? [data.totalLeverageX.ref] : []), data.leverageCushionPct.ref],
    });
  }

  if (maxCovLev !== undefined && (effTotLev !== undefined || invalidLevNeg)) {
    const cushPct = !invalidLevNeg && effTotLev !== undefined ? ((maxCovLev - effTotLev) / Math.max(0.01, maxCovLev)) * 100 : -100;
    const status = invalidLevNeg || (effTotLev !== undefined && effTotLev > maxCovLev + 1e-6) ? "FAIL" : cushPct < 10 ? "WARNING" : "PASS";
    addCheck({
      kind: "DL_DDTL_COVENANTS",
      sheetName: data.maxLeverageCovenantX!.ref.sheet,
      category: "Maintenance Covenants",
      title: `Total Leverage Maintenance Covenant (<= ${maxCovLev.toFixed(2)}×)`,
      expectedValue: maxCovLev,
      actualValue: effTotLev,
      variance: effTotLev !== undefined ? effTotLev - maxCovLev : undefined,
      unit: "MULTIPLE",
      status,
      detail: invalidLevNeg
        ? `Leverage covenant BREACH: Negative EBITDA / distressed leverage (${effTotLev !== undefined ? `${effTotLev.toFixed(2)}×` : "N/M"}) cannot satisfy <= ${maxCovLev.toFixed(2)}× covenant.`
        : status === "FAIL"
          ? `Leverage covenant BREACH: Actual ${effTotLev!.toFixed(2)}× exceeds Max Covenant ${maxCovLev.toFixed(2)}×.`
          : status === "WARNING"
            ? `Tight leverage headroom (${cushPct.toFixed(1)}%): Actual ${effTotLev!.toFixed(2)}× vs Max Covenant ${maxCovLev.toFixed(2)}×.`
            : `Clean leverage compliance: Actual ${effTotLev!.toFixed(2)}× vs Max Covenant ${maxCovLev.toFixed(2)}× (${cushPct.toFixed(1)}% headroom).`,
      refs: [data.maxLeverageCovenantX!.ref, ...(data.totalLeverageX ? [data.totalLeverageX.ref] : [])],
    });
  }

  // Call Protection / Prepayment Penalty Proof
  const callPricePct = data.callPricePct?.value;
  if (callPricePct !== undefined && effTotal !== undefined && data.prepaymentPenalty) {
    const expectedPenalty = effTotal * Math.max(0, callPricePct - 100) / 100;
    const diff = data.prepaymentPenalty.value - expectedPenalty;
    const ok = callPricePct >= 100 - 1e-6 && moneyMatches(expectedPenalty, data.prepaymentPenalty.value, Math.max(effTotal * 0.01, expectedPenalty, 1));
    addCheck({
      kind: "DL_DDTL_COVENANTS",
      sheetName: data.prepaymentPenalty.ref.sheet,
      category: "Call Protection",
      title: "Call Protection Prepayment Penalty (Principal × (Call % − 100%))",
      expectedValue: expectedPenalty,
      actualValue: data.prepaymentPenalty.value,
      variance: diff,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: callPricePct < 100 - 1e-6
        ? `Invalid Call Protection Price (${callPricePct.toFixed(2)}% < 100%): redemption price must be at or above par (100%+).`
        : ok
          ? `Prepayment penalty (${fmtMoney(data.prepaymentPenalty.value, ccy)}) ties to ${fmtMoney(effTotal, ccy)} × (${callPricePct.toFixed(2)}% − 100%).`
          : `Call protection mismatch: expected ${fmtMoney(expectedPenalty, ccy)} at ${callPricePct.toFixed(2)}% call price vs reported ${fmtMoney(data.prepaymentPenalty.value, ccy)}.`,
      refs: [data.callPricePct!.ref, data.prepaymentPenalty.ref],
    });
  }

  // Multi-Period DDTL Draw & Debt Balance Roll-Forward Schedule Checks (RT129-09: separate Interest+Fees vs Total Debt Service incl. Amort!)
  for (let i = 0; i < data.ddtlSchedule.length; i++) {
    const p = data.ddtlSchedule[i]!;
    if (p.openingDrawn !== undefined && p.endingDrawn !== undefined && (p.newDdtlDraws !== undefined || p.scheduledAmort !== undefined)) {
      const draws = p.newDdtlDraws ?? 0;
      const schAmort = Math.abs(p.scheduledAmort ?? 0);
      const expectedEnd = p.openingDrawn + draws - schAmort;
      const diff = p.endingDrawn - expectedEnd;
      const ok = moneyMatches(expectedEnd, p.endingDrawn, Math.max(Math.abs(p.openingDrawn), Math.abs(expectedEnd), 1));
      const rRefs = [
        data.scheduleRefs.get(`${p.col}:openingDrawn`),
        data.scheduleRefs.get(`${p.col}:newDdtlDraws`),
        data.scheduleRefs.get(`${p.col}:scheduledAmort`),
        data.scheduleRefs.get(`${p.col}:endingDrawn`),
      ].filter((r): r is DirectLendingCellRef => Boolean(r));
      addCheck({
        kind: "DL_DDTL_COVENANTS",
        sheetName: rRefs[0]?.sheet ?? data.sheetName,
        category: "DDTL Roll-Forward Schedule",
        title: `${p.periodLabel} Drawn Debt Roll-Forward (Open + Draws − Amort = End)`,
        expectedValue: expectedEnd,
        actualValue: p.endingDrawn,
        variance: diff,
        unit: "MONEY",
        status: ok ? "PASS" : "FAIL",
        detail: ok
          ? `${p.periodLabel} drawn balance ties: ${fmtMoney(p.openingDrawn, ccy)} + ${fmtMoney(draws, ccy)} − ${fmtMoney(schAmort, ccy)} = ${fmtMoney(p.endingDrawn, ccy)}.`
          : `${p.periodLabel} roll-forward break: expected ${fmtMoney(expectedEnd, ccy)} vs reported ${fmtMoney(p.endingDrawn, ccy)} (Δ ${fmtMoney(diff, ccy)}).`,
        refs: rRefs,
      });
    }
    if (i > 0) {
      const prev = data.ddtlSchedule[i - 1]!;
      if (prev.endingDrawn !== undefined && p.openingDrawn !== undefined) {
        const diff = p.openingDrawn - prev.endingDrawn;
        const ok = moneyMatches(prev.endingDrawn, p.openingDrawn, Math.max(Math.abs(prev.endingDrawn), 1));
        const rRefs = [
          data.scheduleRefs.get(`${prev.col}:endingDrawn`),
          data.scheduleRefs.get(`${p.col}:openingDrawn`),
        ].filter((r): r is DirectLendingCellRef => Boolean(r));
        addCheck({
          kind: "DL_DDTL_COVENANTS",
          sheetName: rRefs[0]?.sheet ?? data.sheetName,
          category: "DDTL Roll-Forward Schedule",
          title: `${prev.periodLabel} → ${p.periodLabel} Opening/Closing Debt Continuity`,
          expectedValue: prev.endingDrawn,
          actualValue: p.openingDrawn,
          variance: diff,
          unit: "MONEY",
          status: ok ? "PASS" : "FAIL",
          detail: ok
            ? `${p.periodLabel} Opening Drawn (${fmtMoney(p.openingDrawn, ccy)}) links cleanly to ${prev.periodLabel} Ending Drawn.`
            : `Roll-forward discontinuity: ${prev.periodLabel} Ending (${fmtMoney(prev.endingDrawn, ccy)}) ≠ ${p.periodLabel} Opening (${fmtMoney(p.openingDrawn, ccy)}).`,
          refs: rRefs,
        });
      }
    }
    if (p.cashInterest !== undefined && p.tickingFee !== undefined && p.totalInterestAndFees !== undefined) {
      const expectedIf = p.cashInterest + p.tickingFee;
      const diff = p.totalInterestAndFees - expectedIf;
      const ok = moneyMatches(expectedIf, p.totalInterestAndFees, Math.max(Math.abs(expectedIf), 1));
      const rRefs = [
        data.scheduleRefs.get(`${p.col}:cashInterest`),
        data.scheduleRefs.get(`${p.col}:tickingFee`),
        data.scheduleRefs.get(`${p.col}:totalInterestAndFees`),
      ].filter((r): r is DirectLendingCellRef => Boolean(r));
      addCheck({
        kind: "DL_DDTL_COVENANTS",
        sheetName: rRefs[0]?.sheet ?? data.sheetName,
        category: "DDTL Roll-Forward Schedule",
        title: `${p.periodLabel} Total Interest & Fees Footing`,
        expectedValue: expectedIf,
        actualValue: p.totalInterestAndFees,
        variance: diff,
        unit: "MONEY",
        status: ok ? "PASS" : "FAIL",
        detail: ok
          ? `${p.periodLabel} Interest (${fmtMoney(p.cashInterest, ccy)}) + Ticking Fee (${fmtMoney(p.tickingFee, ccy)}) = ${fmtMoney(p.totalInterestAndFees, ccy)}.`
          : `${p.periodLabel} interest & fees break: expected ${fmtMoney(expectedIf, ccy)} vs reported ${fmtMoney(p.totalInterestAndFees, ccy)}.`,
        refs: rRefs,
      });
    }
    if (p.cashInterest !== undefined && p.tickingFee !== undefined && p.totalDebtService !== undefined) {
      const intPlusFee = p.cashInterest + p.tickingFee;
      const withAmort = intPlusFee + Math.abs(p.scheduledAmort ?? 0);
      // Accept either Interest+Fees+Amort (standard institutional Debt Service) OR Interest+Fees when no amort is included in that row's convention
      const matchesWithAmort = p.scheduledAmort !== undefined && moneyMatches(withAmort, p.totalDebtService, Math.max(Math.abs(withAmort), 1));
      const matchesIntFee = moneyMatches(intPlusFee, p.totalDebtService, Math.max(Math.abs(intPlusFee), 1));
      const expectedDs = p.scheduledAmort !== undefined && !matchesIntFee ? withAmort : intPlusFee;
      const ok = matchesWithAmort || matchesIntFee;
      const diff = p.totalDebtService - expectedDs;
      const rRefs = [
        data.scheduleRefs.get(`${p.col}:cashInterest`),
        data.scheduleRefs.get(`${p.col}:tickingFee`),
        ...(matchesWithAmort || (!ok && p.scheduledAmort !== undefined) ? [data.scheduleRefs.get(`${p.col}:scheduledAmort`)] : []),
        data.scheduleRefs.get(`${p.col}:totalDebtService`),
      ].filter((r): r is DirectLendingCellRef => Boolean(r));
      addCheck({
        kind: "DL_DDTL_COVENANTS",
        sheetName: rRefs[0]?.sheet ?? data.sheetName,
        category: "DDTL Roll-Forward Schedule",
        title: `${p.periodLabel} Total Debt Service Footing`,
        expectedValue: expectedDs,
        actualValue: p.totalDebtService,
        variance: diff,
        unit: "MONEY",
        status: ok ? "PASS" : "FAIL",
        detail: ok
          ? `${p.periodLabel} Total Debt Service (${fmtMoney(p.totalDebtService, ccy)}) ties cleanly to ${matchesWithAmort ? "Interest + Ticking Fee + Scheduled Amort" : "Interest + Ticking Fee"}.`
          : `${p.periodLabel} debt service break: expected ${fmtMoney(expectedDs, ccy)} vs reported ${fmtMoney(p.totalDebtService, ccy)}.`,
        refs: rRefs,
      });
    }
  }

  // ── 4. Agreement Among Lenders (AAL) Enforcement / Distress Waterfall Proofs (RT129-07 + RT129-14) ──
  const pool = data.enforcementRecoveryPool?.value;
  if (pool !== undefined && foPrincipal !== undefined && loPrincipal !== undefined) {
    const badPrincipal = foPrincipal < 0 || loPrincipal < 0;
    const clampedPool = Math.max(0, pool);
    const expFoRec = badPrincipal ? 0 : Math.min(foPrincipal, clampedPool);
    const expLoRec = badPrincipal ? 0 : Math.min(loPrincipal, Math.max(0, clampedPool - expFoRec));
    const expTotRec = expFoRec + expLoRec;

    if (data.firstOutRecovery) {
      const diff = data.firstOutRecovery.value - expFoRec;
      const ok = !badPrincipal && moneyMatches(expFoRec, data.firstOutRecovery.value, Math.max(foPrincipal, clampedPool, 1));
      addCheck({
        kind: "DL_AAL_ENFORCEMENT",
        sheetName: data.firstOutRecovery.ref.sheet,
        category: "AAL Enforcement Waterfall",
        title: "First-Out Enforcement Recovery (min(FO Principal, Recovery Pool))",
        expectedValue: expFoRec,
        actualValue: data.firstOutRecovery.value,
        variance: diff,
        unit: "MONEY",
        status: ok ? "PASS" : "FAIL",
        detail: badPrincipal
          ? `Invalid negative tranche principal in AAL enforcement waterfall (FO=${fmtMoney(foPrincipal, ccy)}, LO=${fmtMoney(loPrincipal, ccy)}).`
          : ok
            ? `First-Out priority recovery (${fmtMoney(data.firstOutRecovery.value, ccy)}) respects AAL senior waterfall on ${fmtMoney(pool, ccy)} pool.`
            : `AAL First-Out priority violation: expected ${fmtMoney(expFoRec, ccy)} vs reported ${fmtMoney(data.firstOutRecovery.value, ccy)}.`,
        refs: [data.enforcementRecoveryPool!.ref, data.firstOutPrincipal!.ref, data.firstOutRecovery.ref],
      });
    }

    if (data.firstOutRecoveryPct && foPrincipal > 0) {
      const expFoPct = (expFoRec / foPrincipal) * 100;
      const diff = data.firstOutRecoveryPct.value - expFoPct;
      const ok = !badPrincipal && Number.isFinite(diff) && Math.abs(diff) <= pctTol;
      addCheck({
        kind: "DL_AAL_ENFORCEMENT",
        sheetName: data.firstOutRecoveryPct.ref.sheet,
        category: "AAL Enforcement Waterfall",
        title: "First-Out Recovery %",
        expectedValue: expFoPct,
        actualValue: data.firstOutRecoveryPct.value,
        variance: diff,
        unit: "PCT",
        status: ok ? "PASS" : "FAIL",
        detail: ok
          ? `First-Out recovery rate (${data.firstOutRecoveryPct.value.toFixed(2)}%) matches AAL waterfall (${expFoPct.toFixed(2)}%).`
          : `First-Out recovery % mismatch: expected ${expFoPct.toFixed(2)}% vs reported ${data.firstOutRecoveryPct.value.toFixed(2)}%.`,
        refs: [data.firstOutPrincipal!.ref, data.firstOutRecoveryPct.ref],
      });
    }

    if (data.lastOutRecovery) {
      const diff = data.lastOutRecovery.value - expLoRec;
      const ok = !badPrincipal && moneyMatches(expLoRec, data.lastOutRecovery.value, Math.max(loPrincipal, clampedPool, 1));
      addCheck({
        kind: "DL_AAL_ENFORCEMENT",
        sheetName: data.lastOutRecovery.ref.sheet,
        category: "AAL Enforcement Waterfall",
        title: "Last-Out Enforcement Recovery (Residual After First-Out Paid in Full)",
        expectedValue: expLoRec,
        actualValue: data.lastOutRecovery.value,
        variance: diff,
        unit: "MONEY",
        status: ok ? "PASS" : "FAIL",
        detail: badPrincipal
          ? `Invalid negative tranche principal in AAL enforcement waterfall (FO=${fmtMoney(foPrincipal, ccy)}, LO=${fmtMoney(loPrincipal, ccy)}).`
          : ok
            ? `Last-Out recovery (${fmtMoney(data.lastOutRecovery.value, ccy)}) matches AAL residual waterfall (${fmtMoney(expLoRec, ccy)}).`
            : `AAL Last-Out waterfall break: expected ${fmtMoney(expLoRec, ccy)} vs reported ${fmtMoney(data.lastOutRecovery.value, ccy)}.`,
        refs: [data.enforcementRecoveryPool!.ref, data.lastOutPrincipal!.ref, data.lastOutRecovery.ref],
      });
    }

    if (data.lastOutRecoveryPct && loPrincipal > 0) {
      const expLoPct = (expLoRec / loPrincipal) * 100;
      const diff = data.lastOutRecoveryPct.value - expLoPct;
      const ok = !badPrincipal && Number.isFinite(diff) && Math.abs(diff) <= pctTol;
      addCheck({
        kind: "DL_AAL_ENFORCEMENT",
        sheetName: data.lastOutRecoveryPct.ref.sheet,
        category: "AAL Enforcement Waterfall",
        title: "Last-Out Recovery %",
        expectedValue: expLoPct,
        actualValue: data.lastOutRecoveryPct.value,
        variance: diff,
        unit: "PCT",
        status: ok ? "PASS" : "FAIL",
        detail: ok
          ? `Last-Out recovery rate (${data.lastOutRecoveryPct.value.toFixed(2)}%) matches AAL residual (${expLoPct.toFixed(2)}%).`
          : `Last-Out recovery % mismatch: expected ${expLoPct.toFixed(2)}% vs reported ${data.lastOutRecoveryPct.value.toFixed(2)}%.`,
        refs: [data.lastOutPrincipal!.ref, data.lastOutRecoveryPct.ref],
      });
    }

    if (data.totalUnitrancheRecovery) {
      const diff = data.totalUnitrancheRecovery.value - expTotRec;
      const ok = !badPrincipal && moneyMatches(expTotRec, data.totalUnitrancheRecovery.value, Math.max(effTotal ?? 0, clampedPool, 1));
      addCheck({
        kind: "DL_AAL_ENFORCEMENT",
        sheetName: data.totalUnitrancheRecovery.ref.sheet,
        category: "AAL Enforcement Waterfall",
        title: "Total Unitranche Enforcement Recovery (FO + LO Conservation)",
        expectedValue: expTotRec,
        actualValue: data.totalUnitrancheRecovery.value,
        variance: diff,
        unit: "MONEY",
        status: ok ? "PASS" : "FAIL",
        detail: badPrincipal
          ? `Invalid negative tranche principal in AAL enforcement waterfall.`
          : ok
            ? `Total enforcement recovery (${fmtMoney(data.totalUnitrancheRecovery.value, ccy)}) conserves FO + LO proceeds with zero leakage.`
            : `Total enforcement recovery mismatch: expected ${fmtMoney(expTotRec, ccy)} vs reported ${fmtMoney(data.totalUnitrancheRecovery.value, ccy)}.`,
        refs: [
          ...(data.firstOutRecovery ? [data.firstOutRecovery.ref] : []),
          ...(data.lastOutRecovery ? [data.lastOutRecovery.ref] : []),
          data.totalUnitrancheRecovery.ref,
        ],
      });
    }
  } else if (data.firstOutRecovery && data.lastOutRecovery && data.totalUnitrancheRecovery) {
    // RT129-14: Even without an explicit Recovery Pool row, prove FO Rec + LO Rec === Total Recovery!
    const expSum = data.firstOutRecovery.value + data.lastOutRecovery.value;
    const diff = data.totalUnitrancheRecovery.value - expSum;
    const badNeg = data.firstOutRecovery.value < 0 || data.lastOutRecovery.value < 0 || data.totalUnitrancheRecovery.value < 0;
    const ok = !badNeg && moneyMatches(expSum, data.totalUnitrancheRecovery.value, Math.max(Math.abs(expSum), 1));
    addCheck({
      kind: "DL_AAL_ENFORCEMENT",
      sheetName: data.totalUnitrancheRecovery.ref.sheet,
      category: "AAL Enforcement Waterfall",
      title: "Total Unitranche Enforcement Recovery (FO + LO Footing)",
      expectedValue: Number.isFinite(expSum) ? expSum : undefined,
      actualValue: data.totalUnitrancheRecovery.value,
      variance: Number.isFinite(diff) ? diff : undefined,
      unit: "MONEY",
      status: ok ? "PASS" : "FAIL",
      detail: ok
        ? `Total enforcement recovery (${fmtMoney(data.totalUnitrancheRecovery.value, ccy)}) equals FO Recovery + LO Recovery.`
        : `Enforcement recovery footing break: FO (${fmtMoney(data.firstOutRecovery.value, ccy)}) + LO (${fmtMoney(data.lastOutRecovery.value, ccy)}) = ${fmtMoney(expSum, ccy)} vs reported Total ${fmtMoney(data.totalUnitrancheRecovery.value, ccy)}.`,
      refs: [data.firstOutRecovery.ref, data.lastOutRecovery.ref, data.totalUnitrancheRecovery.ref],
    });
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  let overallStatus: DirectLendingReport["overallStatus"];
  let unitrancheScore = 0;
  let unitrancheGrade: DirectLendingMetrics["unitrancheGrade"] = "N/A";
  if (checks.length === 0) {
    overallStatus = "INCOMPLETE";
  } else {
    unitrancheScore = Math.max(0, Math.min(100, Math.round(100 - failCount * 20 - warningCount * 8)));
    if (failCount > 0) {
      overallStatus = "FAIL";
      unitrancheScore = Math.min(unitrancheScore, 69);
    } else if (warningCount > 0) {
      overallStatus = "WARNING";
      unitrancheScore = Math.min(unitrancheScore, 89);
    } else {
      overallStatus = "PASS";
    }
    if (unitrancheScore >= 95) unitrancheGrade = "A+";
    else if (unitrancheScore >= 88) unitrancheGrade = "A";
    else if (unitrancheScore >= 80) unitrancheGrade = "B";
    else if (unitrancheScore >= 70) unitrancheGrade = "C";
    else if (unitrancheScore >= 60) unitrancheGrade = "D";
    else unitrancheGrade = "F";
  }

  const metrics: DirectLendingMetrics = {
    currency: ccy,
    adjustedEbitda: ebitda,
    unrestrictedCash: cash,
    totalUnitranchePrincipal: effTotal,
    firstOutPrincipal: foPrincipal,
    lastOutPrincipal: loPrincipal,
    firstOutSharePct: data.firstOutSharePct?.value ?? (foPrincipal !== undefined && effTotal && effTotal > 0 ? (foPrincipal / effTotal) * 100 : undefined),
    lastOutSharePct: data.lastOutSharePct?.value ?? (loPrincipal !== undefined && effTotal && effTotal > 0 ? (loPrincipal / effTotal) * 100 : undefined),
    firstOutLeverageX: effFoLev,
    totalLeverageX: effTotLev,
    netLeverageX: data.netLeverageX?.value ?? computedNetLev,
    sofrRatePct: sofr,
    sofrFloorPct: floor,
    effectiveBaseRatePct: effBase,
    unitrancheSpreadPct: unitSpread,
    allInUnitrancheCouponPct: effCoupon,
    grossAnnualInterest: effGrossInt,
    firstOutSpreadPct: foSpread,
    aalSkimPct: data.aalSkimPct?.value ?? computedSkim,
    firstOutYieldPct: effFoYield,
    firstOutAnnualInterest: effFoInt,
    lastOutEnhancedSpreadPct: effLoSpread,
    lastOutEnhancedYieldPct: effLoYield,
    lastOutAnnualInterest: effLoInt,
    oidPct,
    oidDiscountAmount: effOidAmt,
    upfrontFees: data.upfrontFees?.value,
    netFundedProceeds: data.netFundedProceeds?.value,
    takeoutYears: data.takeoutYears?.value ?? (oidPct !== undefined ? 3 : undefined),
    yieldToTakeoutPct: data.yieldToTakeoutPct?.value ?? computedYtm3,
    ddtlCommitment: ddtlComm,
    ddtlDrawn,
    ddtlUndrawn: effUndrawn,
    ddtlTickingFeePct: tickingPct,
    ddtlAnnualTickingFee: data.ddtlAnnualTickingFee?.value,
    maintenanceCapex: data.maintenanceCapex?.value,
    cashTaxes: data.cashTaxes?.value,
    scheduledAmortization: data.scheduledAmortization?.value,
    fccrX: effFccr,
    maxLeverageCovenantX: maxCovLev,
    leverageCushionPct: data.leverageCushionPct?.value ?? computedCushionPct,
    callPricePct,
    prepaymentPenalty: data.prepaymentPenalty?.value,
    enforcementRecoveryPool: pool,
    firstOutRecovery: data.firstOutRecovery?.value,
    firstOutRecoveryPct: data.firstOutRecoveryPct?.value,
    lastOutRecovery: data.lastOutRecovery?.value,
    lastOutRecoveryPct: data.lastOutRecoveryPct?.value,
    totalUnitrancheRecovery: data.totalUnitrancheRecovery?.value,
    unitrancheScore,
    unitrancheGrade,
  };

  return {
    engine: "Crossfoot Institutional Direct Lending & Unitranche FOLO AAL Engine",
    version: CROSSFOOT_VERSION,
    sourceName: input.sourceName ?? data.sheetName,
    evaluatedAtIso: new Date().toISOString(),
    overallStatus,
    metrics,
    ddtlSchedule: data.ddtlSchedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

// RT129-16: Escape Markdown pipes, newlines, control chars, and BiDi overrides in all dynamic cells/headers!
function escMdCell(raw: string): string {
  return raw
    .replace(/[\r\n\u2028\u2029]+/g, " ")
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\|/g, "\\|")
    .replace(/`/g, "\\`")
    .trim();
}

export function renderDirectLendingMarkdown(report: DirectLendingReport, engagement?: EngagementMetadata): string {
  const m = report.metrics;
  const ccy = escMdCell(m.currency);
  const engBits: string[] = [];
  if (engagement?.clientName?.trim()) engBits.push(`Client: ${escMdCell(engagement.clientName)}`);
  if (engagement?.engagementPeriod?.trim()) engBits.push(`Period: ${escMdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy?.trim()) engBits.push(`Prepared By: ${escMdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer?.trim()) engBits.push(`Reviewer: ${escMdCell(engagement.reviewer)}`);
  const lines: string[] = [
    `# Direct Lending & Unitranche FOLO AAL Audit Memo`,
    ``,
    `- **Source:** ${escMdCell(report.sourceName)}`,
    ...(engBits.length > 0 ? [`- **Engagement:** ${engBits.join(" · ")}`] : []),
    `- **Engine:** ${escMdCell(report.engine)} (v${escMdCell(report.version)})`,
    `- **Status:** **${report.overallStatus}** — Score **${m.unitrancheScore}/100 (${m.unitrancheGrade})** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    `- **Currency:** ${ccy}`,
    ``,
    `## Key Unitranche & AAL Pricing Metrics`,
    `| Metric | Value |`,
    `| --- | ---: |`,
    `| Total Unitranche Principal | ${fmtVal(m.totalUnitranchePrincipal, "MONEY", m.currency)} |`,
    `| First-Out / Last-Out Split | ${fmtVal(m.firstOutPrincipal, "MONEY", m.currency)} (${fmtVal(m.firstOutSharePct, "PCT", m.currency)}) / ${fmtVal(m.lastOutPrincipal, "MONEY", m.currency)} (${fmtVal(m.lastOutSharePct, "PCT", m.currency)}) |`,
    `| First-Out / Total / Net Leverage | ${fmtVal(m.firstOutLeverageX, "MULTIPLE", m.currency)} / ${fmtVal(m.totalLeverageX, "MULTIPLE", m.currency)} / ${fmtVal(m.netLeverageX, "MULTIPLE", m.currency)} |`,
    `| All-In Unitranche Coupon | ${fmtVal(m.allInUnitrancheCouponPct, "PCT", m.currency)} |`,
    `| AAL Fee Skim / First-Out Yield / Last-Out Enhanced Yield | ${fmtVal(m.aalSkimPct, "PCT", m.currency)} / ${fmtVal(m.firstOutYieldPct, "PCT", m.currency)} / ${fmtVal(m.lastOutEnhancedYieldPct, "PCT", m.currency)} |`,
    `| Yield-to-Takeout (with OID) | ${fmtVal(m.yieldToTakeoutPct, "PCT", m.currency)} |`,
    `| Fixed Charge Coverage Ratio (FCCR) | ${fmtVal(m.fccrX, "MULTIPLE", m.currency)} |`,
    `| Leverage Covenant Cushion | ${fmtVal(m.leverageCushionPct, "PCT", m.currency)} |`,
    ``,
    `## Audit Check Ledger`,
    `| ID | Category | Check | Expected | Actual | Status |`,
    `| --- | --- | --- | ---: | ---: | :---: |`,
  ];

  for (const c of report.checks) {
    lines.push(
      `| ${escMdCell(c.id)} | ${escMdCell(c.category)} | ${escMdCell(c.title)} | ${fmtVal(c.expectedValue, c.unit, m.currency)} | ${fmtVal(c.actualValue, c.unit, m.currency)} | **${c.status}** |`,
    );
  }

  if (report.ddtlSchedule.length > 0) {
    lines.push(
      ``,
      `## Multi-Period DDTL Draw & Interest Schedule`,
      `| Period | Opening Drawn | New DDTL Draws | Scheduled Amort | Ending Drawn | Undrawn DDTL | Cash Interest | Ticking Fee |`,
      `| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |`,
    );
    for (const p of report.ddtlSchedule) {
      lines.push(
        `| ${escMdCell(p.periodLabel)} | ${fmtVal(p.openingDrawn, "MONEY", m.currency)} | ${fmtVal(p.newDdtlDraws, "MONEY", m.currency)} | ${fmtVal(p.scheduledAmort, "MONEY", m.currency)} | ${fmtVal(p.endingDrawn, "MONEY", m.currency)} | ${fmtVal(p.undrawnDdtl, "MONEY", m.currency)} | ${fmtVal(p.cashInterest, "MONEY", m.currency)} | ${fmtVal(p.tickingFee, "MONEY", m.currency)} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings`);
    for (const w of report.warnings) lines.push(`- ${escMdCell(w)}`);
  }

  return lines.join("\n");
}
