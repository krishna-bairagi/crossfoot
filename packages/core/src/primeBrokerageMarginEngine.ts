/**
 * Crossfoot v15.2.0 — HISTORIC DOUBLE MILESTONE (1,650 CANONICAL FUNCTIONS & 30 ENTERPRISE SUPER-ENGINES!!):
 * Enterprise Platform Super-Engine #30:
 * Institutional Prime Brokerage, Hedge Fund Margin Financing, Reg T / Portfolio Margin (TIMS),
 * Gross / Net / Beta-Adjusted Exposure, Short Rebate & Hard-to-Borrow (HTB) Financing & Rule 15c3-3 Rehypothecation Engine
 *
 * Deterministic, zero-upload verification of Prime Brokerage Daily Margin Statements,
 * Multi-Prime Hedge Fund Risk & Financing Reports, Reg T / Portfolio Margin (TIMS) Schedules & Stock Loan Tapes:
 *  1. NAV, Equity Bridge & Portfolio Exposure Proofs:
 *     Net Asset Value (NAV / Net Equity) = Long MV − |Short MV| + Cash Balance − Margin Debit (+ Short Credit Proceeds);
 *     Gross Market Value (GMV) = Long MV + |Short MV|; Net Market Value (NMV) = Long MV − |Short MV|;
 *     Gross Exposure (%) = GMV / NAV × 100 (Watch > maxGrossExposurePct [300%], FAIL > maxGrossExposurePct × 1.5);
 *     Net Exposure (%) = NMV / NAV × 100; Long / Short Ratio (x) = Long MV / |Short MV|;
 *     Beta-Adjusted Net Exposure (%) = (Long MV × Long Beta − |Short MV| × Short Beta) / NAV × 100
 *  2. Reg T / Portfolio Margin (TIMS) & Margin Call Liquidity Gate:
 *     Reg T Initial Margin (50% × GMV) & House / Portfolio Margin Requirement;
 *     Margin Utilization (%) = Total Margin Requirement / Net Equity × 100 (Watch > maxMarginUtilPct [75%], CRITICAL FAIL > 100% Margin Call!);
 *     Excess Margin / Free Equity = Net Equity − Total Margin Requirement (CRITICAL FAIL < 0 -> Active Margin Call!);
 *     Excess Liquidity Buffer (%) = Excess Margin / Net Equity × 100 (Watch < minExcessMarginPct [20%]);
 *     TIMS Stress Loss Coverage Guard (Margin Requirement >= TIMS Stress Loss & Net Equity > TIMS Stress Loss)
 *  3. Prime Financing, Short Rebate, HTB Stock Loan & SEC Rule 15c3-3 Rehypothecation Cap:
 *     Margin Debit Interest = Margin Debit × Debit Rate %; Short Rebate Income = Short Proceeds (or |Short MV|) × Rebate Rate %;
 *     Hard-to-Borrow (HTB) Borrow Cost = HTB Short MV (or |Short MV|) × HTB Borrow Rate %;
 *     Net Financing & Borrow Drag (bps of NAV) = (Debit Interest + HTB Borrow Cost − Short Rebate Income) / NAV × 10,000;
 *     SEC Rule 15c3-3 140% Rehypothecation Cap: Rehypothecated Collateral / Margin Debit × 100 (Watch > 130%, CRITICAL FAIL > 140%!)
 *  4. Multi-Prime Counterparty & Strategy Book Schedule (XLSX & PDF):
 *     Per-Book Gross & Net Exposure Proofs, Non-Negative Guard, Duplicate Book Guard,
 *     Single-Prime Counterparty Concentration Gate (Watch > maxSinglePrimePct [50%], FAIL > 80%),
 *     Schedule Total Footings (Long MV, Short MV, Gross MV, Net MV, Margin Requirement) back to Summary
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

export interface PrimeCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type PrimeCheckKind =
  | "PRIME_EVAL_ERROR"
  | "PRIME_EXPOSURE_NAV"
  | "PRIME_MARGIN_REQ"
  | "PRIME_FINANCING_HTB"
  | "PRIME_BOOK_SCHEDULE";

export interface PrimeAuditCheck {
  id: string;
  kind: PrimeCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "BPS" | "MULT";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: PrimeCellRef[];
}

export interface PrimeBookRow {
  bookName: string;
  row: number;
  primeBroker?: string;
  longMv?: number;
  shortMv?: number; // stored as positive magnitude of short exposure
  grossMv?: number;
  netMv?: number;
  marginReq?: number;
  excessMargin?: number;
  avgBorrowFeeBps?: number;
  refs?: Partial<
    Record<"longMv" | "shortMv" | "grossMv" | "netMv" | "marginReq" | "excessMargin" | "avgBorrowFeeBps", PrimeCellRef>
  >;
}

export interface PrimeBrokerageMetrics {
  currency: string;
  // Portfolio NAV & Exposure
  netAssetValue?: number;
  longMarketValue?: number;
  shortMarketValue?: number; // stored as positive magnitude
  cashBalance?: number;
  marginDebit?: number;
  shortCreditBalance?: number;
  grossMarketValue?: number;
  netMarketValue?: number;
  grossExposurePct?: number;
  netExposurePct?: number;
  longShortRatioX?: number;
  longBeta?: number;
  shortBeta?: number;
  betaAdjustedNetPct?: number;
  // Margin & TIMS Liquidity
  regTInitialMargin?: number;
  marginRequirement?: number;
  excessMargin?: number;
  marginUtilizationPct?: number;
  excessMarginPct?: number;
  timsStressLoss?: number;
  // Financing, Short Rebate, HTB & Rehypothecation
  debitFinancingRatePct?: number;
  marginDebitInterest?: number;
  shortRebateRatePct?: number;
  shortRebateIncome?: number;
  htbShortMv?: number;
  htbFeeRatePct?: number;
  htbBorrowCost?: number;
  netFinancingDragBps?: number;
  rehypothecatedCollateral?: number;
  rehypothecationRatioPct?: number;
  // Multi-Prime Book Schedule Aggregates
  bookCount: number;
  bookTotalLongMv?: number;
  bookTotalShortMv?: number;
  bookTotalGrossMv?: number;
  bookTotalNetMv?: number;
  bookTotalMarginReq?: number;
  maxSinglePrimeSharePct?: number;
  // Overall Score
  primeScore: number;
  primeGrade: "A+" | "A" | "B+" | "B" | "C" | "D" | "F";
}

export interface PrimeBrokerageAuditOptions {
  maxGrossExposurePct?: number; // Default 300% (FAIL > 450%)
  maxMarginUtilPct?: number; // Default 75% (CRITICAL FAIL > 100%)
  minExcessMarginPct?: number; // Default 20% (CRITICAL FAIL < 0%)
  maxFinancingDragBps?: number; // Default 250 bps (FAIL > 500 bps)
  maxSinglePrimePct?: number; // Default 50% (FAIL > 80%)
  maxRehypoPct?: number; // Default 140% SEC Rule 15c3-3 statutory cap!
  currency?: string;
  materiality?: number;
}

export interface PrimeBrokerageAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "none";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: PrimeBrokerageMetrics;
  checks: PrimeAuditCheck[];
  books: PrimeBookRow[];
  warnings: string[];
}

type FieldKey =
  | "netAssetValue"
  | "longMarketValue"
  | "shortMarketValue"
  | "cashBalance"
  | "marginDebit"
  | "shortCreditBalance"
  | "grossMarketValue"
  | "netMarketValue"
  | "grossExposurePct"
  | "netExposurePct"
  | "longShortRatioX"
  | "longBeta"
  | "shortBeta"
  | "betaAdjustedNetPct"
  | "regTInitialMargin"
  | "marginRequirement"
  | "excessMargin"
  | "marginUtilizationPct"
  | "excessMarginPct"
  | "timsStressLoss"
  | "debitFinancingRatePct"
  | "marginDebitInterest"
  | "shortRebateRatePct"
  | "shortRebateIncome"
  | "htbShortMv"
  | "htbFeeRatePct"
  | "htbBorrowCost"
  | "netFinancingDragBps"
  | "rehypothecatedCollateral"
  | "rehypothecationRatioPct";

interface ExtractedField {
  value: number;
  ref: PrimeCellRef;
  score: number;
}

const KNOWN_ISO_CCY_SRC =
  "(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|INR|KRW|BRL|MXN|TWD|SEK|NOK|DKK|ZAR|PLN|AED|SAR|NZD)";

const EXPLICIT_PRIME_SHEET_RE =
  /(?:^|[\s_\-/])(?:prime(?:[\s_-]*broker(?:age)?)?|margin(?:[\s_-]*(?:summary|statement|req|financing))?|reg[\s_-]*t|tims|portfolio[\s_-]*margin|stock[\s_-]*loan|htb|rehypo(?:thecation)?|pb[\s_-]*(?:margin|summary|exposure)|short[\s_-]*rebate|hedge[\s_-]*fund[\s_-]*margin)(?:$|[\s_\-/])/i;

// Unambiguous Prime Brokerage / Hedge Fund Margin anchors (zero overlap with generic corporate/SaaS/CRE!)
const CORE_UNAMBIGUOUS_PRIME_ANCHORS = new Set<FieldKey>([
  "longMarketValue",
  "shortMarketValue",
  "grossMarketValue",
  "netMarketValue",
  "grossExposurePct",
  "netExposurePct",
  "betaAdjustedNetPct",
  "regTInitialMargin",
  "marginRequirement",
  "excessMargin",
  "marginUtilizationPct",
  "excessMarginPct",
  "timsStressLoss",
  "marginDebit",
  "shortCreditBalance",
  "shortRebateRatePct",
  "shortRebateIncome",
  "htbShortMv",
  "htbFeeRatePct",
  "htbBorrowCost",
  "netFinancingDragBps",
  "rehypothecatedCollateral",
  "rehypothecationRatioPct",
]);

const PCT_FIELDS = new Set<FieldKey>([
  "grossExposurePct",
  "netExposurePct",
  "betaAdjustedNetPct",
  "marginUtilizationPct",
  "excessMarginPct",
  "debitFinancingRatePct",
  "shortRebateRatePct",
  "htbFeeRatePct",
  "rehypothecationRatioPct",
]);

const BPS_FIELDS = new Set<FieldKey>(["netFinancingDragBps"]);

const MULT_FIELDS = new Set<FieldKey>(["longShortRatioX", "longBeta", "shortBeta"]);

const MONETARY_FIELDS = new Set<FieldKey>([
  "netAssetValue",
  "longMarketValue",
  "shortMarketValue",
  "cashBalance",
  "marginDebit",
  "shortCreditBalance",
  "grossMarketValue",
  "netMarketValue",
  "regTInitialMargin",
  "marginRequirement",
  "excessMargin",
  "timsStressLoss",
  "marginDebitInterest",
  "shortRebateIncome",
  "htbShortMv",
  "htbBorrowCost",
  "rehypothecatedCollateral",
]);

const RATIO_ONLY_GUARD_RE = /(?:\bratio\b|\bpct\b|\bpercent(?:age)?\b|%|\bbps\b|\bbasis\s*points?\b|\brate\b|\bbeta\b|\butilization\b)/i;

const FIELD_PATTERNS: Array<{ key: FieldKey; patterns: RegExp[]; anti?: RegExp }> = [
  // Percent / BPS / Ratio fields first so "Gross Exposure (%)" never binds to grossMarketValue!
  {
    key: "betaAdjustedNetPct",
    patterns: [
      /\bbeta[\s-]*adj(?:usted)?\s*net(?:\s*exposure)?(?:\s*\(%?\)|\s*%|\s*pct)?\b/i,
      /\bnet\s*beta[\s-]*adj(?:usted)?\s*exposure\b/i,
    ],
  },
  {
    key: "grossExposurePct",
    patterns: [
      /\bgross\s*(?:leverage|exposure)\s*(?:\(%?\)|%|pct\b|ratio\b)/i,
      /^gross\s*exposure(?:\s*\(%?\)|\s*%|\s*pct)$/i,
      /\bgross\s*(?:mv|exposure)\s*(?:\/|to)\s*(?:nav|equity)\b/i,
    ],
    anti: /\b(?:market\s*value|\$|€|£|usd|eur|gbp|millions?|billions?)\b/i,
  },
  {
    key: "netExposurePct",
    patterns: [
      /\bnet\s*(?:leverage|exposure)\s*(?:\(%?\)|%|pct\b|ratio\b)/i,
      /^net\s*exposure(?:\s*\(%?\)|\s*%|\s*pct)$/i,
      /\bnet\s*(?:mv|exposure)\s*(?:\/|to)\s*(?:nav|equity)\b/i,
    ],
    anti: /\b(?:beta|market\s*value|\$|€|£|usd|eur|gbp|millions?|billions?)\b/i,
  },
  {
    key: "longShortRatioX",
    patterns: [
      /\blong\s*(?:\/|to|\-)\s*short\s*ratio\b/i,
      /\bl\/s\s*ratio\b/i,
    ],
  },
  {
    key: "longBeta",
    patterns: [/\blong\s*(?:book\s*|portfolio\s*)?beta\b/i],
    anti: /\b(?:adj|exposure|net)\b/i,
  },
  {
    key: "shortBeta",
    patterns: [/\bshort\s*(?:book\s*|portfolio\s*)?beta\b/i],
    anti: /\b(?:adj|exposure|net)\b/i,
  },
  {
    key: "marginUtilizationPct",
    patterns: [
      /\bmargin\s*utilization(?:\s*(?:ratio|%|pct|\(%?\)))?\b/i,
      /\bmargin\s*(?:req(?:uirement)?\s*)?(?:\/|to)\s*(?:nav|net\s*equity)\b/i,
    ],
  },
  {
    key: "excessMarginPct",
    patterns: [
      /\bexcess\s*(?:margin|liquidity)(?:\s*buffer)?\s*(?:\(%?\)|%|pct\b|ratio\b)/i,
      /\bfree\s*equity\s*(?:\(%?\)|%|pct\b|ratio\b)/i,
    ],
  },
  {
    key: "rehypothecationRatioPct",
    patterns: [
      /\brehypothecation\s*(?:ratio|%|pct|utilization)\b/i,
      /\b15c3[\s-]*3\s*rehypothecation\s*(?:ratio|%|pct)?\b/i,
      /\brehypothecated\s*(?:\/|to)\s*(?:margin\s*)?debit\b/i,
    ],
    anti: /\b(?:collateral\s*\(?\$|amount)\b/i,
  },
  {
    key: "debitFinancingRatePct",
    patterns: [
      /\b(?:margin\s*)?debit\s*(?:financing\s*|interest\s*)?rate\b/i,
      /\bprime\s*(?:margin\s*)?financing\s*rate\b/i,
    ],
  },
  {
    key: "shortRebateRatePct",
    patterns: [
      /\bshort\s*(?:credit\s*|stock\s*)?rebate\s*rate\b/i,
      /\b(?:gc|general\s*collateral)\s*rebate\s*rate\b/i,
    ],
  },
  {
    key: "htbFeeRatePct",
    patterns: [
      /\b(?:htb|hard[\s-]*to[\s-]*borrow|stock\s*loan|short\s*borrow)\s*(?:(?:borrow\s*)?fee\s*|borrow\s*)?rate\b/i,
      /\bavg\s*(?:htb|borrow)\s*fee\s*(?:rate|\(%?\)|%)\b/i,
    ],
  },
  {
    key: "netFinancingDragBps",
    patterns: [
      /\bnet\s*financing(?:\s*(?:&|and)\s*borrow)?\s*(?:drag|cost)(?:\s*(?:\(?bps\)?|bps\b|%\s*of\s*nav))?/i,
      /\bprime\s*financing\s*drag\b/i,
    ],
  },
  // Monetary Portfolio & Margin Fields
  {
    key: "netAssetValue",
    patterns: [
      /\b(?:fund\s*|portfolio\s*|total\s*)?net\s*asset\s*value(?:\s*\(nav\))?\b/i,
      /\b(?:net\s*liquidation\s*value|net\s*account\s*equity|prime\s*net\s*equity|total\s*net\s*equity)\b/i,
      /^nav(?:\s*\([^)]*\))?$/i,
    ],
    anti: /\b(?:per\s*share|ratio|%|pct|bps|drag|gross|net\s*exposure)\b/i,
  },
  {
    key: "htbShortMv",
    patterns: [
      /\b(?:htb|hard[\s-]*to[\s-]*borrow)\s*short\s*(?:market\s*value|mv|exposure|balance)\b/i,
      /\bhard[\s-]*to[\s-]*borrow\s*(?:positions?|mv)\b/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "longMarketValue",
    patterns: [
      /\b(?:total\s*)?long\s*(?:market\s*value|mv|positions?\s*mv|equity\s*mv)\b/i,
      /^long\s*(?:mv|exposure)(?:\s*\([^)]*\))?$/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "shortMarketValue",
    patterns: [
      /\b(?:total\s*)?short\s*(?:market\s*value|mv|positions?\s*mv|equity\s*mv)\b/i,
      /^short\s*(?:mv|exposure)(?:\s*\([^)]*\))?$/i,
    ],
    anti: /\b(?:htb|hard[\s-]*to[\s-]*borrow|rebate|credit|proceeds|beta|ratio|%|pct|rate|bps)\b/i,
  },
  {
    key: "grossMarketValue",
    patterns: [
      /\b(?:total\s*)?gross\s*(?:market\s*value|mv)\b/i,
      /\bgross\s*exposure\s*\(\s*(?:\$|€|£|usd|eur|gbp|mm|m|bn|k)[^)]*\)/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "netMarketValue",
    patterns: [
      /\b(?:total\s*)?net\s*(?:market\s*value|mv)\b/i,
      /\bnet\s*exposure\s*\(\s*(?:\$|€|£|usd|eur|gbp|mm|m|bn|k)[^)]*\)/i,
    ],
    anti: /\b(?:beta|ratio|%|pct|bps|rate)\b/i,
  },
  {
    key: "cashBalance",
    patterns: [
      /\b(?:free\s*|unencumbered\s*|prime\s*)?cash\s*(?:balance|collateral)\b/i,
      /^cash(?:\s*\([^)]*\))?$/i,
    ],
    anti: /\b(?:outflow|flow|short\s*credit|ratio|%|pct)\b/i,
  },
  {
    key: "marginDebit",
    patterns: [
      /\b(?:prime\s*)?margin\s*debit(?:\s*balance)?\b/i,
      /\bdebit\s*financing\s*balance\b/i,
      /\bmargin\s*loan\s*balance\b/i,
    ],
    anti: /\b(?:interest|rate|cost|%|pct|bps|ratio)\b/i,
  },
  {
    key: "shortCreditBalance",
    patterns: [
      /\bshort\s*(?:sale\s*)?(?:credit(?:\s*(?:balance|proceeds))?|proceeds(?:\s*balance)?)\b/i,
      /\bshort\s*cash\s*proceeds\b/i,
    ],
    anti: /\b(?:rebate|rate|income|%|pct|bps|ratio)\b/i,
  },
  {
    key: "regTInitialMargin",
    patterns: [
      /\breg(?:ulation)?\s*t\s*(?:initial\s*)?margin(?:\s*req(?:uirement)?)?\b/i,
      /\binitial\s*margin\s*(?:req(?:uirement)?\s*)?\(reg\s*t\)\b/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "marginRequirement",
    patterns: [
      /\b(?:total\s*|house\s*|portfolio\s*|tims\s*|maintenance\s*)?margin\s*req(?:uirement)?\b/i,
      /\bportfolio\s*margin\s*(?:req|charge)\b/i,
    ],
    anti: /\b(?:reg\s*t|initial|excess|surplus|deficit|utilization|%|pct|ratio|bps)\b/i,
  },
  {
    key: "excessMargin",
    patterns: [
      /\bexcess\s*(?:margin|margin\s*liquidity|equity)\b/i,
      /\bfree\s*margin\s*equity\b/i,
      /\bmargin\s*(?:surplus|cushion|headroom)\b/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "timsStressLoss",
    patterns: [
      /\btims\s*(?:stress\s*)?loss\b/i,
      /\bportfolio\s*margin\s*stress\s*loss\b/i,
      /\b(?:±|(?:\+\/\-))?15%\s*stress\s*loss\b/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "marginDebitInterest",
    patterns: [
      /\b(?:annual(?:ized)?\s*)?(?:margin\s*)?debit\s*interest(?:\s*(?:cost|expense))?\b/i,
      /\bmargin\s*financing\s*(?:cost|expense|interest)\b/i,
    ],
    anti: /\b(?:rate|%|pct|bps|ratio)\b/i,
  },
  {
    key: "shortRebateIncome",
    patterns: [
      /\b(?:annual(?:ized)?\s*)?short\s*(?:credit\s*)?rebate\s*(?:income|earned|credit)\b/i,
    ],
    anti: /\b(?:rate|%|pct|bps|ratio)\b/i,
  },
  {
    key: "htbBorrowCost",
    patterns: [
      /\b(?:annual(?:ized)?\s*)?(?:htb|hard[\s-]*to[\s-]*borrow|stock\s*loan|short\s*borrow)\s*(?:fee|cost|expense)(?:s)?\b/i,
    ],
    anti: /\b(?:rate|%|pct|bps|ratio)\b/i,
  },
  {
    key: "rehypothecatedCollateral",
    patterns: [
      /\brehypothecated\s*(?:collateral|securities|assets)\b/i,
      /\bcollateral\s*rehypothecated\b/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
];

function colIndexToLetter(idx: number): string {
  let n = idx;
  let s = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || "A";
}

function normalizeLabel(s: string): string {
  return s
    .replace(/[\u00A0\u2007\u202F]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

interface CellNumericParse {
  value: number;
  isPercent: boolean;
  isBps: boolean;
  hasExplicitScale: boolean;
  isZeroDash: boolean;
}

function getParsedCellVal(cell: XlsxCellModel | undefined): CellNumericParse | undefined {
  if (!cell) return undefined;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, isPercent: false, isBps: false, hasExplicitScale: false, isZeroDash: false };
  }
  if (typeof v === "string") {
    const trimmed = v.trim();
    if (!trimmed) return undefined;
    const parsed = parseFinancialNumber(trimmed, { allowYearLikeNumber: true });
    if (!parsed) return undefined;
    const val = Number(parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(val)) return undefined;
    const isBps = /\bbps\b|\bbasis\s*points?\b/i.test(trimmed);
    return {
      value: val,
      isPercent: Boolean(parsed.isPercent),
      isBps,
      hasExplicitScale: parsed.scaleMultiplier > 1n,
      isZeroDash: Boolean(parsed.isZeroDash),
    };
  }
  return undefined;
}

function cellHasError(cell: XlsxCellModel | undefined): string | undefined {
  if (!cell) return undefined;
  if (cell.staleCheckStatus === "STALE_CHECK_UNSUPPORTED") return "UNSUPPORTED";
  if (cell.staleCheckStatus === "EVAL_ERROR") return "EVAL_ERROR";
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "string" && /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!)$/i.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return undefined;
}

function isPercentFormat(numFmt?: string): boolean {
  if (!numFmt) return false;
  return /%/.test(numFmt.replace(/"[^"]*"/g, ""));
}

function normalizePctValue(
  rawVal: number,
  numFmt: string | undefined,
  label: string,
  key: FieldKey,
  parsedIsPercent = false,
): number {
  if (parsedIsPercent) return rawVal;
  if (isPercentFormat(numFmt)) return rawVal * 100;
  const labelSaysPct = /\(%|\bpct\b|\bpercent/i.test(label);
  // Gross Exposure / Rehypothecation can be 2.50 (= 250%) or 250 (= 250%)
  if (key === "grossExposurePct" || key === "rehypothecationRatioPct") {
    if (rawVal > 0 && rawVal <= 10 && !labelSaysPct) return rawVal * 100;
    return rawVal;
  }
  // Financing rates / Short rebate / HTB fee rate: 0.055 -> 5.50% (RT142-11: trust explicit (%) label on sub-25bps rates!)
  if (key === "debitFinancingRatePct" || key === "shortRebateRatePct" || key === "htbFeeRatePct") {
    if (Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 0.35 && !labelSaysPct) return rawVal * 100;
    return rawVal;
  }
  // Net / Beta-Adj / Margin Util / Excess Margin %
  if (Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 1.5 && !labelSaysPct) return rawVal * 100;
  return rawVal;
}

function normalizeBpsValue(
  rawVal: number,
  numFmt: string | undefined,
  label: string,
  parsedIsPercent = false,
  parsedIsBps = false,
): number {
  if (parsedIsBps) return rawVal;
  if (parsedIsPercent) return rawVal * 100;
  if (isPercentFormat(numFmt)) return rawVal * 10000;
  if (/\bbps\b|\bbasis\s*points?\b/i.test(label)) return rawVal;
  if (/\(%|\bpct\b|\bpercent/i.test(label)) return rawVal * 100;
  if (Math.abs(rawVal) > 0 && Math.abs(rawVal) < 1) return rawVal * 10000;
  return rawVal;
}

function detectCurrencyFromNumFmt(numFmt: string): string | undefined {
  const cleaned = numFmt.replace(/"[^"]*"/g, "");
  const bracketMatches = cleaned.matchAll(/\[\$([^-\]]+)/g);
  for (const bm of bracketMatches) {
    const sym = bm[1]!.trim().toUpperCase();
    if (/^[A-Z]{3}$/.test(sym) && new RegExp(`^${KNOWN_ISO_CCY_SRC}$`).test(sym)) return sym;
    if (sym === "€") return "EUR";
    if (sym === "£") return "GBP";
    if (sym === "¥") return "JPY";
    if (sym === "C$" || sym === "CA$") return "CAD";
    if (sym === "A$" || sym === "AU$") return "AUD";
    if (sym === "S$" || sym === "SG$") return "SGD";
    if (sym === "HK$") return "HKD";
    if (sym === "NZ$") return "NZD";
    if (sym === "MX$") return "MXN";
    if (sym === "CHF") return "CHF";
  }
  if (/€/.test(cleaned)) return "EUR";
  if (/£/.test(cleaned)) return "GBP";
  if (/\$/.test(cleaned)) return "USD";
  return undefined;
}

function detectCurrencyFromTextStrict(txt: string): string | undefined {
  const unitCtx = txt.match(
    new RegExp(
      `(?:\\(\\s*|\\bin\\s+|\\bcurrency[:\\s]+|\\bdenominated\\s+in\\s+)(${KNOWN_ISO_CCY_SRC})\\b|\\b(${KNOWN_ISO_CCY_SRC})\\s*(?:in\\s+)?(?:billions?|millions?|thousands?|bn|mm|mn|k|m|b)\\b`,
      "i",
    ),
  );
  const code = (unitCtx?.[1] ?? unitCtx?.[2])?.toUpperCase();
  if (code) return code;
  if (/€/.test(txt)) return "EUR";
  if (/£/.test(txt)) return "GBP";
  if (/C\$|CA\$/.test(txt)) return "CAD";
  if (/A\$|AU\$/.test(txt)) return "AUD";
  return undefined;
}

function detectCurrency(wb?: XlsxWorkbookModel, pdf?: PdfExtractionResult, override?: string): string {
  if (override && /^[A-Z]{3}$/.test(override.trim().toUpperCase())) return override.trim().toUpperCase();
  if (wb) {
    const orderedSheets = [...wb.sheets].sort((a, b) => {
      const aExp = EXPLICIT_PRIME_SHEET_RE.test(a.name) ? 1 : 0;
      const bExp = EXPLICIT_PRIME_SHEET_RE.test(b.name) ? 1 : 0;
      return bExp - aExp;
    });
    for (const sheet of orderedSheets) {
      for (const cell of sheet.cells.values()) {
        if (typeof cell.cachedValue === "string") {
          const fromTxt = detectCurrencyFromTextStrict(cell.cachedValue);
          if (fromTxt) return fromTxt;
        }
        if (cell.numFmt) {
          const fromFmt = detectCurrencyFromNumFmt(cell.numFmt);
          if (fromFmt) return fromFmt;
        }
      }
    }
  }
  if (pdf) {
    const chunks: string[] = [];
    for (const t of pdf.tables) {
      chunks.push(t.title, t.bannerText ?? "", ...t.headers);
      for (const r of t.rows) {
        chunks.push(r.label);
        for (const c of r.cells) chunks.push(c.rawText);
      }
    }
    for (const nc of pdf.narrativeClaims) chunks.push(nc.label, nc.contextSnippet, nc.rawText);
    const fromTxt = detectCurrencyFromTextStrict(chunks.join("\n"));
    if (fromTxt) return fromTxt;
  }
  return "USD";
}

function detectRowScaleMultiplier(label: string, sheetBannerScale: number): number {
  // RT142-04: Delegate to detectScaleBanner first AND support optional `in\s+` ("($ in thousands)")!
  const bannerFromLbl = Number(detectScaleBanner(label));
  if (Number.isFinite(bannerFromLbl) && bannerFromLbl > 1) return bannerFromLbl;
  const l = label.toLowerCase();
  if (/\(\s*(?:\$|€|£|usd|eur|gbp)?\s*(?:in\s+)?(?:bn|b|billions?)\s*\)/i.test(l)) return 1e9;
  if (/\(\s*(?:\$|€|£|usd|eur|gbp)?\s*(?:in\s+)?(?:mm|m|mn|millions?)\s*\)/i.test(l)) return 1e6;
  if (/\(\s*(?:\$|€|£|usd|eur|gbp)?\s*(?:in\s+)?(?:k|thousands?|'000)\s*\)/i.test(l)) return 1e3;
  return sheetBannerScale;
}

function matchFieldKey(label: string): FieldKey | undefined {
  const clean = normalizeLabel(label);
  if (!clean || clean.length > 110) return undefined;
  for (const spec of FIELD_PATTERNS) {
    if (spec.anti && spec.anti.test(clean)) continue;
    for (const re of spec.patterns) {
      if (re.test(clean)) return spec.key;
    }
  }
  return undefined;
}

function parsePeriodSortRank(header: string): number | undefined {
  const s = normalizeLabel(header);
  if (!s) return undefined;
  const q1 = s.match(/\bQ([1-4])[\s'\-]*(?:20)?(\d{2})\b/i) ?? s.match(/\b([1-4])Q[\s'\-]*(?:20)?(\d{2})\b/i);
  if (q1) return (2000 + Number(q1[2])) * 10 + Number(q1[1]);
  const fy = s.match(/\b(?:FY|CY|YE)[\s'\-]*(?:20)?(\d{2})(?:E|A|P)?\b/i);
  if (fy) return (2000 + Number(fy[1])) * 10 + 5;
  const yr = s.match(/\b(20\d{2}|199\d)\b/);
  if (yr) return Number(yr[1]) * 10 + 5;
  return undefined;
}

// RT142-05: Match Crossfoot's own exported "Total Multi-Prime Portfolio" row cleanly for idempotent re-auditing!
const BOOK_TOTAL_STOP_RE =
  /^(?:total(?:\s+(?:multi[\s-]*prime(?:\s+portfolio)?|portfolio|fund|books?|prime(?:\s*brokers?)?|exposure|margin|all))?|subtotal|grand\s*total|sum(?:\s+of\s+books)?|consolidated\s*total)(?:\s*\([^)]*\))?$/i;

function parseSheetFieldsAndBooks(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  books: PrimeBookRow[],
  isExplicitSheet: boolean,
  warnings: string[],
): void {
  const rawRowCount = sheet.rowCount || 200;
  const rawColCount = sheet.colCount || 20;
  const maxRow = Math.min(rawRowCount, 300);
  const maxCol = Math.min(rawColCount, 26);
  if (rawRowCount > 300 || rawColCount > 26) {
    warnings.push(
      `Sheet "${sheet.name}" (${rawRowCount}×${rawColCount}) exceeded scan bounds (300×26); rows/columns beyond 300×26 were not inspected.`,
    );
  }

  let bannerScale = 1;
  for (let r = 1; r <= Math.min(8, maxRow); r++) {
    for (let c = 1; c <= Math.min(8, maxCol); c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${r}`);
      if (typeof cell?.cachedValue === "string") {
        const sc = Number(detectScaleBanner(cell.cachedValue));
        if (Number.isFinite(sc) && sc > 1) {
          bannerScale = sc;
          break;
        }
      }
    }
    if (bannerScale > 1) break;
  }

  // Pass 1: Detect one or more Multi-Prime / Strategy Book schedules
  const bookRowSet = new Set<number>();
  type BookColsMap = Partial<
    Record<
      "name" | "primeBroker" | "longMv" | "shortMv" | "grossMv" | "netMv" | "marginReq" | "excessMargin" | "avgBorrowFeeBps",
      number
    >
  >;

  let rScan = 1;
  while (rScan <= maxRow) {
    const cand: BookColsMap = {};
    let hits = 0;
    let bookLabelCol: number | undefined;
    let pbLabelCol: number | undefined;
    for (let c = 1; c <= maxCol; c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${rScan}`);
      const txt = typeof cell?.cachedValue === "string" ? normalizeLabel(cell.cachedValue) : "";
      if (!txt || txt.length > 60) continue;
      // RT142-12: Two-pass disambiguation so "Prime Broker" before "Book" NEVER hijacks cand.name!
      if (bookLabelCol === undefined && /\b(?:book|strategy|sleeve|account|desk)\b/i.test(txt) && !/\bprime\s*broker\b/i.test(txt)) {
        bookLabelCol = c;
      } else if (pbLabelCol === undefined && /\b(?:prime\s*broker|counterparty|prime|pb|broker|dealer|custodian)\b/i.test(txt)) {
        pbLabelCol = c;
      } else if (cand.longMv === undefined && /\blong\s*(?:mv|market\s*value|exposure|balance)\b/i.test(txt) && !/(?:%|pct|ratio|beta)/i.test(txt)) {
        cand.longMv = c;
        hits++;
      } else if (cand.shortMv === undefined && /\bshort\s*(?:mv|market\s*value|exposure|balance)\b/i.test(txt) && !/(?:%|pct|ratio|beta|rebate)/i.test(txt)) {
        cand.shortMv = c;
        hits++;
      } else if (cand.grossMv === undefined && /\bgross\s*(?:mv|market\s*value|exposure)\b/i.test(txt) && !/(?:%|pct|ratio)/i.test(txt)) {
        cand.grossMv = c;
        hits++;
      } else if (cand.netMv === undefined && /\bnet\s*(?:mv|market\s*value|exposure)\b/i.test(txt) && !/(?:%|pct|ratio|beta)/i.test(txt)) {
        cand.netMv = c;
        hits++;
      } else if (cand.marginReq === undefined && /\b(?:margin\s*req(?:uirement)?|house\s*margin|tims\s*margin|req\s*margin)\b/i.test(txt) && !/(?:%|pct|ratio|util)/i.test(txt)) {
        cand.marginReq = c;
        hits++;
      } else if (cand.excessMargin === undefined && /\b(?:excess\s*margin|free\s*equity|margin\s*cushion)\b/i.test(txt) && !/(?:%|pct|ratio)/i.test(txt)) {
        cand.excessMargin = c;
        hits++;
      } else if (cand.avgBorrowFeeBps === undefined && /\b(?:borrow\s*fee|htb\s*fee|stock\s*loan\s*fee)\b/i.test(txt)) {
        cand.avgBorrowFeeBps = c;
        hits++;
      }
    }
    if (bookLabelCol !== undefined) {
      cand.name = bookLabelCol;
      if (pbLabelCol !== undefined) cand.primeBroker = pbLabelCol;
    } else if (pbLabelCol !== undefined) {
      cand.name = pbLabelCol;
    }
    if (cand.name !== undefined && hits >= 2 && (cand.longMv !== undefined || cand.shortMv !== undefined || cand.marginReq !== undefined)) {
      const hdrRow = rScan;
      bookRowSet.add(hdrRow);
      const colScale = (colIdx?: number): number => {
        if (colIdx === undefined) return bannerScale;
        const hCell = sheet.cells.get(`${colIndexToLetter(colIdx)}${hdrRow}`);
        const hTxt = typeof hCell?.cachedValue === "string" ? hCell.cachedValue : "";
        return detectRowScaleMultiplier(hTxt, bannerScale);
      };
      const lScale = colScale(cand.longMv);
      const sScale = colScale(cand.shortMv);
      const gScale = colScale(cand.grossMv);
      const nScale = colScale(cand.netMv);
      const mScale = colScale(cand.marginReq);
      const eScale = colScale(cand.excessMargin);

      let blankStreak = 0;
      let r = hdrRow + 1;
      for (; r <= maxRow; r++) {
        const nameCell = sheet.cells.get(`${colIndexToLetter(cand.name)}${r}`);
        const rawName = typeof nameCell?.cachedValue === "string" ? normalizeLabel(nameCell.cachedValue) : "";
        if (!rawName) {
          blankStreak++;
          if (blankStreak >= 2) break;
          continue;
        }
        blankStreak = 0;
        if (BOOK_TOTAL_STOP_RE.test(rawName)) {
          bookRowSet.add(r);
          break;
        }
        bookRowSet.add(r);

        const readMoneyCol = (colIdx: number | undefined, scale: number, absMag = false) => {
          if (colIdx === undefined) return { val: undefined, ref: undefined };
          const addr = `${colIndexToLetter(colIdx)}${r}`;
          const cell = sheet.cells.get(addr);
          const parsed = getParsedCellVal(cell);
          if (!parsed) return { val: undefined, ref: undefined };
          // RT142-06: Preserve explicit zero-dash ("—") as 0 on book money columns (e.g. long-only sleeve Short MV = "—")!
          if (parsed.isZeroDash) {
            return { val: 0, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
          }
          const scaled = parsed.hasExplicitScale ? parsed.value : parsed.value * scale;
          return {
            val: absMag ? Math.abs(scaled) : scaled,
            ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const },
          };
        };
        const readBpsCol = (colIdx: number | undefined) => {
          if (colIdx === undefined) return { val: undefined, ref: undefined };
          const addr = `${colIndexToLetter(colIdx)}${r}`;
          const cell = sheet.cells.get(addr);
          const parsed = getParsedCellVal(cell);
          if (!parsed || parsed.isZeroDash) return { val: undefined, ref: undefined };
          const hCell = sheet.cells.get(`${colIndexToLetter(colIdx)}${hdrRow}`);
          const hTxt = typeof hCell?.cachedValue === "string" ? hCell.cachedValue : "";
          const val = normalizeBpsValue(parsed.value, cell?.numFmt, hTxt, parsed.isPercent, parsed.isBps);
          return { val, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
        };

        const longMv = readMoneyCol(cand.longMv, lScale);
        const shortMv = readMoneyCol(cand.shortMv, sScale, true);
        const grossMv = readMoneyCol(cand.grossMv, gScale);
        const netMv = readMoneyCol(cand.netMv, nScale);
        const marginReq = readMoneyCol(cand.marginReq, mScale);
        const excessMargin = readMoneyCol(cand.excessMargin, eScale);
        const borrowBps = readBpsCol(cand.avgBorrowFeeBps);
        const pbCell = cand.primeBroker !== undefined ? sheet.cells.get(`${colIndexToLetter(cand.primeBroker)}${r}`) : undefined;
        const primeBroker = typeof pbCell?.cachedValue === "string" ? normalizeLabel(pbCell.cachedValue) : undefined;

        if (longMv.val !== undefined || shortMv.val !== undefined || grossMv.val !== undefined || marginReq.val !== undefined) {
          const refs: PrimeBookRow["refs"] = {};
          if (longMv.ref) refs.longMv = longMv.ref;
          if (shortMv.ref) refs.shortMv = shortMv.ref;
          if (grossMv.ref) refs.grossMv = grossMv.ref;
          if (netMv.ref) refs.netMv = netMv.ref;
          if (marginReq.ref) refs.marginReq = marginReq.ref;
          if (excessMargin.ref) refs.excessMargin = excessMargin.ref;
          if (borrowBps.ref) refs.avgBorrowFeeBps = borrowBps.ref;
          books.push({
            bookName: rawName,
            row: r,
            primeBroker,
            longMv: longMv.val,
            shortMv: shortMv.val,
            grossMv: grossMv.val,
            netMv: netMv.val,
            marginReq: marginReq.val,
            excessMargin: excessMargin.val,
            avgBorrowFeeBps: borrowBps.val,
            refs,
          });
        }
      }
      rScan = r + 1;
      continue;
    }
    rScan++;
  }

  // Latest-period column detection for multi-period Prime statements
  let preferredPeriodCol: number | undefined;
  let bestPeriodCount = 0;
  for (let r = 1; r <= Math.min(12, maxRow); r++) {
    if (bookRowSet.has(r)) continue;
    let pCount = 0;
    let maxRank = -1;
    let maxColIdx = -1;
    for (let c = 2; c <= Math.min(maxCol, 15); c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${r}`);
      const raw = cell?.cachedValue !== undefined ? String(cell.cachedValue) : "";
      const rank = parsePeriodSortRank(raw);
      if (rank !== undefined) {
        pCount++;
        if (rank > maxRank) {
          maxRank = rank;
          maxColIdx = c;
        }
      }
    }
    if (pCount >= 2 && pCount > bestPeriodCount && maxColIdx > 0) {
      bestPeriodCount = pCount;
      preferredPeriodCol = maxColIdx;
    }
  }

  // Pass 2: Key-value summary rows
  for (let r = 1; r <= maxRow; r++) {
    if (bookRowSet.has(r)) continue;
    for (let c = 1; c <= Math.min(maxCol - 1, 10); c++) {
      const labelCell = sheet.cells.get(`${colIndexToLetter(c)}${r}`);
      if (typeof labelCell?.cachedValue !== "string") continue;
      const label = normalizeLabel(labelCell.cachedValue);
      const key = matchFieldKey(label);
      if (!key) continue;

      let valCell: XlsxCellModel | undefined;
      let valAddr = "";
      let parsedVal: CellNumericParse | undefined;

      // RT142-06: In multi-period tables, treat explicit zero-dash ("—") in latest period as 0 — NEVER fall back to stale prior-period values!
      if (preferredPeriodCol !== undefined && preferredPeriodCol > c) {
        const pAddr = `${colIndexToLetter(preferredPeriodCol)}${r}`;
        const pCell = sheet.cells.get(pAddr);
        const pParsed = getParsedCellVal(pCell);
        if (pParsed) {
          valCell = pCell;
          valAddr = pAddr;
          parsedVal = pParsed.isZeroDash ? { ...pParsed, value: 0 } : pParsed;
        }
      }

      if (!valCell || !parsedVal) {
        let zeroDashFallback: { cell: XlsxCellModel; addr: string; parsed: CellNumericParse } | undefined;
        for (let dc = 1; dc <= 4 && c + dc <= maxCol; dc++) {
          const candAddr = `${colIndexToLetter(c + dc)}${r}`;
          const cand = sheet.cells.get(candAddr);
          const p = getParsedCellVal(cand);
          if (p && !p.isZeroDash) {
            valCell = cand;
            valAddr = candAddr;
            parsedVal = p;
            break;
          }
          if (p?.isZeroDash) {
            if (!zeroDashFallback && cand) zeroDashFallback = { cell: cand, addr: candAddr, parsed: { ...p, value: 0 } };
            continue;
          }
          if (typeof cand?.cachedValue === "string" && cand.cachedValue.trim().length > 1 && !/^[-—–n\/a]+$/i.test(cand.cachedValue.trim())) {
            if (!/^(?:\$|€|£|%|bps|x|\$m|\$b|\$bn|\$mm|usd|eur|gbp)$/i.test(cand.cachedValue.trim())) break;
          }
        }
        if ((!valCell || !parsedVal) && zeroDashFallback) {
          valCell = zeroDashFallback.cell;
          valAddr = zeroDashFallback.addr;
          parsedVal = zeroDashFallback.parsed;
        }
      }
      if (!parsedVal || !valCell) continue;

      if (MONETARY_FIELDS.has(key) && (isPercentFormat(valCell.numFmt) || parsedVal.isPercent || parsedVal.isBps)) continue;

      let finalVal = parsedVal.value;
      if (PCT_FIELDS.has(key)) {
        finalVal = normalizePctValue(parsedVal.value, valCell.numFmt, label, key, parsedVal.isPercent);
      } else if (BPS_FIELDS.has(key)) {
        finalVal = normalizeBpsValue(parsedVal.value, valCell.numFmt, label, parsedVal.isPercent, parsedVal.isBps);
      } else if (MULT_FIELDS.has(key)) {
        finalVal = parsedVal.value;
      } else if (MONETARY_FIELDS.has(key)) {
        const scale = parsedVal.hasExplicitScale ? 1 : detectRowScaleMultiplier(label, bannerScale);
        finalVal = parsedVal.value * scale;
        if (key === "shortMarketValue" || key === "htbShortMv" || key === "marginDebit") {
          finalVal = Math.abs(finalVal);
        }
      }

      const score = (isExplicitSheet ? 10 : 4) + (valCell.formula ? 2 : 0) + (c <= 2 ? 2 : 0);
      const existing = fields.get(key);
      if (!existing || score > existing.score) {
        fields.set(key, {
          value: finalVal,
          ref: { sheet: sheet.name, address: valAddr, label, sourceKind: "xlsx" },
          score,
        });
      }
    }
  }
}

function pdfCellMonetaryValue(
  cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number],
  rowLabel: string,
  tblScale: number,
): number {
  const raw = Number(cell.parsed.valueMicro) / 1_000_000;
  if (cell.parsed.scaleMultiplier > 1n) return raw;
  if (cell.appliedScale > 1n) return raw * Number(cell.appliedScale);
  if (cell.scaleSource === "none") return raw * detectRowScaleMultiplier(rowLabel, tblScale);
  return raw;
}

function parsePdfPrime(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  books: PrimeBookRow[],
): void {
  let docScale = 1;
  for (const tbl of pdf.tables) {
    const s = Math.max(Number(tbl.bannerScale) || 1, Number(detectScaleBanner(`${tbl.title} ${tbl.bannerText ?? ""}`)) || 1);
    if (s > docScale) docScale = s;
  }

  for (let ti = 0; ti < pdf.tables.length; ti++) {
    const tbl = pdf.tables[ti]!;
    const pageLabel = `Page ${tbl.page}`;
    // RT142-16: Prefer table's own explicit scale banner/title; fall back to docScale ONLY when table declares no scale!
    const ownTblScale = Math.max(Number(tbl.bannerScale) || 1, Number(detectScaleBanner(`${tbl.title} ${tbl.bannerText ?? ""}`)) || 1);
    const tblScale = ownTblScale > 1 ? ownTblScale : docScale;
    const hdrs = tbl.headers.map((h) => normalizeLabel(h));
    const allCellCols = tbl.rows.flatMap((r) => r.cells.map((c) => c.colIndex));
    const minCellCol = allCellCols.length > 0 ? Math.min(...allCellCols) : 0;
    const firstHdrIsLabel =
      hdrs.length > 0 && /\b(?:prime\s*broker|counterparty|book|strategy|account|metric|line\s*item)\b/i.test(hdrs[0]!);
    const hdrToCellOffset = firstHdrIsLabel && minCellCol === 0 ? -1 : 0;

    let lCol = -1;
    let sCol = -1;
    let gCol = -1;
    let nCol = -1;
    let mCol = -1;
    let eCol = -1;
    for (let hi = 0; hi < hdrs.length; hi++) {
      const h = hdrs[hi]!;
      const ci = hi + hdrToCellOffset;
      if (ci < 0) continue;
      if (lCol < 0 && /\blong\s*(?:mv|market\s*value|exposure)\b/i.test(h) && !/(?:%|pct|ratio)/i.test(h)) lCol = ci;
      else if (sCol < 0 && /\bshort\s*(?:mv|market\s*value|exposure)\b/i.test(h) && !/(?:%|pct|ratio|rebate)/i.test(h)) sCol = ci;
      else if (gCol < 0 && /\bgross\s*(?:mv|market\s*value|exposure)\b/i.test(h) && !/(?:%|pct|ratio)/i.test(h)) gCol = ci;
      else if (nCol < 0 && /\bnet\s*(?:mv|market\s*value|exposure)\b/i.test(h) && !/(?:%|pct|ratio|beta)/i.test(h)) nCol = ci;
      else if (mCol < 0 && /\b(?:margin\s*req(?:uirement)?|house\s*margin|tims\s*margin)\b/i.test(h) && !/(?:%|pct|ratio|util)/i.test(h)) mCol = ci;
      else if (eCol < 0 && /\b(?:excess\s*margin|free\s*equity)\b/i.test(h) && !/(?:%|pct|ratio)/i.test(h)) eCol = ci;
    }

    if ((lCol >= 0 || sCol >= 0) && (gCol >= 0 || mCol >= 0 || (lCol >= 0 && sCol >= 0))) {
      for (const r of tbl.rows) {
        const bName = normalizeLabel(r.label);
        if (!bName || r.isTotal || r.isSubtotal || BOOK_TOTAL_STOP_RE.test(bName)) continue;
        const byCol = new Map<number, (typeof r.cells)[number]>();
        for (const c of r.cells) byCol.set(c.colIndex, c);
        const readCol = (ci: number, absMag = false): number | undefined => {
          if (ci < 0) return undefined;
          const cell = byCol.get(ci);
          if (!cell) return undefined;
          if (cell.parsed.isZeroDash) return 0;
          const v = pdfCellMonetaryValue(cell, bName, tblScale);
          return Number.isFinite(v) ? (absMag ? Math.abs(v) : v) : undefined;
        };
        const longMv = readCol(lCol);
        const shortMv = readCol(sCol, true);
        const grossMv = readCol(gCol);
        const netMv = readCol(nCol);
        const marginReq = readCol(mCol);
        const excessMargin = readCol(eCol);
        if (longMv !== undefined || shortMv !== undefined || grossMv !== undefined || marginReq !== undefined) {
          const refBase: PrimeCellRef = { sheet: pageLabel, address: `${tbl.id}:R${r.rowIndex + 1}`, label: bName, sourceKind: "pdf" };
          books.push({
            bookName: bName,
            row: r.rowIndex + 1,
            longMv,
            shortMv,
            grossMv,
            netMv,
            marginReq,
            excessMargin,
            refs: {
              ...(longMv !== undefined ? { longMv: refBase } : {}),
              ...(shortMv !== undefined ? { shortMv: refBase } : {}),
              ...(grossMv !== undefined ? { grossMv: refBase } : {}),
              ...(netMv !== undefined ? { netMv: refBase } : {}),
              ...(marginReq !== undefined ? { marginReq: refBase } : {}),
              ...(excessMargin !== undefined ? { excessMargin: refBase } : {}),
            },
          });
        }
      }
      continue;
    }

    // Latest period column in multi-period PDF key-value tables
    let targetPdfCol: number | undefined;
    let bestPdfRank = -1;
    let periodHeaderCount = 0;
    for (let hi = 0; hi < hdrs.length; hi++) {
      const rank = parsePeriodSortRank(hdrs[hi]!);
      if (rank !== undefined) {
        periodHeaderCount++;
        const ci = hi + hdrToCellOffset;
        if (ci >= 0 && rank > bestPdfRank) {
          bestPdfRank = rank;
          targetPdfCol = ci;
        }
      }
    }
    if (periodHeaderCount < 2) targetPdfCol = undefined;

    for (const r of tbl.rows) {
      const lbl = normalizeLabel(r.label);
      const key = matchFieldKey(lbl);
      if (!key || r.cells.length === 0) continue;
      const cell =
        targetPdfCol !== undefined
          ? r.cells.find((c) => c.colIndex === targetPdfCol)
          : (r.cells.find((c) => !c.parsed.isZeroDash) ?? r.cells[0]);
      if (!cell) continue;
      const rawNum = cell.parsed.isZeroDash ? 0 : Number(cell.parsed.valueMicro) / 1_000_000;
      if (!Number.isFinite(rawNum)) continue;
      const rawIsBps = /\bbps\b|\bbasis\s*points?\b/i.test(cell.rawText);
      if (MONETARY_FIELDS.has(key) && (cell.parsed.isPercent || /%/.test(cell.rawText) || rawIsBps)) continue;

      let finalVal = rawNum;
      if (PCT_FIELDS.has(key)) {
        finalVal = normalizePctValue(rawNum, undefined, lbl, key, Boolean(cell.parsed.isPercent || /%/.test(cell.rawText)));
      } else if (BPS_FIELDS.has(key)) {
        finalVal = normalizeBpsValue(rawNum, undefined, `${lbl} ${cell.rawText}`, Boolean(cell.parsed.isPercent || /%/.test(cell.rawText)), rawIsBps);
      } else if (MONETARY_FIELDS.has(key)) {
        finalVal = pdfCellMonetaryValue(cell, lbl, tblScale);
        if (key === "shortMarketValue" || key === "htbShortMv" || key === "marginDebit") {
          finalVal = Math.abs(finalVal);
        }
      }

      const score = 7;
      const existing = fields.get(key);
      if (!existing || score > existing.score) {
        fields.set(key, {
          value: finalVal,
          ref: { sheet: pageLabel, address: `${tbl.id}:R${r.rowIndex + 1}`, label: lbl, sourceKind: "pdf" },
          score,
        });
      }
    }
  }

  for (const nc of pdf.narrativeClaims) {
    const lbl = normalizeLabel(nc.label || nc.contextSnippet);
    const key = matchFieldKey(lbl);
    if (!key || nc.parsed.isZeroDash) continue;
    const rawNum = Number(nc.parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(rawNum)) continue;
    const rawIsBps = /\bbps\b|\bbasis\s*points?\b/i.test(nc.rawText);
    if (MONETARY_FIELDS.has(key) && (nc.parsed.isPercent || /%/.test(nc.rawText) || rawIsBps)) continue;
    let finalVal = rawNum;
    if (PCT_FIELDS.has(key)) {
      finalVal = normalizePctValue(rawNum, undefined, lbl, key, Boolean(nc.parsed.isPercent || /%/.test(nc.rawText)));
    } else if (BPS_FIELDS.has(key)) {
      finalVal = normalizeBpsValue(rawNum, undefined, `${lbl} ${nc.rawText}`, Boolean(nc.parsed.isPercent || /%/.test(nc.rawText)), rawIsBps);
    } else if (MONETARY_FIELDS.has(key)) {
      finalVal = nc.parsed.scaleMultiplier > 1n ? rawNum : rawNum * detectRowScaleMultiplier(lbl, 1);
      if (key === "shortMarketValue" || key === "htbShortMv" || key === "marginDebit") {
        finalVal = Math.abs(finalVal);
      }
    }
    const score = 5;
    const existing = fields.get(key);
    if (!existing || score > existing.score) {
      fields.set(key, {
        value: finalVal,
        ref: { sheet: `Page ${nc.page}`, address: nc.id, label: lbl, sourceKind: "pdf" },
        score,
      });
    }
  }
}

export function formatPrimeMoney(value: number | undefined, currency = "USD"): string {
  if (value === undefined || !Number.isFinite(value)) return "—";
  const sign = value < 0 ? "-" : "";
  const abs = Math.abs(value);
  const sym = currency === "USD" ? "$" : currency === "EUR" ? "€" : currency === "GBP" ? "£" : `${currency} `;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function scoreToGrade(score: number): "A+" | "A" | "B+" | "B" | "C" | "D" | "F" {
  if (score >= 97) return "A+";
  if (score >= 90) return "A";
  if (score >= 83) return "B+";
  if (score >= 75) return "B";
  if (score >= 65) return "C";
  if (score >= 50) return "D";
  return "F";
}

export function runPrimeBrokerageMarginAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: PrimeBrokerageAuditOptions = {},
): PrimeBrokerageAuditReport {
  const safeOpt = (v: number | undefined, def: number, lo: number, hi: number): number =>
    v !== undefined && Number.isFinite(v) && v >= lo && v <= hi ? v : def;
  const maxGrossExposurePct = safeOpt(options.maxGrossExposurePct, 300, 50, 2000);
  const maxMarginUtilPct = safeOpt(options.maxMarginUtilPct, 75, 10, 100);
  const minExcessMarginPct = safeOpt(options.minExcessMarginPct, 20, 0, 95);
  const maxFinancingDragBps = safeOpt(options.maxFinancingDragBps, 250, 10, 5000);
  const maxSinglePrimePct = safeOpt(options.maxSinglePrimePct, 50, 10, 100);
  const maxRehypoPct = safeOpt(options.maxRehypoPct, 140, 50, 200);

  let sourceKind: "xlsx" | "pdf" | "none" = input.xlsxModel ? "xlsx" : input.pdfModel ? "pdf" : "none";
  let sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "No source";
  let currency = detectCurrency(input.xlsxModel, input.pdfModel, options.currency);
  const warnings: string[] = [];
  const checks: PrimeAuditCheck[] = [];
  const fields = new Map<FieldKey, ExtractedField>();
  const books: PrimeBookRow[] = [];

  if (input.xlsxModel) {
    const sheets = [...input.xlsxModel.sheets].sort((a, b) => {
      const aExp = EXPLICIT_PRIME_SHEET_RE.test(a.name) ? 1 : 0;
      const bExp = EXPLICIT_PRIME_SHEET_RE.test(b.name) ? 1 : 0;
      return bExp - aExp;
    });
    const explicitSheets = sheets.filter((s) => EXPLICIT_PRIME_SHEET_RE.test(s.name));
    const sheetsToScanErrors = explicitSheets.length > 0 ? explicitSheets : sheets;

    for (const s of sheets) {
      parseSheetFieldsAndBooks(s, fields, books, EXPLICIT_PRIME_SHEET_RE.test(s.name), warnings);
    }

    let errIdx = 0;
    for (const s of sheetsToScanErrors) {
      for (const [addr, cell] of s.cells.entries()) {
        const err = cellHasError(cell);
        if (err) {
          errIdx++;
          if (errIdx <= 20) {
            checks.push({
              id: `PRIME-ERR-${errIdx}`,
              kind: "PRIME_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency,
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. Margin liquidity & exposure tie-outs cannot rely on broken formulas.`,
              refs: [{ sheet: s.name, address: addr, label: err, sourceKind: "xlsx" }],
            });
          }
        }
      }
    }
    if (errIdx > 20) {
      warnings.push(`Formula Integrity Gate truncated after 20 errors (${errIdx} total broken cells detected).`);
    }
  }

  const countCoreAnchors = (): number => {
    let n = 0;
    for (const k of CORE_UNAMBIGUOUS_PRIME_ANCHORS) {
      if (fields.has(k)) n++;
    }
    return n;
  };
  let coreAnchorCount = countCoreAnchors();

  // Dual-pane PDF fallback when non-Prime XLSX is loaded alongside Prime PDF!
  if (input.pdfModel && (!input.xlsxModel || (coreAnchorCount < 2 && books.length === 0))) {
    if (input.xlsxModel) {
      fields.clear();
      books.length = 0;
      checks.length = 0;
    }
    parsePdfPrime(input.pdfModel, fields, books);
    coreAnchorCount = countCoreAnchors();
    if (coreAnchorCount >= 2 || books.length > 0) {
      sourceKind = "pdf";
      sourceName = input.pdfModel.fileName;
      currency = detectCurrency(undefined, input.pdfModel, options.currency);
    }
  }

  const getVal = (k: FieldKey): number | undefined => fields.get(k)?.value;
  const getRef = (k: FieldKey): PrimeCellRef | undefined => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): PrimeCellRef[] =>
    keys.map((k) => getRef(k)).filter((r): r is PrimeCellRef => r !== undefined);

  if (coreAnchorCount < 2 && !(books.length > 0 && coreAnchorCount >= 1) && books.length < 2) {
    warnings.push(
      "Insufficient Prime Brokerage / Hedge Fund Margin anchors detected (need >= 2 unambiguous anchors among Long/Short/Gross/Net MV, Reg T / Portfolio Margin, Excess Margin, HTB / Short Rebate, Rule 15c3-3 Rehypothecation, or a multi-prime book schedule).",
    );
    const hasErrors = checks.some((c) => c.status === "FAIL");
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: hasErrors ? "FAIL" : "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: checks.filter((c) => c.status === "FAIL").length,
      metrics: {
        currency,
        bookCount: 0,
        primeScore: 0,
        primeGrade: "F",
      },
      checks,
      books: [],
      warnings,
    };
  }

  const scaleBase = Math.max(
    Math.abs(getVal("grossMarketValue") ?? 0),
    Math.abs(getVal("longMarketValue") ?? 0),
    Math.abs(getVal("netAssetValue") ?? 0),
    Math.abs(getVal("marginRequirement") ?? 0),
    1,
  );
  const moneyTol =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : Math.max(1000, scaleBase * 0.001);
  const pctTol = 0.05;
  const bpsTol = 5;

  const addCheck = (chk: Omit<PrimeAuditCheck, "severity"> & { severity?: "GREEN" | "AMBER" | "RED" }) => {
    const severity: "GREEN" | "AMBER" | "RED" =
      chk.severity ?? (chk.status === "PASS" ? "GREEN" : chk.status === "WARNING" ? "AMBER" : "RED");
    checks.push({ ...chk, severity });
  };

  const nav = getVal("netAssetValue");
  const longMv = getVal("longMarketValue");
  const shortMv = getVal("shortMarketValue");
  const cashBalance = getVal("cashBalance");
  const marginDebit = getVal("marginDebit");
  const shortCreditBalance = getVal("shortCreditBalance");
  const grossMv = getVal("grossMarketValue");
  const netMv = getVal("netMarketValue");
  const grossExposurePct = getVal("grossExposurePct");
  const netExposurePct = getVal("netExposurePct");
  const longShortRatioX = getVal("longShortRatioX");
  const longBeta = getVal("longBeta");
  const shortBeta = getVal("shortBeta");
  const betaAdjustedNetPct = getVal("betaAdjustedNetPct");

  const regTInitialMargin = getVal("regTInitialMargin");
  const marginRequirement = getVal("marginRequirement");
  const excessMargin = getVal("excessMargin");
  const marginUtilizationPct = getVal("marginUtilizationPct");
  const excessMarginPct = getVal("excessMarginPct");
  const timsStressLoss = getVal("timsStressLoss");

  const debitFinancingRatePct = getVal("debitFinancingRatePct");
  const marginDebitInterest = getVal("marginDebitInterest");
  const shortRebateRatePct = getVal("shortRebateRatePct");
  const shortRebateIncome = getVal("shortRebateIncome");
  const htbShortMv = getVal("htbShortMv");
  const htbFeeRatePct = getVal("htbFeeRatePct");
  const htbBorrowCost = getVal("htbBorrowCost");
  const netFinancingDragBps = getVal("netFinancingDragBps");
  const rehypothecatedCollateral = getVal("rehypothecatedCollateral");
  const rehypothecationRatioPct = getVal("rehypothecationRatioPct");

  const primarySheet =
    getRef("netAssetValue")?.sheet ??
    getRef("grossMarketValue")?.sheet ??
    getRef("marginRequirement")?.sheet ??
    books[0]?.refs?.longMv?.sheet ??
    "Prime";

  // ── 1. NAV, EQUITY BRIDGE & GROSS / NET / BETA EXPOSURE ──
  if (nav !== undefined && nav <= 0) {
    addCheck({
      id: "PRIME-NAV-NONPOS",
      kind: "PRIME_EXPOSURE_NAV",
      sheetName: getRef("netAssetValue")?.sheet ?? primarySheet,
      category: "Portfolio NAV & Exposure",
      title: "Fund Net Asset Value (NAV / Net Equity) Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: nav,
      variance: nav,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `CRITICAL: Net Asset Value is ${formatPrimeMoney(nav, currency)} (<= 0) — insolvent / wiped-out prime account.`,
      refs: collectRefs("netAssetValue"),
    });
  }
  if (longMv !== undefined && longMv < 0) {
    addCheck({
      id: "PRIME-LONG-NEG",
      kind: "PRIME_EXPOSURE_NAV",
      sheetName: getRef("longMarketValue")?.sheet ?? primarySheet,
      category: "Portfolio NAV & Exposure",
      title: "Long Market Value Cannot Be Negative",
      expectedValue: 0,
      actualValue: longMv,
      variance: longMv,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Long Market Value is negative (${formatPrimeMoney(longMv, currency)}).`,
      refs: collectRefs("longMarketValue"),
    });
  }
  if (marginRequirement !== undefined && marginRequirement < 0) {
    addCheck({
      id: "PRIME-MREQ-NEG",
      kind: "PRIME_MARGIN_REQ",
      sheetName: getRef("marginRequirement")?.sheet ?? primarySheet,
      category: "Reg T / Portfolio Margin",
      title: "Margin Requirement Cannot Be Negative",
      expectedValue: 0,
      actualValue: marginRequirement,
      variance: marginRequirement,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Margin Requirement is negative (${formatPrimeMoney(marginRequirement, currency)}).`,
      refs: collectRefs("marginRequirement"),
    });
  }

  // 1a. NAV / Net Account Equity Bridge: Long MV - Short MV + Cash - Margin Debit + Short Credit Proceeds = NAV
  // Only fire when full financing balance sheet is disclosed (avoids false break when only Margin Debit is reported without Cash/Short Credit!)
  const hasCompleteFinancingBridge =
    cashBalance !== undefined && (shortCreditBalance !== undefined || shortMv === 0 || marginDebit === undefined);
  if (nav !== undefined && longMv !== undefined && shortMv !== undefined && hasCompleteFinancingBridge) {
    const expectedNav = longMv - shortMv + (cashBalance ?? 0) - (marginDebit ?? 0) + (shortCreditBalance ?? 0);
    const variance = nav - expectedNav;
    const pass = Math.abs(variance) <= moneyTol;
    addCheck({
      id: "PRIME-NAV-BRIDGE",
      kind: "PRIME_EXPOSURE_NAV",
      sheetName: getRef("netAssetValue")?.sheet ?? primarySheet,
      category: "Portfolio NAV & Exposure",
      title: "Net Equity (NAV) Account Bridge (Long − Short + Cash − Debit + Short Credit)",
      expectedValue: expectedNav,
      actualValue: nav,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Long (${formatPrimeMoney(longMv, currency)}) − Short (${formatPrimeMoney(shortMv, currency)}) + Cash (${formatPrimeMoney(cashBalance ?? 0, currency)}) − Margin Debit (${formatPrimeMoney(marginDebit ?? 0, currency)}) + Short Credit (${formatPrimeMoney(shortCreditBalance ?? 0, currency)}) = ${formatPrimeMoney(expectedNav, currency)} vs Reported NAV ${formatPrimeMoney(nav, currency)}.`,
      refs: collectRefs("longMarketValue", "shortMarketValue", "cashBalance", "marginDebit", "shortCreditBalance", "netAssetValue"),
    });
  }

  // 1b. Gross Market Value (GMV) & Net Market Value (NMV) Proofs
  const computedGrossMv = longMv !== undefined && shortMv !== undefined ? longMv + shortMv : undefined;
  const effectiveGrossMv = grossMv ?? computedGrossMv;
  if (computedGrossMv !== undefined && grossMv !== undefined) {
    const variance = grossMv - computedGrossMv;
    const pass = Math.abs(variance) <= moneyTol;
    addCheck({
      id: "PRIME-GMV-PROOF",
      kind: "PRIME_EXPOSURE_NAV",
      sheetName: getRef("grossMarketValue")?.sheet ?? primarySheet,
      category: "Portfolio NAV & Exposure",
      title: "Gross Market Value Proof (Long MV + |Short MV|)",
      expectedValue: computedGrossMv,
      actualValue: grossMv,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Long (${formatPrimeMoney(longMv, currency)}) + |Short| (${formatPrimeMoney(shortMv, currency)}) = ${formatPrimeMoney(computedGrossMv, currency)} vs Reported GMV ${formatPrimeMoney(grossMv, currency)}.`,
      refs: collectRefs("longMarketValue", "shortMarketValue", "grossMarketValue"),
    });
  }

  const computedNetMv = longMv !== undefined && shortMv !== undefined ? longMv - shortMv : undefined;
  const effectiveNetMv = netMv ?? computedNetMv;
  if (computedNetMv !== undefined && netMv !== undefined) {
    const variance = netMv - computedNetMv;
    const pass = Math.abs(variance) <= moneyTol;
    addCheck({
      id: "PRIME-NMV-PROOF",
      kind: "PRIME_EXPOSURE_NAV",
      sheetName: getRef("netMarketValue")?.sheet ?? primarySheet,
      category: "Portfolio NAV & Exposure",
      title: "Net Market Value Proof (Long MV − |Short MV|)",
      expectedValue: computedNetMv,
      actualValue: netMv,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Long (${formatPrimeMoney(longMv, currency)}) − |Short| (${formatPrimeMoney(shortMv, currency)}) = ${formatPrimeMoney(computedNetMv, currency)} vs Reported NMV ${formatPrimeMoney(netMv, currency)}.`,
      refs: collectRefs("longMarketValue", "shortMarketValue", "netMarketValue"),
    });
  }

  // 1c. Gross Exposure %, Net Exposure %, Long/Short Ratio & Beta-Adjusted Net Exposure
  const computedGrossExpPct =
    effectiveGrossMv !== undefined && nav !== undefined && nav > 0 ? (effectiveGrossMv / nav) * 100 : undefined;
  if (computedGrossExpPct !== undefined && grossExposurePct !== undefined) {
    const variance = grossExposurePct - computedGrossExpPct;
    const pass = Math.abs(variance) <= Math.max(pctTol, 0.25);
    addCheck({
      id: "PRIME-GROSS-EXP-PROOF",
      kind: "PRIME_EXPOSURE_NAV",
      sheetName: getRef("grossExposurePct")?.sheet ?? primarySheet,
      category: "Portfolio NAV & Exposure",
      title: "Gross Exposure (%) Proof (GMV / NAV)",
      expectedValue: computedGrossExpPct,
      actualValue: grossExposurePct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed Gross Exposure = ${computedGrossExpPct.toFixed(2)}% vs Reported ${grossExposurePct.toFixed(2)}%.`,
      refs: collectRefs("grossMarketValue", "netAssetValue", "grossExposurePct"),
    });
  }
  const navInsolvent = nav !== undefined && nav <= 0;
  const effectiveGrossExpPct = computedGrossExpPct ?? grossExposurePct;
  if (effectiveGrossExpPct !== undefined) {
    const failCap = maxGrossExposurePct * 1.5;
    // RT142-02: Insolvent / negative-NAV or negative Gross Exposure % MUST NEVER produce a false PASS!
    const isFail = navInsolvent || effectiveGrossExpPct < 0 || effectiveGrossExpPct > failCap;
    const isWarn = !isFail && effectiveGrossExpPct > maxGrossExposurePct;
    addCheck({
      id: "PRIME-GROSS-EXP-CAP",
      kind: "PRIME_EXPOSURE_NAV",
      sheetName: getRef("grossExposurePct")?.sheet ?? primarySheet,
      category: "Portfolio NAV & Exposure",
      title: `Gross Leverage / Exposure Risk Gate (<= ${maxGrossExposurePct.toFixed(0)}%)`,
      expectedValue: maxGrossExposurePct,
      actualValue: effectiveGrossExpPct,
      variance: effectiveGrossExpPct - maxGrossExposurePct,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: navInsolvent || effectiveGrossExpPct < 0
        ? `CRITICAL BREACH: Gross Exposure (${effectiveGrossExpPct.toFixed(1)}%) is invalid/unbounded under non-positive NAV (${formatPrimeMoney(nav, currency)}).`
        : isFail
          ? `BREACH: Gross Exposure ${effectiveGrossExpPct.toFixed(1)}% exceeds severe leverage limit ${failCap.toFixed(0)}%.`
          : isWarn
            ? `WATCH: Gross Exposure ${effectiveGrossExpPct.toFixed(1)}% exceeds soft limit ${maxGrossExposurePct.toFixed(0)}%.`
            : `PASS: Gross Exposure ${effectiveGrossExpPct.toFixed(1)}% is within ${maxGrossExposurePct.toFixed(0)}% risk limit.`,
      refs: collectRefs("grossExposurePct", "grossMarketValue", "netAssetValue"),
    });
  }

  const computedNetExpPct =
    effectiveNetMv !== undefined && nav !== undefined && nav > 0 ? (effectiveNetMv / nav) * 100 : undefined;
  if (computedNetExpPct !== undefined && netExposurePct !== undefined) {
    const variance = netExposurePct - computedNetExpPct;
    const pass = Math.abs(variance) <= Math.max(pctTol, 0.25);
    addCheck({
      id: "PRIME-NET-EXP-PROOF",
      kind: "PRIME_EXPOSURE_NAV",
      sheetName: getRef("netExposurePct")?.sheet ?? primarySheet,
      category: "Portfolio NAV & Exposure",
      title: "Net Exposure (%) Proof (NMV / NAV)",
      expectedValue: computedNetExpPct,
      actualValue: netExposurePct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed Net Exposure = ${computedNetExpPct.toFixed(2)}% vs Reported ${netExposurePct.toFixed(2)}%.`,
      refs: collectRefs("netMarketValue", "netAssetValue", "netExposurePct"),
    });
  }

  const computedLsRatio = longMv !== undefined && shortMv !== undefined && shortMv > 0 ? longMv / shortMv : undefined;
  if (computedLsRatio !== undefined && longShortRatioX !== undefined) {
    const variance = longShortRatioX - computedLsRatio;
    const pass = Math.abs(variance) <= 0.02;
    addCheck({
      id: "PRIME-LS-RATIO",
      kind: "PRIME_EXPOSURE_NAV",
      sheetName: getRef("longShortRatioX")?.sheet ?? primarySheet,
      category: "Portfolio NAV & Exposure",
      title: "Long / Short Ratio Proof (Long MV / |Short MV|)",
      expectedValue: computedLsRatio,
      actualValue: longShortRatioX,
      variance,
      unit: "MULT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed L/S Ratio = ${computedLsRatio.toFixed(2)}x vs Reported ${longShortRatioX.toFixed(2)}x.`,
      refs: collectRefs("longMarketValue", "shortMarketValue", "longShortRatioX"),
    });
  }

  const computedBetaAdjNetPct =
    longMv !== undefined && shortMv !== undefined && longBeta !== undefined && shortBeta !== undefined && nav !== undefined && nav > 0
      ? ((longMv * longBeta - shortMv * shortBeta) / nav) * 100
      : undefined;
  if (computedBetaAdjNetPct !== undefined && betaAdjustedNetPct !== undefined) {
    const variance = betaAdjustedNetPct - computedBetaAdjNetPct;
    const pass = Math.abs(variance) <= Math.max(pctTol, 0.25);
    addCheck({
      id: "PRIME-BETA-ADJ-NET",
      kind: "PRIME_EXPOSURE_NAV",
      sheetName: getRef("betaAdjustedNetPct")?.sheet ?? primarySheet,
      category: "Portfolio NAV & Exposure",
      title: "Beta-Adjusted Net Exposure Proof ((Long×βL − Short×βS) / NAV)",
      expectedValue: computedBetaAdjNetPct,
      actualValue: betaAdjustedNetPct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed Beta-Adjusted Net = ${computedBetaAdjNetPct.toFixed(2)}% vs Reported ${betaAdjustedNetPct.toFixed(2)}%.`,
      refs: collectRefs("longMarketValue", "shortMarketValue", "longBeta", "shortBeta", "netAssetValue", "betaAdjustedNetPct"),
    });
  }

  // ── 2. REG T / PORTFOLIO MARGIN (TIMS) & EXCESS LIQUIDITY GATE ──
  const computedRegT = effectiveGrossMv !== undefined ? effectiveGrossMv * 0.5 : undefined;
  if (computedRegT !== undefined && regTInitialMargin !== undefined) {
    const variance = regTInitialMargin - computedRegT;
    const pass = Math.abs(variance) <= moneyTol;
    addCheck({
      id: "PRIME-REGT-PROOF",
      kind: "PRIME_MARGIN_REQ",
      sheetName: getRef("regTInitialMargin")?.sheet ?? primarySheet,
      category: "Reg T / Portfolio Margin",
      title: "Reg T 50% Initial Margin Proof (50% × Gross Market Value)",
      expectedValue: computedRegT,
      actualValue: regTInitialMargin,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `50% × GMV (${formatPrimeMoney(effectiveGrossMv, currency)}) = ${formatPrimeMoney(computedRegT, currency)} vs Reported Reg T ${formatPrimeMoney(regTInitialMargin, currency)}.`,
      refs: collectRefs("grossMarketValue", "regTInitialMargin"),
    });
  }

  // RT142-17: Separate House/Maintenance Margin Call from Reg T 50% Initial Margin restriction!
  const effectiveMarginReq = marginRequirement ?? regTInitialMargin;
  const isRegTOnlyMargin = marginRequirement === undefined && regTInitialMargin !== undefined;
  const computedExcessMargin =
    nav !== undefined && effectiveMarginReq !== undefined ? nav - effectiveMarginReq : undefined;
  if (computedExcessMargin !== undefined && excessMargin !== undefined) {
    const variance = excessMargin - computedExcessMargin;
    const pass = Math.abs(variance) <= moneyTol;
    addCheck({
      id: "PRIME-EXCESS-MARGIN-PROOF",
      kind: "PRIME_MARGIN_REQ",
      sheetName: getRef("excessMargin")?.sheet ?? primarySheet,
      category: "Reg T / Portfolio Margin",
      title: "Excess Margin / Free Equity Bridge (NAV − Margin Requirement)",
      expectedValue: computedExcessMargin,
      actualValue: excessMargin,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `NAV (${formatPrimeMoney(nav, currency)}) − Margin Req (${formatPrimeMoney(effectiveMarginReq, currency)}) = ${formatPrimeMoney(computedExcessMargin, currency)} vs Reported Excess Margin ${formatPrimeMoney(excessMargin, currency)}.`,
      refs: collectRefs("netAssetValue", "marginRequirement", "excessMargin"),
    });
  }

  const effectiveExcessMargin = computedExcessMargin ?? excessMargin;
  if (effectiveExcessMargin !== undefined) {
    const isDeficit = effectiveExcessMargin < -moneyTol;
    const status: "PASS" | "WARNING" | "FAIL" = !isDeficit
      ? "PASS"
      : isRegTOnlyMargin && !navInsolvent
        ? "WARNING"
        : "FAIL";
    addCheck({
      id: "PRIME-MARGIN-CALL-GATE",
      kind: "PRIME_MARGIN_REQ",
      sheetName: getRef("excessMargin")?.sheet ?? getRef("marginRequirement")?.sheet ?? primarySheet,
      category: "Reg T / Portfolio Margin",
      title: isRegTOnlyMargin
        ? "Reg T Initial Margin Restriction Gate (NAV >= Reg T Initial Margin)"
        : "Active Margin Call / Deficit Gate (Excess Margin >= 0)",
      expectedValue: 0,
      actualValue: effectiveExcessMargin,
      variance: effectiveExcessMargin,
      unit: "MONEY",
      currency,
      status,
      detail: !isDeficit
        ? `PASS: Positive Excess Margin cushion of ${formatPrimeMoney(effectiveExcessMargin, currency)}.`
        : isRegTOnlyMargin && !navInsolvent
          ? `WATCH: NAV is below Reg T 50% Initial Margin by ${formatPrimeMoney(Math.abs(effectiveExcessMargin), currency)} (new opening buys restricted; house/TIMS maintenance margin not disclosed).`
          : `CRITICAL MARGIN CALL: Excess Margin is NEGATIVE (${formatPrimeMoney(effectiveExcessMargin, currency)}) — immediate collateral call / forced liquidation risk!`,
      refs: collectRefs("netAssetValue", isRegTOnlyMargin ? "regTInitialMargin" : "marginRequirement", "excessMargin"),
    });
  }

  const computedMarginUtilPct =
    effectiveMarginReq !== undefined && nav !== undefined && nav > 0 ? (effectiveMarginReq / nav) * 100 : undefined;
  if (computedMarginUtilPct !== undefined && marginUtilizationPct !== undefined) {
    const variance = marginUtilizationPct - computedMarginUtilPct;
    const pass = Math.abs(variance) <= Math.max(pctTol, 0.15);
    addCheck({
      id: "PRIME-MARGIN-UTIL-PROOF",
      kind: "PRIME_MARGIN_REQ",
      sheetName: getRef("marginUtilizationPct")?.sheet ?? primarySheet,
      category: "Reg T / Portfolio Margin",
      title: "Margin Utilization (%) Proof (Margin Requirement / NAV)",
      expectedValue: computedMarginUtilPct,
      actualValue: marginUtilizationPct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed Margin Utilization = ${computedMarginUtilPct.toFixed(2)}% vs Reported ${marginUtilizationPct.toFixed(2)}%.`,
      refs: collectRefs("marginRequirement", "netAssetValue", "marginUtilizationPct"),
    });
  }
  const effectiveMarginUtilPct = computedMarginUtilPct ?? marginUtilizationPct;
  if (effectiveMarginUtilPct !== undefined) {
    // RT142-02: Insolvent / negative-NAV or negative utilization MUST FAIL!
    const isBreach = navInsolvent || effectiveMarginUtilPct < 0 || effectiveMarginUtilPct > 100 + 1e-6;
    const isWarn = !isBreach && effectiveMarginUtilPct > maxMarginUtilPct;
    addCheck({
      id: "PRIME-MARGIN-UTIL-CAP",
      kind: "PRIME_MARGIN_REQ",
      sheetName: getRef("marginUtilizationPct")?.sheet ?? primarySheet,
      category: "Reg T / Portfolio Margin",
      title: `Margin Utilization Risk Gate (<= ${maxMarginUtilPct.toFixed(1)}%, CRITICAL > 100%)`,
      expectedValue: maxMarginUtilPct,
      actualValue: effectiveMarginUtilPct,
      variance: effectiveMarginUtilPct - maxMarginUtilPct,
      unit: "PCT",
      currency,
      status: isBreach ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: navInsolvent || effectiveMarginUtilPct < 0
        ? `CRITICAL BREACH: Margin Utilization (${effectiveMarginUtilPct.toFixed(2)}%) is invalid under non-positive NAV (${formatPrimeMoney(nav, currency)}).`
        : isBreach
          ? `CRITICAL BREACH: Margin Utilization ${effectiveMarginUtilPct.toFixed(2)}% exceeds 100% — active margin call!`
          : isWarn
            ? `WATCH: Margin Utilization ${effectiveMarginUtilPct.toFixed(2)}% exceeds ${maxMarginUtilPct.toFixed(1)}% internal warning threshold.`
            : `PASS: Margin Utilization ${effectiveMarginUtilPct.toFixed(2)}% is comfortably below ${maxMarginUtilPct.toFixed(1)}%.`,
      refs: collectRefs("marginUtilizationPct", "marginRequirement", "netAssetValue"),
    });
  }

  const computedExcessMarginPct =
    effectiveExcessMargin !== undefined && nav !== undefined && nav > 0 ? (effectiveExcessMargin / nav) * 100 : undefined;
  if (computedExcessMarginPct !== undefined && excessMarginPct !== undefined) {
    const variance = excessMarginPct - computedExcessMarginPct;
    const pass = Math.abs(variance) <= Math.max(pctTol, 0.15);
    addCheck({
      id: "PRIME-EXCESS-PCT-PROOF",
      kind: "PRIME_MARGIN_REQ",
      sheetName: getRef("excessMarginPct")?.sheet ?? primarySheet,
      category: "Reg T / Portfolio Margin",
      title: "Excess Liquidity Buffer (%) Proof (Excess Margin / NAV)",
      expectedValue: computedExcessMarginPct,
      actualValue: excessMarginPct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed Excess Liquidity = ${computedExcessMarginPct.toFixed(2)}% vs Reported ${excessMarginPct.toFixed(2)}%.`,
      refs: collectRefs("excessMargin", "netAssetValue", "excessMarginPct"),
    });
  }
  const effectiveExcessMarginPct = computedExcessMarginPct ?? excessMarginPct;
  if (effectiveExcessMarginPct !== undefined) {
    // RT142-02: Insolvent / negative-NAV MUST FAIL!
    const isFail = navInsolvent || effectiveExcessMarginPct < 0;
    const isWarn = !isFail && effectiveExcessMarginPct < minExcessMarginPct;
    addCheck({
      id: "PRIME-EXCESS-BUFFER-FLOOR",
      kind: "PRIME_MARGIN_REQ",
      sheetName: getRef("excessMarginPct")?.sheet ?? primarySheet,
      category: "Reg T / Portfolio Margin",
      title: `Excess Margin Liquidity Buffer Floor (>= ${minExcessMarginPct.toFixed(1)}%)`,
      expectedValue: minExcessMarginPct,
      actualValue: effectiveExcessMarginPct,
      variance: effectiveExcessMarginPct - minExcessMarginPct,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: navInsolvent
        ? `CRITICAL BREACH: Excess Liquidity Buffer is invalid under non-positive NAV (${formatPrimeMoney(nav, currency)}).`
        : isFail
          ? `BREACH: Excess Liquidity Buffer is negative (${effectiveExcessMarginPct.toFixed(2)}%).`
          : isWarn
            ? `WATCH: Excess Liquidity Buffer (${effectiveExcessMarginPct.toFixed(2)}%) is below ${minExcessMarginPct.toFixed(1)}% target cushion.`
            : `PASS: Excess Liquidity Buffer (${effectiveExcessMarginPct.toFixed(2)}%) clears ${minExcessMarginPct.toFixed(1)}% floor.`,
      refs: collectRefs("excessMarginPct", "excessMargin", "netAssetValue"),
    });
  }

  // TIMS Stress Loss Coverage Gate + RT142-13 TIMS Solvency Gate (Net Equity > TIMS Stress Loss even if marginRequirement absent!)
  if (timsStressLoss !== undefined && effectiveMarginReq !== undefined) {
    const absStress = Math.abs(timsStressLoss);
    const isUnderMargined = effectiveMarginReq + moneyTol < absStress;
    addCheck({
      id: "PRIME-TIMS-STRESS-COV",
      kind: "PRIME_MARGIN_REQ",
      sheetName: getRef("timsStressLoss")?.sheet ?? primarySheet,
      category: "Reg T / Portfolio Margin",
      title: "Portfolio Margin (TIMS) Stress Loss Coverage Gate (Margin Req >= TIMS Loss)",
      expectedValue: absStress,
      actualValue: effectiveMarginReq,
      variance: effectiveMarginReq - absStress,
      unit: "MONEY",
      currency,
      status: isUnderMargined ? "FAIL" : "PASS",
      detail: isUnderMargined
        ? `BREACH: Margin Requirement (${formatPrimeMoney(effectiveMarginReq, currency)}) is below TIMS stress loss (${formatPrimeMoney(absStress, currency)})!`
        : `PASS: Margin Requirement (${formatPrimeMoney(effectiveMarginReq, currency)}) covers TIMS stress loss (${formatPrimeMoney(absStress, currency)}).`,
      refs: collectRefs("timsStressLoss", "marginRequirement"),
    });
  }
  if (timsStressLoss !== undefined && nav !== undefined) {
    const absStress = Math.abs(timsStressLoss);
    const isWipeout = nav <= absStress;
    addCheck({
      id: "PRIME-TIMS-SOLVENCY",
      kind: "PRIME_MARGIN_REQ",
      sheetName: getRef("timsStressLoss")?.sheet ?? primarySheet,
      category: "Reg T / Portfolio Margin",
      title: "TIMS Stress Solvency Gate (Net Equity > TIMS Stress Loss)",
      expectedValue: absStress,
      actualValue: nav,
      variance: nav - absStress,
      unit: "MONEY",
      currency,
      status: isWipeout ? "FAIL" : "PASS",
      detail: isWipeout
        ? `CRITICAL SOLVENCY BREACH: TIMS Stress Loss (${formatPrimeMoney(absStress, currency)}) equals or exceeds Fund Net Equity (${formatPrimeMoney(nav, currency)})!`
        : `PASS: Fund Net Equity (${formatPrimeMoney(nav, currency)}) absorbs TIMS Stress Loss (${formatPrimeMoney(absStress, currency)}) with ${formatPrimeMoney(nav - absStress, currency)} post-shock equity.`,
      refs: collectRefs("timsStressLoss", "netAssetValue"),
    });
  }

  // ── 3. PRIME FINANCING, SHORT REBATE, HTB STOCK LOAN & RULE 15c3-3 REHYPOTHECATION ──
  const computedDebitInt =
    marginDebit !== undefined && debitFinancingRatePct !== undefined ? marginDebit * (debitFinancingRatePct / 100) : undefined;
  if (computedDebitInt !== undefined && marginDebitInterest !== undefined) {
    const variance = Math.abs(marginDebitInterest) - computedDebitInt;
    const pass = Math.abs(variance) <= Math.max(moneyTol * 0.25, Math.abs(computedDebitInt) * 0.005, 500);
    addCheck({
      id: "PRIME-DEBIT-INT-PROOF",
      kind: "PRIME_FINANCING_HTB",
      sheetName: getRef("marginDebitInterest")?.sheet ?? primarySheet,
      category: "Financing, HTB & Rehypothecation",
      title: "Annualized Margin Debit Interest Proof (Debit Balance × Financing Rate)",
      expectedValue: computedDebitInt,
      actualValue: Math.abs(marginDebitInterest),
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Margin Debit (${formatPrimeMoney(marginDebit, currency)}) × ${debitFinancingRatePct!.toFixed(2)}% = ${formatPrimeMoney(computedDebitInt, currency)} vs Reported ${formatPrimeMoney(Math.abs(marginDebitInterest), currency)}.`,
      refs: collectRefs("marginDebit", "debitFinancingRatePct", "marginDebitInterest"),
    });
  }

  const rebateBase = shortCreditBalance ?? shortMv;
  const computedRebateInc =
    rebateBase !== undefined && shortRebateRatePct !== undefined ? rebateBase * (shortRebateRatePct / 100) : undefined;
  if (computedRebateInc !== undefined && shortRebateIncome !== undefined) {
    const variance = shortRebateIncome - computedRebateInc;
    const pass = Math.abs(variance) <= Math.max(moneyTol * 0.25, Math.abs(computedRebateInc) * 0.005, 500);
    addCheck({
      id: "PRIME-SHORT-REBATE-PROOF",
      kind: "PRIME_FINANCING_HTB",
      sheetName: getRef("shortRebateIncome")?.sheet ?? primarySheet,
      category: "Financing, HTB & Rehypothecation",
      title: "Annualized Short Credit Rebate Proof (Short Proceeds × Rebate Rate)",
      expectedValue: computedRebateInc,
      actualValue: shortRebateIncome,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Short Proceeds (${formatPrimeMoney(rebateBase, currency)}) × ${shortRebateRatePct!.toFixed(2)}% = ${formatPrimeMoney(computedRebateInc, currency)} vs Reported ${formatPrimeMoney(shortRebateIncome, currency)}.`,
      refs: collectRefs(shortCreditBalance !== undefined ? "shortCreditBalance" : "shortMarketValue", "shortRebateRatePct", "shortRebateIncome"),
    });
  }

  // RT142-15: Gate PRIME-HTB-COST-PROOF strictly on explicit htbShortMv so undisclosed HTB sleeve never causes false FAIL against total Short MV!
  const computedHtbCost =
    htbShortMv !== undefined && htbFeeRatePct !== undefined ? htbShortMv * (htbFeeRatePct / 100) : undefined;
  if (computedHtbCost !== undefined && htbBorrowCost !== undefined) {
    const variance = Math.abs(htbBorrowCost) - computedHtbCost;
    const pass = Math.abs(variance) <= Math.max(moneyTol * 0.25, Math.abs(computedHtbCost) * 0.005, 500);
    addCheck({
      id: "PRIME-HTB-COST-PROOF",
      kind: "PRIME_FINANCING_HTB",
      sheetName: getRef("htbBorrowCost")?.sheet ?? primarySheet,
      category: "Financing, HTB & Rehypothecation",
      title: "Hard-to-Borrow (HTB) Stock Loan Fee Proof (HTB Short MV × Borrow Rate)",
      expectedValue: computedHtbCost,
      actualValue: Math.abs(htbBorrowCost),
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `HTB Short MV (${formatPrimeMoney(htbShortMv, currency)}) × ${htbFeeRatePct!.toFixed(2)}% = ${formatPrimeMoney(computedHtbCost, currency)} vs Reported ${formatPrimeMoney(Math.abs(htbBorrowCost), currency)}.`,
      refs: collectRefs("htbShortMv", "htbFeeRatePct", "htbBorrowCost"),
    });
  } else if (htbShortMv === undefined && htbFeeRatePct !== undefined && htbBorrowCost !== undefined && htbFeeRatePct > 0) {
    const impliedHtb = Math.abs(htbBorrowCost) / (htbFeeRatePct / 100);
    warnings.push(
      `HTB Short MV not explicitly disclosed; implied HTB sleeve from ${formatPrimeMoney(Math.abs(htbBorrowCost), currency)} fee at ${htbFeeRatePct.toFixed(2)}% is ${formatPrimeMoney(impliedHtb, currency)}.`,
    );
  }

  // Net Financing & Borrow Drag (bps of NAV)
  const effDebitInt = marginDebitInterest !== undefined ? Math.abs(marginDebitInterest) : computedDebitInt;
  const effRebateInc = shortRebateIncome ?? computedRebateInc;
  const effHtbCost = htbBorrowCost !== undefined ? Math.abs(htbBorrowCost) : computedHtbCost;
  const hasAnyFinComp = effDebitInt !== undefined || effRebateInc !== undefined || effHtbCost !== undefined;
  const computedNetFinDragBps =
    hasAnyFinComp && nav !== undefined && nav > 0
      ? (((effDebitInt ?? 0) + (effHtbCost ?? 0) - (effRebateInc ?? 0)) / nav) * 10000
      : undefined;
  if (computedNetFinDragBps !== undefined && netFinancingDragBps !== undefined) {
    const variance = netFinancingDragBps - computedNetFinDragBps;
    const pass = Math.abs(variance) <= bpsTol;
    addCheck({
      id: "PRIME-FIN-DRAG-PROOF",
      kind: "PRIME_FINANCING_HTB",
      sheetName: getRef("netFinancingDragBps")?.sheet ?? primarySheet,
      category: "Financing, HTB & Rehypothecation",
      title: "Net Financing & Borrow Drag Proof ((Debit Int + HTB − Rebate) / NAV)",
      expectedValue: computedNetFinDragBps,
      actualValue: netFinancingDragBps,
      variance,
      unit: "BPS",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed Net Financing Drag = ${computedNetFinDragBps.toFixed(0)} bps vs Reported ${netFinancingDragBps.toFixed(0)} bps.`,
      refs: collectRefs("marginDebitInterest", "htbBorrowCost", "shortRebateIncome", "netAssetValue", "netFinancingDragBps"),
    });
  }
  const effectiveFinDragBps = computedNetFinDragBps ?? netFinancingDragBps;
  if (effectiveFinDragBps !== undefined) {
    const failBps = maxFinancingDragBps * 2;
    const isFail = effectiveFinDragBps > failBps;
    const isWarn = !isFail && effectiveFinDragBps > maxFinancingDragBps;
    addCheck({
      id: "PRIME-FIN-DRAG-CAP",
      kind: "PRIME_FINANCING_HTB",
      sheetName: getRef("netFinancingDragBps")?.sheet ?? primarySheet,
      category: "Financing, HTB & Rehypothecation",
      title: `Net Prime Financing & Stock Loan Drag Gate (<= ${maxFinancingDragBps.toFixed(0)} bps)`,
      expectedValue: maxFinancingDragBps,
      actualValue: effectiveFinDragBps,
      variance: effectiveFinDragBps - maxFinancingDragBps,
      unit: "BPS",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `BREACH: Net Financing & HTB Drag (${effectiveFinDragBps.toFixed(0)} bps) exceeds severe drag cap ${failBps.toFixed(0)} bps!`
        : isWarn
          ? `WATCH: Net Financing & HTB Drag (${effectiveFinDragBps.toFixed(0)} bps) exceeds ${maxFinancingDragBps.toFixed(0)} bps budget.`
          : `PASS: Net Financing & HTB Drag (${effectiveFinDragBps.toFixed(0)} bps) is within ${maxFinancingDragBps.toFixed(0)} bps budget.`,
      refs: collectRefs("netFinancingDragBps", "marginDebitInterest", "htbBorrowCost", "shortRebateIncome"),
    });
  }

  // SEC Rule 15c3-3 140% Rehypothecation Cap (RT142-01: illegal rehypothecation when marginDebit <= 0 MUST FAIL!)
  const illegalZeroDebitRehypo =
    rehypothecatedCollateral !== undefined &&
    rehypothecatedCollateral > moneyTol &&
    marginDebit !== undefined &&
    marginDebit <= 0;
  if (
    rehypothecatedCollateral !== undefined &&
    rehypothecatedCollateral > moneyTol &&
    marginDebit === undefined &&
    rehypothecationRatioPct === undefined
  ) {
    warnings.push(
      `Rehypothecated Collateral (${formatPrimeMoney(rehypothecatedCollateral, currency)}) reported without Margin Debit Balance — SEC Rule 15c3-3 140% compliance cannot be verified.`,
    );
  }
  const computedRehypoPct =
    rehypothecatedCollateral !== undefined && marginDebit !== undefined && marginDebit > 0
      ? (rehypothecatedCollateral / marginDebit) * 100
      : undefined;
  if (computedRehypoPct !== undefined && rehypothecationRatioPct !== undefined) {
    const variance = rehypothecationRatioPct - computedRehypoPct;
    const pass = Math.abs(variance) <= Math.max(pctTol, 0.25);
    addCheck({
      id: "PRIME-REHYPO-PROOF",
      kind: "PRIME_FINANCING_HTB",
      sheetName: getRef("rehypothecationRatioPct")?.sheet ?? primarySheet,
      category: "Financing, HTB & Rehypothecation",
      title: "SEC Rule 15c3-3 Rehypothecation Ratio Proof (Rehypothecated / Margin Debit)",
      expectedValue: computedRehypoPct,
      actualValue: rehypothecationRatioPct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Rehypothecated Collateral (${formatPrimeMoney(rehypothecatedCollateral, currency)}) / Margin Debit (${formatPrimeMoney(marginDebit, currency)}) = ${computedRehypoPct.toFixed(2)}% vs Reported ${rehypothecationRatioPct.toFixed(2)}%.`,
      refs: collectRefs("rehypothecatedCollateral", "marginDebit", "rehypothecationRatioPct"),
    });
  }
  const effectiveRehypoPct = computedRehypoPct ?? rehypothecationRatioPct;
  if (illegalZeroDebitRehypo) {
    addCheck({
      id: "PRIME-REHYPO-15C33-CAP",
      kind: "PRIME_FINANCING_HTB",
      sheetName: getRef("rehypothecatedCollateral")?.sheet ?? getRef("marginDebit")?.sheet ?? primarySheet,
      category: "Financing, HTB & Rehypothecation",
      title: `SEC Rule 15c3-3 Rehypothecation Statutory Cap (<= ${maxRehypoPct.toFixed(1)}%)`,
      expectedValue: 0,
      actualValue: rehypothecatedCollateral,
      variance: rehypothecatedCollateral,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `CRITICAL SEC RULE 15c3-3 VIOLATION: ${formatPrimeMoney(rehypothecatedCollateral, currency)} of customer securities rehypothecated with ZERO Margin Debit (${formatPrimeMoney(marginDebit, currency)}) — illegal pledge of fully-paid securities!`,
      refs: collectRefs("rehypothecatedCollateral", "marginDebit"),
    });
  } else if (effectiveRehypoPct !== undefined) {
    const isBreach = effectiveRehypoPct > maxRehypoPct + 1e-6;
    const isWarn = !isBreach && effectiveRehypoPct > maxRehypoPct - 10;
    addCheck({
      id: "PRIME-REHYPO-15C33-CAP",
      kind: "PRIME_FINANCING_HTB",
      sheetName: getRef("rehypothecationRatioPct")?.sheet ?? getRef("rehypothecatedCollateral")?.sheet ?? primarySheet,
      category: "Financing, HTB & Rehypothecation",
      title: `SEC Rule 15c3-3 Rehypothecation Statutory Cap (<= ${maxRehypoPct.toFixed(1)}%)`,
      expectedValue: maxRehypoPct,
      actualValue: effectiveRehypoPct,
      variance: effectiveRehypoPct - maxRehypoPct,
      unit: "PCT",
      currency,
      status: isBreach ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isBreach
        ? `CRITICAL REGULATORY BREACH: Rehypothecation Ratio (${effectiveRehypoPct.toFixed(2)}%) exceeds SEC Rule 15c3-3 ${maxRehypoPct.toFixed(1)}% statutory cap!`
        : isWarn
          ? `WATCH: Rehypothecation Ratio (${effectiveRehypoPct.toFixed(2)}%) is within 10 pp of the ${maxRehypoPct.toFixed(1)}% statutory limit.`
          : `PASS: Rehypothecation Ratio (${effectiveRehypoPct.toFixed(2)}%) complies with SEC Rule 15c3-3 (<= ${maxRehypoPct.toFixed(1)}%).`,
      refs: collectRefs("rehypothecatedCollateral", "marginDebit", "rehypothecationRatioPct"),
    });
  }

  // ── 4. MULTI-PRIME COUNTERPARTY & STRATEGY BOOK SCHEDULE ──
  let bookTotalLongMv: number | undefined;
  let bookTotalShortMv: number | undefined;
  let bookTotalGrossMv: number | undefined;
  let bookTotalNetMv: number | undefined;
  let bookTotalMarginReq: number | undefined;
  let maxSinglePrimeSharePct: number | undefined;

  if (books.length > 0) {
    const seenNames = new Set<string>();
    const dupes: string[] = [];
    let sumL = 0;
    let hasL = false;
    let sumS = 0;
    let hasS = false;
    let sumG = 0;
    let hasG = false;
    let sumN = 0;
    let hasN = false;
    let sumM = 0;
    let hasM = false;
    const brokerGross = new Map<string, { display: string; gross: number }>();

    for (let i = 0; i < books.length; i++) {
      const b = books[i]!;
      const norm = b.bookName.toLowerCase().trim();
      if (seenNames.has(norm)) dupes.push(b.bookName);
      seenNames.add(norm);
      const bSheet = b.refs?.longMv?.sheet ?? b.refs?.marginReq?.sheet ?? primarySheet;

      // RT142-07: Check negative Long MV, negative Gross MV, negative Margin Req & per-book Margin Call (Excess Margin < 0)!
      if (b.longMv !== undefined && b.longMv < 0) {
        addCheck({
          id: `PRIME-BOOK-NEG-LONG-${i + 1}`,
          kind: "PRIME_BOOK_SCHEDULE",
          sheetName: bSheet,
          category: "Multi-Prime Book Schedule",
          title: `Book "${b.bookName}" Has Negative Long MV`,
          expectedValue: 0,
          actualValue: b.longMv,
          variance: b.longMv,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Book "${b.bookName}" Long MV is negative (${formatPrimeMoney(b.longMv, currency)}).`,
          refs: b.refs?.longMv ? [b.refs.longMv] : [],
        });
      }
      if (b.grossMv !== undefined && b.grossMv < 0) {
        addCheck({
          id: `PRIME-BOOK-NEG-GROSS-${i + 1}`,
          kind: "PRIME_BOOK_SCHEDULE",
          sheetName: bSheet,
          category: "Multi-Prime Book Schedule",
          title: `Book "${b.bookName}" Has Negative Gross MV`,
          expectedValue: 0,
          actualValue: b.grossMv,
          variance: b.grossMv,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Book "${b.bookName}" Gross MV is negative (${formatPrimeMoney(b.grossMv, currency)}).`,
          refs: b.refs?.grossMv ? [b.refs.grossMv] : [],
        });
      }
      if (b.marginReq !== undefined && b.marginReq < 0) {
        addCheck({
          id: `PRIME-BOOK-NEG-MREQ-${i + 1}`,
          kind: "PRIME_BOOK_SCHEDULE",
          sheetName: bSheet,
          category: "Multi-Prime Book Schedule",
          title: `Book "${b.bookName}" Has Negative Margin Requirement`,
          expectedValue: 0,
          actualValue: b.marginReq,
          variance: b.marginReq,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Book "${b.bookName}" Margin Requirement is negative (${formatPrimeMoney(b.marginReq, currency)}).`,
          refs: b.refs?.marginReq ? [b.refs.marginReq] : [],
        });
      }
      const bookCallTol = Math.min(moneyTol, Math.max(0.01, Math.abs(b.marginReq ?? 0) * 0.001));
      if (b.excessMargin !== undefined && b.excessMargin < -bookCallTol) {
        addCheck({
          id: `PRIME-BOOK-CALL-${i + 1}`,
          kind: "PRIME_BOOK_SCHEDULE",
          sheetName: bSheet,
          category: "Multi-Prime Book Schedule",
          title: `Book "${b.bookName}" Active Counterparty Margin Call (Excess Margin < 0)`,
          expectedValue: 0,
          actualValue: b.excessMargin,
          variance: b.excessMargin,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `CRITICAL: Book "${b.bookName}" has a negative Excess Margin of ${formatPrimeMoney(b.excessMargin, currency)} (prime broker margin calls are non-nettable across counterparties!).`,
          refs: b.refs?.excessMargin ? [b.refs.excessMargin] : [],
        });
      }

      // RT142-14: Include long-only / short-only books cleanly when one side is blank!
      const effGross =
        b.grossMv ??
        (b.longMv !== undefined || b.shortMv !== undefined ? Math.abs(b.longMv ?? 0) + Math.abs(b.shortMv ?? 0) : undefined);
      const effNet =
        b.netMv ??
        (b.longMv !== undefined || b.shortMv !== undefined ? (b.longMv ?? 0) - Math.abs(b.shortMv ?? 0) : undefined);

      if (b.longMv !== undefined && b.shortMv !== undefined && b.grossMv !== undefined) {
        const expG = b.longMv + b.shortMv;
        const variance = b.grossMv - expG;
        const pass = Math.abs(variance) <= Math.max(moneyTol * 0.25, Math.abs(expG) * 0.002, 1000);
        addCheck({
          id: `PRIME-BOOK-GROSS-${i + 1}`,
          kind: "PRIME_BOOK_SCHEDULE",
          sheetName: bSheet,
          category: "Multi-Prime Book Schedule",
          title: `Book "${b.bookName}" Gross Exposure Proof (Long + |Short|)`,
          expectedValue: expG,
          actualValue: b.grossMv,
          variance,
          unit: "MONEY",
          currency,
          status: pass ? "PASS" : "FAIL",
          detail: `Long (${formatPrimeMoney(b.longMv, currency)}) + |Short| (${formatPrimeMoney(b.shortMv, currency)}) = ${formatPrimeMoney(expG, currency)} vs Reported ${formatPrimeMoney(b.grossMv, currency)}.`,
          refs: [b.refs?.longMv, b.refs?.shortMv, b.refs?.grossMv].filter((r): r is PrimeCellRef => r !== undefined),
        });
      }

      if (b.longMv !== undefined && b.shortMv !== undefined && b.netMv !== undefined) {
        const expN = b.longMv - b.shortMv;
        const variance = b.netMv - expN;
        const pass = Math.abs(variance) <= Math.max(moneyTol * 0.25, Math.abs(expN) * 0.002, 1000);
        addCheck({
          id: `PRIME-BOOK-NET-${i + 1}`,
          kind: "PRIME_BOOK_SCHEDULE",
          sheetName: bSheet,
          category: "Multi-Prime Book Schedule",
          title: `Book "${b.bookName}" Net Exposure Proof (Long − |Short|)`,
          expectedValue: expN,
          actualValue: b.netMv,
          variance,
          unit: "MONEY",
          currency,
          status: pass ? "PASS" : "FAIL",
          detail: `Long (${formatPrimeMoney(b.longMv, currency)}) − |Short| (${formatPrimeMoney(b.shortMv, currency)}) = ${formatPrimeMoney(expN, currency)} vs Reported ${formatPrimeMoney(b.netMv, currency)}.`,
          refs: [b.refs?.longMv, b.refs?.shortMv, b.refs?.netMv].filter((r): r is PrimeCellRef => r !== undefined),
        });
      }

      if (b.longMv !== undefined) { sumL += b.longMv; hasL = true; }
      if (b.shortMv !== undefined) { sumS += b.shortMv; hasS = true; }
      if (effGross !== undefined) {
        sumG += effGross;
        hasG = true;
        // RT142-03 + RT142-07: Canonicalize broker name case-insensitively & use |effGross| so negative gross never hides a counterparty!
        const displayBroker = (b.primeBroker ?? b.bookName).trim();
        const canonBroker = displayBroker.toLowerCase().replace(/\s+/g, " ");
        const prev = brokerGross.get(canonBroker);
        brokerGross.set(canonBroker, {
          display: prev?.display ?? displayBroker,
          gross: (prev?.gross ?? 0) + Math.abs(effGross),
        });
      }
      if (effNet !== undefined) { sumN += effNet; hasN = true; }
      if (b.marginReq !== undefined) { sumM += b.marginReq; hasM = true; }
    }

    if (dupes.length > 0) {
      addCheck({
        id: "PRIME-BOOK-DUPES",
        kind: "PRIME_BOOK_SCHEDULE",
        sheetName: books[0]?.refs?.longMv?.sheet ?? primarySheet,
        category: "Multi-Prime Book Schedule",
        title: "Duplicate Prime Broker / Book Names Detected",
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Duplicate book names (${dupes.join(", ")}) risk exposure & margin double-counting.`,
        refs: [],
      });
    }

    if (hasL) bookTotalLongMv = sumL;
    if (hasS) bookTotalShortMv = sumS;
    if (hasG) bookTotalGrossMv = sumG;
    if (hasN) bookTotalNetMv = sumN;
    if (hasM) bookTotalMarginReq = sumM;

    // RT142-03: Trigger concentration check when >= 2 counterparties OR >= 2 books all at the SAME Prime Broker (100% concentration)!
    const totalAbsBrokerGross = [...brokerGross.values()].reduce((a, b) => a + b.gross, 0);
    const hasExplicitPrimeBrokers = books.some((b) => Boolean(b.primeBroker));
    if (totalAbsBrokerGross > 0 && (brokerGross.size >= 2 || (books.length >= 2 && hasExplicitPrimeBrokers))) {
      let topBroker = "";
      let topShare = 0;
      for (const entry of brokerGross.values()) {
        const share = (entry.gross / totalAbsBrokerGross) * 100;
        if (share > topShare) {
          topShare = share;
          topBroker = entry.display;
        }
      }
      maxSinglePrimeSharePct = topShare;
      const isFail = topShare > 80;
      const isWarn = !isFail && topShare > maxSinglePrimePct;
      addCheck({
        id: "PRIME-COUNTERPARTY-CONC",
        kind: "PRIME_BOOK_SCHEDULE",
        sheetName: books[0]?.refs?.longMv?.sheet ?? primarySheet,
        category: "Multi-Prime Book Schedule",
        title: `Single-Prime Counterparty Concentration Gate (<= ${maxSinglePrimePct.toFixed(0)}%, FAIL > 80%)`,
        expectedValue: maxSinglePrimePct,
        actualValue: topShare,
        variance: topShare - maxSinglePrimePct,
        unit: "PCT",
        currency,
        status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
        detail: isFail
          ? `BREACH: Largest Prime Counterparty "${topBroker}" holds ${topShare.toFixed(1)}% of Gross Exposure (> 80% concentration cap)!`
          : isWarn
            ? `WATCH: Largest Prime Counterparty "${topBroker}" holds ${topShare.toFixed(1)}% of Gross Exposure (> ${maxSinglePrimePct.toFixed(0)}% diversification guideline).`
            : `PASS: Largest Prime Counterparty "${topBroker}" holds ${topShare.toFixed(1)}% of Gross Exposure (well diversified across ${brokerGross.size} counterparties).`,
        refs: [],
      });
    }

    // Foot Book Schedule Totals back to Summary
    if (hasG && effectiveGrossMv !== undefined) {
      const variance = sumG - effectiveGrossMv;
      const pass = Math.abs(variance) <= moneyTol;
      addCheck({
        id: "PRIME-BOOK-FOOT-GROSS",
        kind: "PRIME_BOOK_SCHEDULE",
        sheetName: getRef("grossMarketValue")?.sheet ?? primarySheet,
        category: "Multi-Prime Book Schedule",
        title: "Book Schedule Total Gross Exposure Footing to Summary GMV",
        expectedValue: effectiveGrossMv,
        actualValue: sumG,
        variance,
        unit: "MONEY",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `Sum of ${books.length} books' Gross MV (${formatPrimeMoney(sumG, currency)}) vs Summary GMV (${formatPrimeMoney(effectiveGrossMv, currency)}).`,
        refs: collectRefs("grossMarketValue"),
      });
    }
    if (hasM && marginRequirement !== undefined) {
      const variance = sumM - marginRequirement;
      const pass = Math.abs(variance) <= moneyTol;
      addCheck({
        id: "PRIME-BOOK-FOOT-MARGIN",
        kind: "PRIME_BOOK_SCHEDULE",
        sheetName: getRef("marginRequirement")?.sheet ?? primarySheet,
        category: "Multi-Prime Book Schedule",
        title: "Book Schedule Total Margin Requirement Footing to Summary",
        expectedValue: marginRequirement,
        actualValue: sumM,
        variance,
        unit: "MONEY",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `Sum of ${books.length} books' Margin Req (${formatPrimeMoney(sumM, currency)}) vs Summary Margin Req (${formatPrimeMoney(marginRequirement, currency)}).`,
        refs: collectRefs("marginRequirement"),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const totalChecks = checks.length;

  let primeScore = 100;
  if (totalChecks === 0) {
    primeScore = 0;
  } else {
    const failPenalty = failCount * Math.max(12, Math.round(65 / Math.max(totalChecks, 1)));
    const warnPenalty = warningCount * 4;
    primeScore = Math.max(0, Math.min(100, 100 - failPenalty - warnPenalty));
    // RT142-17: Cap primeScore <= 55 (D/F) on any critical solvency, margin-call, Rule 15c3-3, or formula-integrity breach!
    const hasCriticalBreach = checks.some(
      (c) =>
        c.status === "FAIL" &&
        (c.id === "PRIME-NAV-NONPOS" ||
          c.id === "PRIME-MARGIN-CALL-GATE" ||
          c.id === "PRIME-REHYPO-15C33-CAP" ||
          c.id === "PRIME-TIMS-SOLVENCY" ||
          c.id.startsWith("PRIME-BOOK-CALL-") ||
          c.kind === "PRIME_EVAL_ERROR"),
    );
    if (hasCriticalBreach) primeScore = Math.min(primeScore, 55);
  }
  const primeGrade = scoreToGrade(primeScore);
  const overallStatus: PrimeBrokerageAuditReport["overallStatus"] =
    totalChecks === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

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
      netAssetValue: nav,
      longMarketValue: longMv,
      shortMarketValue: shortMv,
      cashBalance,
      marginDebit,
      shortCreditBalance,
      grossMarketValue: effectiveGrossMv,
      netMarketValue: effectiveNetMv,
      grossExposurePct: effectiveGrossExpPct,
      netExposurePct: computedNetExpPct ?? netExposurePct,
      longShortRatioX: computedLsRatio ?? longShortRatioX,
      longBeta,
      shortBeta,
      betaAdjustedNetPct: computedBetaAdjNetPct ?? betaAdjustedNetPct,
      regTInitialMargin: regTInitialMargin ?? computedRegT,
      marginRequirement: effectiveMarginReq,
      excessMargin: effectiveExcessMargin,
      marginUtilizationPct: effectiveMarginUtilPct,
      excessMarginPct: effectiveExcessMarginPct,
      timsStressLoss,
      debitFinancingRatePct,
      marginDebitInterest: effDebitInt,
      shortRebateRatePct,
      shortRebateIncome: effRebateInc,
      htbShortMv,
      htbFeeRatePct,
      htbBorrowCost: effHtbCost,
      netFinancingDragBps: effectiveFinDragBps,
      rehypothecatedCollateral,
      rehypothecationRatioPct: effectiveRehypoPct,
      bookCount: books.length,
      bookTotalLongMv,
      bookTotalShortMv,
      bookTotalGrossMv,
      bookTotalNetMv,
      bookTotalMarginReq,
      maxSinglePrimeSharePct,
      primeScore,
      primeGrade,
    },
    checks,
    books,
    warnings,
  };
}

function escMdInline(s: string | undefined): string {
  return String(s ?? "")
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
    .replace(/`/g, "'")
    .replace(/\s+/g, " ")
    .trim();
}

function escMdCell(s: string | undefined): string {
  return escMdInline(s).replace(/\|/g, "\\|");
}

export function renderPrimeBrokerageMarkdown(
  report: PrimeBrokerageAuditReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const fp = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fbps = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(0)} bps` : "—");
  const fx = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}×` : "—");

  const lines: string[] = [
    `# Crossfoot Institutional Prime Brokerage, Hedge Fund Margin & Rehypothecation Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${escMdInline(report.version)} (HISTORIC 30th Enterprise Super-Engine · 1,650 Canonical Functions)`,
    `- **Source:** \`${escMdInline(report.sourceName)}\` (${report.sourceKind.toUpperCase()})`,
    ...(engagement?.clientName ? [`- **Fund / Manager:** ${escMdInline(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Valuation Date / Period:** ${escMdInline(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${escMdInline(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${escMdInline(engagement.reviewer)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.primeScore}/100 (${m.primeGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive Exposure, Margin Liquidity & Financing Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| Net Asset Value (NAV / Net Equity) | ${formatPrimeMoney(m.netAssetValue, m.currency)} |`,
    `| Long / Short Market Value | ${formatPrimeMoney(m.longMarketValue, m.currency)} / ${formatPrimeMoney(m.shortMarketValue, m.currency)} |`,
    `| Gross / Net Market Value | ${formatPrimeMoney(m.grossMarketValue, m.currency)} / ${formatPrimeMoney(m.netMarketValue, m.currency)} |`,
    `| Gross / Net Exposure (%) | ${fp(m.grossExposurePct)} / ${fp(m.netExposurePct)} |`,
    `| Long / Short Ratio & Beta-Adj Net | ${fx(m.longShortRatioX)} / ${fp(m.betaAdjustedNetPct)} |`,
    `| Margin Requirement (House / TIMS) | ${formatPrimeMoney(m.marginRequirement, m.currency)} |`,
    `| Excess Margin / Free Equity | ${formatPrimeMoney(m.excessMargin, m.currency)} (${fp(m.excessMarginPct)}) |`,
    `| Margin Utilization (%) | ${fp(m.marginUtilizationPct)} |`,
    `| Net Financing & HTB Borrow Drag | ${fbps(m.netFinancingDragBps)} |`,
    `| Rule 15c3-3 Rehypothecation Ratio | ${fp(m.rehypothecationRatioPct)} |`,
    `| Max Single-Prime Concentration | ${fp(m.maxSinglePrimeSharePct)} |`,
    "",
  ];

  if (report.books.length > 0) {
    lines.push("## Multi-Prime Counterparty & Strategy Book Schedule", "");
    lines.push("| Book / Counterparty | Prime Broker | Long MV | Short MV | Gross MV | Net MV | Margin Req |");
    lines.push("|---|---|---:|---:|---:|---:|---:|");
    for (const b of report.books) {
      lines.push(
        `| ${escMdCell(b.bookName)} | ${escMdCell(b.primeBroker ?? "—")} | ${formatPrimeMoney(b.longMv, m.currency)} | ${formatPrimeMoney(b.shortMv, m.currency)} | ${formatPrimeMoney(b.grossMv, m.currency)} | ${formatPrimeMoney(b.netMv, m.currency)} | ${formatPrimeMoney(b.marginReq, m.currency)} |`,
      );
    }
    lines.push(
      `| **Total** | — | **${formatPrimeMoney(m.bookTotalLongMv, m.currency)}** | **${formatPrimeMoney(m.bookTotalShortMv, m.currency)}** | **${formatPrimeMoney(m.bookTotalGrossMv, m.currency)}** | **${formatPrimeMoney(m.bookTotalNetMv, m.currency)}** | **${formatPrimeMoney(m.bookTotalMarginReq, m.currency)}** |`,
      "",
    );
  }

  lines.push("## Deterministic Tie-Out & Risk Gate Proofs", "");
  lines.push("| ID | Status | Category | Check | Detail |");
  lines.push("|---|---|---|---|---|");
  for (const c of report.checks) {
    lines.push(`| ${escMdCell(c.id)} | **${c.status}** | ${escMdCell(c.category)} | ${escMdCell(c.title)} | ${escMdCell(c.detail)} |`);
  }

  if (report.warnings.length > 0) {
    lines.push("", "## Scope Notes & Warnings", "");
    for (const w of report.warnings) lines.push(`- ${escMdInline(w)}`);
  }

  lines.push(
    "",
    "---",
    "*Automated deterministic tie-out by Crossfoot (100% local, zero-upload). Not a regulatory compliance opinion or prime broker margin statement.*",
  );
  return lines.join("\n");
}
