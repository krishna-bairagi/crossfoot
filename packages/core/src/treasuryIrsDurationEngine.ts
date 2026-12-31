/**
 * Crossfoot v14.8.0 — Enterprise Platform Super-Engine #26 (1,610 CANONICAL FUNCTIONS!):
 * Institutional Corporate Treasury Cash Pooling, Interest Rate Swap (IRS) / SOFR Curve,
 * Fixed-vs-Floating Debt Hedging, Modified Duration, DV01 / PV01 & Convexity Engine
 *
 * Deterministic, zero-upload verification of Corporate Treasury Dashboards, Debt & Derivatives Footnotes,
 * Interest Rate Swap (IRS) Hedge Schedules, SOFR/EURIBOR Curve Risk Packs & Cash Pool Reports:
 *  1. Global Cash Pooling, Trapped Cash & Liquidity Coverage:
 *     Gross Cash = Unrestricted Cash + Restricted / Trapped Cash;
 *     Total Available Liquidity = Unrestricted Cash + Undrawn Revolving Credit Availability;
 *     Trapped Cash Share (%) = Restricted Cash / Gross Cash × 100 (Watch > maxTrappedCashPct [25%], FAIL > 50%);
 *     Notional Cash Pool Net Position = Pooled Cash Balances − Pooled Overdrafts;
 *     Short-Term Debt / CP Liquidity Coverage = Available Liquidity / Short-Term Debt Maturities (Watch < 1.25×, CRITICAL FAIL < 1.00×!)
 *  2. Fixed-vs-Floating Debt Mix, IRS Hedge Ratio & SOFR Curve Carry:
 *     Total Gross Debt = Fixed-Rate Debt + Floating-Rate Debt;
 *     Net Pay-Fixed Swap Notional = Pay-Fixed IRS Notional − Receive-Fixed IRS Notional;
 *     Post-Swap Fixed Debt = Fixed-Rate Debt + Net Pay-Fixed Swap Notional;
 *     Post-Swap Floating Debt = Floating-Rate Debt − Net Pay-Fixed Swap Notional;
 *     Post-Swap Fixed Share (%) = Post-Swap Fixed Debt / Gross Debt × 100 (Watch < minFixedPct [50%], CRITICAL FAIL < 25% or > maxHedgePct [110%] over-hedge!);
 *     All-In Floating Rate = SOFR Benchmark Rate + Credit Spread (bps / 100);
 *     IRS Annualized Net Carry = Pay-Fixed Swap Notional × (SOFR Floating Rate − Swap Fixed Rate);
 *     IRS Net Mark-to-Market (MtM) = Swap Asset Fair Value − Swap Liability Fair Value;
 *     CSA Counterparty Collateral Gate: Collateral Posted >= max(0, Swap Asset MtM − CSA Threshold)
 *  3. Modified Duration, Macaulay Duration, DV01 / PV01, Convexity & +100 bps Parallel Rate Shock:
 *     Modified Duration = Macaulay Duration / (1 + Yield / freq) (CRITICAL FAIL if Mod Dur > Mac Dur at Yield >= 0!);
 *     DV01 / PV01 Proof: |DV01| = Debt / Portfolio Market Value (or Notional) × Modified Duration × 0.0001;
 *     Duration Mandate Cap: Watch > maxDurationYrs [8.0 yrs], FAIL > 1.5× maxDurationYrs;
 *     +100 bps Parallel Rate Shock Price / MtM Impact (%) = −Modified Duration × 1.00% + 0.5 × Convexity × (0.01)² × 100;
 *     +100 bps Annual Interest Expense Sensitivity = Post-Swap Floating Debt × 1.00%
 *  4. Multi-Instrument Debt & Interest Rate Swap (IRS) Book Schedule (XLSX & PDF):
 *     Per-Instrument Notional Positive Guard, Per-Instrument DV01 Proof (Notional × ModDur × 0.0001),
 *     Duplicate Instrument Guard, Book-to-Summary Gross Debt, Swap Notional, Total DV01, Total MtM & Weighted-Avg Duration Footings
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

export interface TreasuryIrsCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type TreasuryIrsCheckKind =
  | "TREASURY_EVAL_ERROR"
  | "TREASURY_CASH_POOL"
  | "TREASURY_IRS_HEDGE"
  | "TREASURY_DURATION_DV01";

export interface TreasuryIrsAuditCheck {
  id: string;
  kind: TreasuryIrsCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULT" | "YRS" | "BPS";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: TreasuryIrsCellRef[];
}

export interface TreasuryInstrumentRow {
  instrumentName: string;
  row: number;
  instrumentType?: "FIXED_DEBT" | "FLOATING_DEBT" | "PAY_FIXED_IRS" | "RECEIVE_FIXED_IRS" | "CAP" | "OTHER";
  rawTypeLabel?: string;
  notional?: number;
  couponOrFixedPct?: number;
  spreadBps?: number;
  maturityYrs?: number;
  modDurationYrs?: number;
  dv01?: number;
  mtmValue?: number;
  refs?: Partial<
    Record<"notional" | "couponOrFixedPct" | "spreadBps" | "maturityYrs" | "modDurationYrs" | "dv01" | "mtmValue", TreasuryIrsCellRef>
  >;
}

export interface TreasuryIrsMetrics {
  currency: string;
  // Cash Pooling & Liquidity
  unrestrictedCash?: number;
  restrictedCash?: number;
  grossCash?: number;
  trappedCashPct?: number;
  undrawnRevolver?: number;
  availableLiquidity?: number;
  pooledCashGross?: number;
  pooledOverdrafts?: number;
  netCashPool?: number;
  shortTermDebt?: number;
  liquidityCoverageX?: number;
  // Debt Mix & IRS Hedging
  fixedRateDebt?: number;
  floatingRateDebt?: number;
  grossDebt?: number;
  payFixedSwapNotional?: number;
  receiveFixedSwapNotional?: number;
  netPayFixedSwapNotional?: number;
  postSwapFixedDebt?: number;
  postSwapFloatingDebt?: number;
  preSwapFloatingPct?: number;
  postSwapFixedPct?: number;
  sofrRatePct?: number;
  creditSpreadBps?: number;
  allInFloatingRatePct?: number;
  swapFixedRatePct?: number;
  wacdPct?: number;
  annualSwapCarry?: number;
  swapAssetMtm?: number;
  swapLiabilityMtm?: number;
  netSwapMtm?: number;
  csaThreshold?: number;
  collateralReceivedHeld?: number;
  collateralPosted?: number;
  // Duration, DV01, Convexity & Rate Shock
  macaulayDurationYrs?: number;
  modifiedDurationYrs?: number;
  portfolioYieldPct?: number;
  compoundingFreq?: number;
  convexity?: number;
  dv01?: number;
  rateShock100BpsPct?: number;
  interestSensitivity100Bps?: number;
  // Book Aggregates
  instrumentCount: number;
  bookDebtNotional?: number;
  bookSwapNotional?: number;
  bookTotalDv01?: number;
  bookTotalMtm?: number;
  bookWeightedDurationYrs?: number;
  // Composite Score
  treasuryScore: number;
  treasuryGrade: "A+" | "A" | "B+" | "B" | "C" | "D" | "F";
}

export interface TreasuryIrsAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "none";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: TreasuryIrsMetrics;
  checks: TreasuryIrsAuditCheck[];
  instrumentBook: TreasuryInstrumentRow[];
  warnings: string[];
}

export interface TreasuryIrsAuditOptions {
  /** Minimum post-swap fixed-rate debt share % (default 50.0%; <25% CRITICAL FAIL) */
  minFixedPct?: number;
  /** Maximum post-swap hedged share % of gross debt (default 110.0%; >110% speculative over-hedge FAIL) */
  maxHedgePct?: number;
  /** Maximum Modified Duration in years (default 8.0 yrs) */
  maxDurationYrs?: number;
  /** Maximum trapped/restricted cash % of gross cash (default 25.0%; >50% FAIL) */
  maxTrappedCashPct?: number;
  /** Minimum short-term debt liquidity coverage multiple (default 1.25x; <1.00x CRITICAL FAIL) */
  minLiquidityCov?: number;
  /** Monetary materiality tolerance */
  materiality?: number;
  /** Explicit ISO currency override */
  currency?: string;
}

const ZERO_DEC_CURRENCIES = new Set(["JPY", "KRW", "VND", "CLP", "IDR", "HUF", "ISK", "TWD"]);
const KNOWN_ISO_CCY_SRC =
  "(?:USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|HKD|SGD|SEK|NOK|DKK|CNY|KRW|INR|BRL|MXN|ZAR|TRY|PLN|AED|SAR|TWD)";
const KNOWN_ISO_CCY_RE = new RegExp(`\\b(${KNOWN_ISO_CCY_SRC})\\b`, "i");
const MONEY_HINT_PAREN_RE = new RegExp(
  `\\(\\s*(?:(?:in\\s+)?(?:${KNOWN_ISO_CCY_SRC}|[$€£¥₹])(?:\\s*(?:in\\s+)?(?:k|m|mm|mn|bn|tn|thousands?|millions?|billions?|trillions?))?)\\s*\\)`,
  "i",
);

function currencySymbol(ccy: string): string {
  switch (ccy.toUpperCase()) {
    case "USD":
      return "$";
    case "EUR":
      return "€";
    case "GBP":
      return "£";
    case "JPY":
      return "¥";
    case "CHF":
      return "CHF ";
    case "CAD":
      return "C$";
    case "AUD":
      return "A$";
    case "INR":
      return "₹";
    default:
      return `${ccy.toUpperCase()} `;
  }
}

export function formatTreasuryMoney(v: number, ccy: string): string {
  if (!Number.isFinite(v)) return "—";
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  const sym = currencySymbol(ccy);
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  const dec = ZERO_DEC_CURRENCIES.has(ccy.toUpperCase()) ? 0 : 2;
  return `${sign}${sym}${abs.toFixed(dec)}`;
}

function formatTreasuryVal(v: number | undefined, unit: TreasuryIrsAuditCheck["unit"], ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  if (unit === "MONEY") return formatTreasuryMoney(v, ccy);
  if (unit === "PCT") return `${v.toFixed(2)}%`;
  if (unit === "BPS") return `${v.toFixed(1)} bps`;
  if (unit === "YRS") return `${v.toFixed(2)} yrs`;
  return `${v.toFixed(2)}x`;
}

function detectCurrencyFromText(text: string): string | undefined {
  const iso = text.match(KNOWN_ISO_CCY_RE);
  if (iso?.[1]) return iso[1].toUpperCase();
  if (/€/.test(text)) return "EUR";
  if (/£/.test(text)) return "GBP";
  if (/¥/.test(text)) return "JPY";
  if (/₹/.test(text)) return "INR";
  if (/C\$/.test(text)) return "CAD";
  if (/A\$/.test(text)) return "AUD";
  if (/\$/.test(text)) return "USD";
  return undefined;
}

function detectTreasuryBannerScale(text: string): { multiplier: number; currency?: string } {
  const trimmed = text.trim();
  const ccy = detectCurrencyFromText(trimmed);
  if (trimmed.length > 120 || /\b(?:trillions?|billions?|millions?|thousands?)\s+of\b/i.test(trimmed)) {
    return { multiplier: 1, currency: ccy };
  }
  const baseScale = Number(detectScaleBanner(trimmed));
  if (/\b(?:in|amounts?\s+in|expressed\s+in|values?\s+in)\s+(?:(?:[A-Z]{3}|[$€£¥₹])\s+)?trillions?\b|\(\s*(?:(?:in\s+)?(?:[A-Z]{3}|[$€£¥₹])\s*(?:in\s+)?(?:tn|t|trillions?))\s*\)|[$€£¥₹]\s*in\s+trillions?\b/i.test(trimmed)) {
    return { multiplier: 1_000_000_000_000, currency: ccy };
  }
  if (Number.isFinite(baseScale) && baseScale > 1) return { multiplier: baseScale, currency: ccy };
  if (/\(\s*(?:(?:in\s+)?(?:[A-Z]{3}|[$€£¥₹])\s*(?:in\s+)?(?:bn|b|billions?))\s*\)|\bin\s+(?:(?:[A-Z]{3}|[$€£¥₹])\s+)?billions?\b/i.test(trimmed)) {
    return { multiplier: 1_000_000_000, currency: ccy };
  }
  if (/\(\s*(?:(?:in\s+)?(?:[A-Z]{3}|[$€£¥₹])\s*(?:in\s+)?(?:mm|mn|m|millions?))\s*\)|\bin\s+(?:(?:[A-Z]{3}|[$€£¥₹])\s+)?millions?\b/i.test(trimmed)) {
    return { multiplier: 1_000_000, currency: ccy };
  }
  if (/\(\s*(?:(?:in\s+)?(?:[A-Z]{3}|[$€£¥₹])\s*(?:in\s+)?(?:k|000s|'000|thousands?))\s*\)|\bin\s+(?:(?:[A-Z]{3}|[$€£¥₹])\s+)?thousands?\b/i.test(trimmed)) {
    return { multiplier: 1_000, currency: ccy };
  }
  return { multiplier: 1, currency: ccy };
}

function detectInlineScale(label: string): number {
  const ccyReq = `(?:(?:in\\s+)?(?:${KNOWN_ISO_CCY_SRC}|[$€£¥₹])\\s*(?:in\\s+)?)`;
  const ccyOpt = `(?:${ccyReq}|(?:in\\s+))?`;
  if (new RegExp(`\\(\\s*(?:${ccyOpt}(?:tn|trillions?)|${ccyReq}t)\\s*\\)`, "i").test(label)) return 1_000_000_000_000;
  if (new RegExp(`\\(\\s*(?:${ccyOpt}(?:bn|billions?)|${ccyReq}b)\\s*\\)`, "i").test(label)) return 1_000_000_000;
  if (new RegExp(`\\(\\s*${ccyOpt}(?:mm|mn|m|millions?)\\s*\\)`, "i").test(label)) return 1_000_000;
  if (new RegExp(`\\(\\s*${ccyOpt}(?:k|000s|'000|thousands?)\\s*\\)`, "i").test(label)) return 1_000;
  if (new RegExp(`\\(\\s*(?:${KNOWN_ISO_CCY_SRC}|[$€£¥₹])\\s*\\)`, "i").test(label)) return 1;
  return 0;
}

function parseInlineNumericValue(raw: string): { value: number; isPct: boolean; isBps: boolean; isMult: boolean; ccy?: string } | undefined {
  const s = raw.trim();
  if (!s || /^(?:[-–—]+|n\/a|na|n\.a\.|nm|n\/m)$/i.test(s)) return undefined;
  const isBps = /\bbps?\b/i.test(s);
  const isPct = /%/.test(s);
  const isMult = /\d\s*[x×](?:\)|\b|$)/i.test(s);
  const ccy = detectCurrencyFromText(s);
  const cleaned = s
    .replace(/^\(\s*([^)]*?)\s*(?:bps?|x|×|yrs?|years?)\s*\)$/i, "($1)")
    .replace(/\s*(?:bps?|x|×|yrs?|years?)\s*$/i, "")
    .trim();
  const parsed = parseFinancialNumber(cleaned);
  if (parsed === null || parsed.isZeroDash) return undefined;
  const numVal = Number(parsed.valueMicro) / 1_000_000;
  if (!Number.isFinite(numVal)) return undefined;
  return { value: numVal, isPct: isPct || parsed.isPercent, isBps: isBps || parsed.isBps, isMult, ccy: ccy ?? parsed.currency };
}

type FieldKey =
  | "unrestrictedCash"
  | "restrictedCash"
  | "grossCash"
  | "trappedCashPct"
  | "undrawnRevolver"
  | "availableLiquidity"
  | "pooledCashGross"
  | "pooledOverdrafts"
  | "netCashPool"
  | "shortTermDebt"
  | "liquidityCoverageX"
  | "fixedRateDebt"
  | "floatingRateDebt"
  | "grossDebt"
  | "payFixedSwapNotional"
  | "receiveFixedSwapNotional"
  | "netPayFixedSwapNotional"
  | "postSwapFixedDebt"
  | "postSwapFloatingDebt"
  | "preSwapFloatingPct"
  | "postSwapFixedPct"
  | "sofrRatePct"
  | "creditSpreadBps"
  | "allInFloatingRatePct"
  | "swapFixedRatePct"
  | "wacdPct"
  | "annualSwapCarry"
  | "swapAssetMtm"
  | "swapLiabilityMtm"
  | "netSwapMtm"
  | "csaThreshold"
  | "collateralReceivedHeld"
  | "collateralPosted"
  | "macaulayDurationYrs"
  | "modifiedDurationYrs"
  | "portfolioYieldPct"
  | "compoundingFreq"
  | "convexity"
  | "dv01"
  | "rateShock100BpsPct"
  | "interestSensitivity100Bps";

interface ExtractedField {
  value: number;
  rawIsPctFormat: boolean;
  rawIsPctLabel: boolean;
  rawIsBpsLabel: boolean;
  ref: TreasuryIrsCellRef;
  score: number;
}

const PCT_FIELDS = new Set<FieldKey>([
  "trappedCashPct",
  "preSwapFloatingPct",
  "postSwapFixedPct",
  "sofrRatePct",
  "allInFloatingRatePct",
  "swapFixedRatePct",
  "wacdPct",
  "portfolioYieldPct",
  "rateShock100BpsPct",
]);

const SCALAR_NON_MONEY_FIELDS = new Set<FieldKey>([
  ...PCT_FIELDS,
  "creditSpreadBps",
  "liquidityCoverageX",
  "macaulayDurationYrs",
  "modifiedDurationYrs",
  "compoundingFreq",
  "convexity",
]);

// RT138-16: Keep corporate balance-sheet-only labels (trappedCashPct, wacdPct) out of STRONG_TREASURY_ANCHORS so ordinary 10-Ks never false-trigger!
const STRONG_TREASURY_ANCHORS = new Set<FieldKey>([
  "payFixedSwapNotional",
  "receiveFixedSwapNotional",
  "netPayFixedSwapNotional",
  "postSwapFixedDebt",
  "postSwapFloatingDebt",
  "postSwapFixedPct",
  "preSwapFloatingPct",
  "sofrRatePct",
  "swapFixedRatePct",
  "annualSwapCarry",
  "swapAssetMtm",
  "swapLiabilityMtm",
  "netSwapMtm",
  "csaThreshold",
  "macaulayDurationYrs",
  "modifiedDurationYrs",
  "convexity",
  "dv01",
  "rateShock100BpsPct",
  "interestSensitivity100Bps",
  "pooledCashGross",
  "pooledOverdrafts",
  "netCashPool",
]);

function classifyTreasuryLabel(rawLabel: string): { key: FieldKey; priority: number; isBpsLabel: boolean } | null {
  const s = rawLabel.replace(/\s+/g, " ").trim();
  if (!s || s.length > 140) return null;
  const lower = s.toLowerCase();
  const isBpsLabel = !/\(\s*%\s*\)/.test(s) && /\(\s*bps?\s*\)|\b(?<!\+\d+\s)bps\b|\bbasis\s+points?\b/i.test(s.replace(/[+-]?\d+\s*bps?\b/gi, ""));
  const isPctHint = /%|\bpct\b|\bpercent(?:age)?\b|\bshare\b|\bratio\b/i.test(s);
  const isMoneyHint = MONEY_HINT_PAREN_RE.test(s) || /\b(?:dollars?|amount|notional|par|principal|balance|cash|debt|mtm|fair\s+value|market\s+value)\b/i.test(s);

  // Duration, DV01, Convexity & Rate Shocks (place first!)
  if (/\b(?:macaulay\s+duration|mac\.?\s*duration)\b/i.test(lower) && !MONEY_HINT_PAREN_RE.test(s)) {
    return { key: "macaulayDurationYrs", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:modified\s+duration|mod\.?\s*duration|effective\s+duration|portfolio\s+duration|debt\s+duration|swap\s+duration)\b/i.test(lower) && !MONEY_HINT_PAREN_RE.test(s)) {
    return { key: "modifiedDurationYrs", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:dv01|pv01|dollar\s+value\s+of\s+(?:a\s+)?(?:01|1\s*bp|basis\s+point)|interest\s+rate\s+delta)\b/i.test(lower)) {
    const isPortfolioDv01 = /\b(?:portfolio|total|net|aggregate|book)\b/i.test(lower);
    return { key: "dv01", priority: isPortfolioDv01 ? 12 : 8, isBpsLabel: false };
  }
  if (/\b(?:effective\s+convexity|bond\s+convexity|portfolio\s+convexity|swap\s+convexity|^convexity$)\b/i.test(lower) && !MONEY_HINT_PAREN_RE.test(s)) {
    return { key: "convexity", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:compounding\s+freq(?:uency)?|coupon\s+freq(?:uency)?|payments?\s+per\s+year)\b/i.test(lower)) {
    return { key: "compoundingFreq", priority: 9, isBpsLabel: false };
  }
  if (/\b(?:yield\s+to\s+maturity|portfolio\s+yield|debt\s+yield|ytm|discount\s+yield)\b/i.test(lower) && !MONEY_HINT_PAREN_RE.test(s)) {
    return { key: "portfolioYieldPct", priority: 9, isBpsLabel };
  }
  // RT138-16: Anchor shock/sensitivity labels strictly to +100 bps (never misclassify -100 bps or +200 bps shocks!)
  if (/(?:(?:\+\s*100|\b100)\s*bps?\s*(?:price|mtm|mv|value|parallel(?:\s+rate)?|rate\s+shock)\s*(?:impact|change|shock)?|parallel\s+rate\s+shock\s*\(\s*\+?100\s*bps?\s*\)|rate\s+shock\s+(?:impact\s*)?\(%\))/i.test(lower) && !/(?:-\s*100|[+-]?\s*(?:25|50|75|150|200|250|300)\s*bps?)/i.test(lower) && !MONEY_HINT_PAREN_RE.test(s)) {
    return { key: "rateShock100BpsPct", priority: 10, isBpsLabel };
  }
  if (/(?:(?:\+\s*100|\b100)\s*bps?\s*(?:annual\s+)?interest(?:\s+expense)?\s*(?:sensitivity|impact)|annual\s+interest\s+sensitivity\s*\(\s*\+?100\s*bps?\s*\)|floating\s+rate\s+sensitivity\s*(?:\(\s*\+?100\s*bps?\s*\))?$)/i.test(lower) && !/(?:-\s*100|[+-]?\s*(?:25|50|75|150|200|250|300)\s*bps?)/i.test(lower)) {
    return { key: "interestSensitivity100Bps", priority: 10, isBpsLabel: false };
  }

  // Interest Rate Swaps (IRS), SOFR Curve & CSA Collateral (RT138-16: handle "Pay-Fixed Rate Swap Notional" before rate keys!)
  if (/\b(?:net\s+pay[\s-]?fixed\s+(?:rate\s+)?(?:irs|swap)\s+notional|net\s+(?:irs|interest\s+rate\s+swap)\s+notional)\b/i.test(lower)) {
    return { key: "netPayFixedSwapNotional", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:pay[\s-]?fixed\s+(?:rate\s+)?(?:irs|swap)\s+notional|pay[\s-]?fixed\s+notional|fixed[\s-]?payer\s+swap\s+notional)\b/i.test(lower)) {
    return { key: "payFixedSwapNotional", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:receive[\s-]?fixed\s+(?:rate\s+)?(?:irs|swap)\s+notional|receive[\s-]?fixed\s+notional|fixed[\s-]?receiver\s+swap\s+notional)\b/i.test(lower)) {
    return { key: "receiveFixedSwapNotional", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:interest\s+rate\s+swap\s+notional|irs\s+notional)\b/i.test(lower) && !/\b(?:receive|gross|total\s+combined)\b/i.test(lower)) {
    return { key: "payFixedSwapNotional", priority: 8, isBpsLabel: false };
  }
  if (/\b(?:swap\s+asset\s+(?:fair\s+value|mtm)|irs\s+asset\s+(?:fair\s+value|mtm)|derivative\s+swap\s+assets?)\b/i.test(lower)) {
    return { key: "swapAssetMtm", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:swap\s+liability\s+(?:fair\s+value|mtm)|irs\s+liability\s+(?:fair\s+value|mtm)|derivative\s+swap\s+liabilit(?:y|ies))\b/i.test(lower)) {
    return { key: "swapLiabilityMtm", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:net\s+(?:irs|swap)\s+(?:mtm|fair\s+value|mark[\s-]?to[\s-]?market)|net\s+interest\s+rate\s+swap\s+(?:mtm|value))\b/i.test(lower)) {
    return { key: "netSwapMtm", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:annual(?:ized)?\s+(?:net\s+)?(?:irs|swap)\s+(?:carry|settlement|cash\s+flow)|net\s+swap\s+carry)\b/i.test(lower)) {
    return { key: "annualSwapCarry", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:csa\s+threshold|credit\s+support\s+annex\s+threshold|collateral\s+threshold)\b/i.test(lower)) {
    return { key: "csaThreshold", priority: 10, isBpsLabel: false };
  }
  // RT138-10: Separate Collateral Received/Held (against Swap Asset MtM) vs Collateral Posted (against Swap Liability MtM)!
  if (/\b(?:csa\s+collateral\s+(?:received|held)|collateral\s+(?:received|held)|margin\s+collateral\s+held)\b/i.test(lower)) {
    return { key: "collateralReceivedHeld", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:csa\s+collateral\s+posted|collateral\s+posted|margin\s+collateral\s+posted)\b/i.test(lower)) {
    return { key: "collateralPosted", priority: 10, isBpsLabel: false };
  }

  // Rates & Spreads (RT138-16: exclude notional/cap/asset/liability so "SOFR Rate Cap Notional" never matches sofrRatePct!)
  if (/\b(?:sofr\s+(?:benchmark\s+)?rate|term\s+sofr|euribor\s+rate|sonia\s+rate|benchmark\s+floating\s+rate|base\s+floating\s+rate)\b/i.test(lower) && !/\b(?:cap|floor|notional|swap|asset|liability|mtm)\b/i.test(lower) && !MONEY_HINT_PAREN_RE.test(s)) {
    return { key: "sofrRatePct", priority: 10, isBpsLabel };
  }
  if (/\b(?:credit\s+spread|applicable\s+margin|floating\s+spread|sofr\s+spread|borrowing\s+spread)\b/i.test(lower) && !/\b(?:notional|mtm|dv01|pv01)\b/i.test(lower) && !MONEY_HINT_PAREN_RE.test(s)) {
    return { key: "creditSpreadBps", priority: 10, isBpsLabel: true };
  }
  if (/\b(?:all[\s-]?in\s+floating\s+rate|effective\s+floating\s+rate|floating\s+debt\s+rate)\b/i.test(lower) && !/\b(?:notional|debt\s+balance)\b/i.test(lower) && !MONEY_HINT_PAREN_RE.test(s)) {
    return { key: "allInFloatingRatePct", priority: 10, isBpsLabel };
  }
  if (/\b(?:swap\s+fixed\s+rate|weighted[\s-]?average\s+swap\s+rate|irs\s+fixed\s+(?:leg\s+)?rate|pay[\s-]?fixed\s+rate)\b/i.test(lower) && !/\b(?:notional|swap\s+notional|payment|carry|mtm)\b/i.test(lower) && !MONEY_HINT_PAREN_RE.test(s)) {
    return { key: "swapFixedRatePct", priority: 10, isBpsLabel };
  }
  if (/\b(?:weighted[\s-]?average\s+cost\s+of\s+debt|wacd|blended\s+cost\s+of\s+debt|post[\s-]?swap\s+(?:effective\s+)?debt\s+rate)\b/i.test(lower) && !MONEY_HINT_PAREN_RE.test(s)) {
    return { key: "wacdPct", priority: 10, isBpsLabel };
  }

  // Post-Swap & Pre-Swap Fixed / Floating Mix
  if (/\b(?:post[\s-]?swap\s+fixed\s*(?:rate\s+)?(?:debt\s+)?(?:share|%|pct|ratio)|hedged\s+fixed\s*(?:share|%|pct)|fixed[\s-]?rate\s+debt\s+share\s*\(\s*post[\s-]?swap\s*\))\b/i.test(lower) && !MONEY_HINT_PAREN_RE.test(s)) {
    return { key: "postSwapFixedPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:pre[\s-]?swap\s+floating\s*(?:rate\s+)?(?:debt\s+)?(?:share|%|pct|ratio)|unhedged\s+floating\s*(?:share|%|pct))\b/i.test(lower) && !MONEY_HINT_PAREN_RE.test(s)) {
    return { key: "preSwapFloatingPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:post[\s-]?swap\s+fixed(?:[\s-]?rate)?\s+debt|effective\s+fixed(?:[\s-]?rate)?\s+debt|hedged\s+fixed\s+debt)\b/i.test(lower) && !isPctHint) {
    return { key: "postSwapFixedDebt", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:post[\s-]?swap\s+floating(?:[\s-]?rate)?\s+debt|unhedged\s+floating(?:[\s-]?rate)?\s+debt|net\s+floating(?:[\s-]?rate)?\s+debt)\b/i.test(lower) && !isPctHint) {
    return { key: "postSwapFloatingDebt", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:pre[\s-]?swap\s+fixed(?:[\s-]?rate)?\s+debt|fixed[\s-]?rate\s+debt)\b/i.test(lower) && !isPctHint) {
    return { key: "fixedRateDebt", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:pre[\s-]?swap\s+floating(?:[\s-]?rate)?\s+debt|floating[\s-]?rate\s+debt|variable[\s-]?rate\s+debt)\b/i.test(lower) && !isPctHint) {
    return { key: "floatingRateDebt", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:total\s+gross\s+debt|gross\s+debt|total\s+debt\s+principal|total\s+corporate\s+debt)\b/i.test(lower) && !isPctHint) {
    return { key: "grossDebt", priority: 9, isBpsLabel: false };
  }

  // Cash Pooling, Trapped Cash & Liquidity Headroom
  if (/\b(?:trapped\s+cash\s*(?:share|%|pct|ratio)|restricted\s+cash\s*(?:share|%|pct|ratio))\b/i.test(lower) && !MONEY_HINT_PAREN_RE.test(s)) {
    return { key: "trappedCashPct", priority: 10, isBpsLabel };
  }
  if (/\b(?:notional\s+(?:cash\s+)?pool\s+net(?:\s+position)?|net\s+(?:notional\s+)?cash\s+pool(?:\s+position)?|net\s+pooled\s+cash)\b/i.test(lower) && !isPctHint) {
    return { key: "netCashPool", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:gross\s+pooled\s+cash|pooled\s+cash\s+balances?|notional\s+pool\s+cash\s+balances?)\b/i.test(lower) && !isPctHint) {
    return { key: "pooledCashGross", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:pooled\s+overdrafts?|notional\s+pool\s+overdrafts?|cash\s+pool\s+overdrafts?)\b/i.test(lower) && !isPctHint) {
    return { key: "pooledOverdrafts", priority: 10, isBpsLabel: false };
  }
  // RT138-03: Check "Total Cash and Restricted Cash" BEFORE "Restricted Cash" so it maps to grossCash, NOT restrictedCash!
  if (/\b(?:total\s+gross\s+cash|gross\s+cash(?:\s+&\s+marketable)?|total\s+cash\s+and\s+restricted\s+cash)\b/i.test(lower) && !isPctHint) {
    return { key: "grossCash", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:unrestricted\s+cash(?:\s+and\s+equivalents)?|available\s+unrestricted\s+cash)\b/i.test(lower) && !isPctHint) {
    return { key: "unrestrictedCash", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:restricted\s+(?:\/|\s*or\s+)?trapped\s+cash|trapped\s+cash|restricted\s+cash)\b/i.test(lower) && !isPctHint) {
    return { key: "restrictedCash", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:undrawn\s+revolv(?:er|ing\s+credit)(?:\s+availability)?|revolver\s+availability|undrawn\s+credit\s+facility)\b/i.test(lower) && !isPctHint) {
    return { key: "undrawnRevolver", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:total\s+available\s+liquidity|net\s+available\s+liquidity|available\s+treasury\s+liquidity)\b/i.test(lower) && !isPctHint) {
    return { key: "availableLiquidity", priority: 10, isBpsLabel: false };
  }
  if (/\b(?:short[\s-]?term\s+debt(?:\s+maturities)?|commercial\s+paper\s*(?:&|and|\+)?\s*st\s+debt|near[\s-]?term\s+maturities)\b/i.test(lower) && !isPctHint) {
    return { key: "shortTermDebt", priority: 9, isBpsLabel: false };
  }
  if (/\b(?:short[\s-]?term\s+liquidity\s+coverage|cp\s+liquidity\s+coverage|treasury\s+liquidity\s+coverage)\b/i.test(lower) && !isMoneyHint) {
    return { key: "liquidityCoverageX", priority: 10, isBpsLabel: false };
  }

  return null;
}

const EXPLICIT_TREASURY_SHEET_RE =
  /(?:treasury|cash[\s_-]?pool|irs[\s_-]?hedge|interest[\s_-]?rate[\s_-]?swap|sofr|dv01|duration|convexity|debt[\s_-]?hedg|rate[\s_-]?risk)/i;

function isSummaryTotalRowLabel(label: string): boolean {
  const s = label.trim().toLowerCase();
  if (!s) return true;
  if (
    /^(?:total|grand\s+total|portfolio\s+total|book\s+total|debt\s+total|swap\s+total|subtotal|sum|check|reconciliation|weighted\s+average)\b/.test(s) ||
    /\btotals?\s*:?$/.test(s)
  ) {
    return true;
  }
  return false;
}

// RT138-14: Check IRS/Swap BEFORE SOFR so "SOFR IRS 2029" is classified as a Swap, NOT Floating Debt!
function classifyInstrumentType(raw: string): TreasuryInstrumentRow["instrumentType"] {
  const l = raw.toLowerCase();
  if (/pay[\s-]?fixed|payer\s+irs|payer\s+swap/.test(l)) return "PAY_FIXED_IRS";
  if (/receive[\s-]?fixed|receiver\s+irs|receiver\s+swap/.test(l)) return "RECEIVE_FIXED_IRS";
  if (/\b(?:cap|collar|swaption)\b/.test(l)) return "CAP";
  if (/\b(?:irs|interest[\s-]?rate[\s-]?swap|swap)\b/.test(l)) return "PAY_FIXED_IRS";
  if (/\b(?:float(?:ing)?|sofr|euribor|sonia|variable|revolver|term\s+loan|tlb|tla)\b/.test(l)) return "FLOATING_DEBT";
  if (/\b(?:fix(?:ed)?|senior\s+note|bond|debenture|mtn)\b/.test(l)) return "FIXED_DEBT";
  return "OTHER";
}

const EXCEL_ERR_RE = /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|GETTING_DATA|ERROR!)$/i;

function getCellValue(cell: XlsxCellModel): number | string | boolean | null | undefined {
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

function getCellError(cell: XlsxCellModel): string | undefined {
  const v = getCellValue(cell);
  if (typeof v === "string" && EXCEL_ERR_RE.test(v.trim())) return v.trim().toUpperCase();
  if (cell.rawType === "error") return typeof v === "string" && v.trim() ? v.trim() : "#ERROR!";
  if (cell.staleCheckStatus === "EVAL_ERROR") return typeof v === "string" && v.trim() ? v.trim() : "#ERROR!";
  return undefined;
}

function getNumericCell(cell: XlsxCellModel): { value: number; isPctFormat: boolean; isBpsFormat: boolean } | null {
  if (getCellError(cell) || cell.isZeroDash) return null;
  const v = getCellValue(cell);
  if (typeof v === "number" && Number.isFinite(v)) {
    const isPct = cell.isPercentFmt || Boolean(cell.numFmt && /%/.test(cell.numFmt));
    const isBps = Boolean(cell.isBpsFmt || (cell.numFmt && /\bbps?\b/i.test(cell.numFmt)));
    return { value: v, isPctFormat: isPct, isBpsFormat: isBps };
  }
  if (typeof v === "string") {
    const parsed = parseInlineNumericValue(v);
    if (parsed && Number.isFinite(parsed.value)) {
      return { value: parsed.value, isPctFormat: parsed.isPct, isBpsFormat: parsed.isBps };
    }
  }
  return null;
}

function normalizePctValue(
  rawVal: number,
  isPctFormat: boolean,
  isBpsLabel: boolean,
  rawStr?: string,
  cellIsBpsFormat = false,
): number {
  if (isPctFormat && !cellIsBpsFormat) {
    if (rawStr && /%/.test(rawStr)) return rawVal;
    return rawVal * 100;
  }
  if (cellIsBpsFormat || isBpsLabel) {
    if (rawStr && /%/.test(rawStr)) return rawVal;
    return rawVal / 100;
  }
  return rawVal;
}

function scoreSheetForTreasury(sheet: XlsxSheetModel): number {
  let score = EXPLICIT_TREASURY_SHEET_RE.test(sheet.name) ? 30 : 0;
  const seen = new Set<FieldKey>();
  for (const c of sheet.cells.values()) {
    const v = getCellValue(c);
    if (typeof v !== "string") continue;
    const cls = classifyTreasuryLabel(v);
    if (cls) seen.add(cls.key);
  }
  score += seen.size * 5;
  return score;
}

function extractInstrumentBookFromSheet(sheet: XlsxSheetModel, sheetScale: number): TreasuryInstrumentRow[] {
  const byRow = new Map<number, XlsxCellModel[]>();
  for (const c of sheet.cells.values()) {
    const list = byRow.get(c.row) ?? [];
    list.push(c);
    byRow.set(c.row, list);
  }
  const sortedRowNums = Array.from(byRow.keys()).sort((a, b) => a - b);

  type ColRole = "name" | "type" | "notional" | "rate" | "spread" | "mat" | "dur" | "dv01" | "mtm";
  const classifyCol = (h: string): { role: ColRole; scale: number; isBps: boolean } | null => {
    const s = h.replace(/\s+/g, " ").trim().toLowerCase();
    if (!s) return null;
    const isBps = /\bbps?\b|\bbasis\s+points?\b/.test(s);
    const inlineS = detectInlineScale(h);
    if (/^(?:instrument|tranche|facility|swap\s*id|debt\s*tranche|security|obligation|position)\b/.test(s)) {
      return { role: "name", scale: 0, isBps: false };
    }
    if (/^(?:type|instrument\s*type|category|leg|structure|rate\s*type)\b/.test(s)) {
      return { role: "type", scale: 0, isBps: false };
    }
    if (/\b(?:notional|par(?:\s*amount)?|principal|face\s*value)\b/.test(s)) {
      return { role: "notional", scale: inlineS, isBps: false };
    }
    if (/\b(?:coupon|fixed\s*rate|rate\s*\(%\)|interest\s*rate)\b/.test(s)) {
      return { role: "rate", scale: 0, isBps };
    }
    if (/\b(?:spread|margin)\b/.test(s)) {
      return { role: "spread", scale: 0, isBps: true };
    }
    if (/\b(?:maturity|tenor|wal|years?)\b/.test(s)) {
      return { role: "mat", scale: 0, isBps: false };
    }
    if (/\b(?:mod(?:ified)?\s*dur(?:ation)?|duration)\b/.test(s)) {
      return { role: "dur", scale: 0, isBps: false };
    }
    if (/\b(?:dv01|pv01)\b/.test(s)) {
      return { role: "dv01", scale: inlineS, isBps: false };
    }
    if (/\b(?:mtm|mark[\s-]?to[\s-]?market|fair\s*value)\b/.test(s)) {
      return { role: "mtm", scale: inlineS, isBps: false };
    }
    return null;
  };

  let headerRowNum = -1;
  let colMap = new Map<number, { role: ColRole; scale: number; isBps: boolean }>();
  for (const rNum of sortedRowNums) {
    const cells = (byRow.get(rNum) ?? []).slice().sort((a, b) => a.col - b.col);
    const cand = new Map<number, { role: ColRole; scale: number; isBps: boolean }>();
    const roles = new Set<ColRole>();
    for (const c of cells) {
      const v = getCellValue(c);
      if (typeof v !== "string") continue;
      const cls = classifyCol(v);
      if (cls && !roles.has(cls.role)) {
        cand.set(c.col, cls);
        roles.add(cls.role);
      }
    }
    if (roles.has("name") && roles.has("notional") && (roles.has("dur") || roles.has("dv01") || roles.has("mtm") || roles.has("rate")) && roles.size >= 3) {
      headerRowNum = rNum;
      colMap = cand;
      break;
    }
  }
  if (headerRowNum < 0) return [];

  let nameCol = -1;
  for (const [c, info] of colMap.entries()) {
    if (info.role === "name") {
      nameCol = c;
      break;
    }
  }
  if (nameCol < 0) return [];

  const rows: TreasuryInstrumentRow[] = [];
  let blankStreak = 0;
  for (const rNum of sortedRowNums) {
    if (rNum <= headerRowNum) continue;
    const cells = byRow.get(rNum) ?? [];
    const byCol = new Map<number, XlsxCellModel>();
    for (const c of cells) byCol.set(c.col, c);

    const nCell = byCol.get(nameCol);
    const nv = nCell ? getCellValue(nCell) : undefined;
    const nameStr = typeof nv === "string" ? nv.replace(/\s+/g, " ").trim() : "";
    if (!nameStr) {
      blankStreak++;
      if (blankStreak >= 2 && rows.length > 0) break;
      continue;
    }
    blankStreak = 0;
    if (isSummaryTotalRowLabel(nameStr)) {
      if (rows.length > 0) break;
      continue;
    }

    const rowObj: TreasuryInstrumentRow = { instrumentName: nameStr, row: rNum, refs: {} };
    let numHits = 0;
    for (const [col, info] of colMap.entries()) {
      if (info.role === "name") continue;
      const cell = byCol.get(col);
      if (!cell) continue;
      const cv = getCellValue(cell);
      if (info.role === "type") {
        if (typeof cv === "string" && cv.trim()) {
          rowObj.rawTypeLabel = cv.trim();
          rowObj.instrumentType = classifyInstrumentType(cv);
        }
        continue;
      }
      const num = getNumericCell(cell);
      if (!num) continue;
      numHits++;
      const rawStr = typeof cv === "string" ? cv : undefined;
      const ref: TreasuryIrsCellRef = { sheet: sheet.name, address: cell.address, label: `${nameStr} ${info.role}`, sourceKind: "xlsx" };
      const applyMoneyScale = (val: number, colScale: number): number => {
        const eff = colScale > 0 ? colScale : sheetScale;
        if (cell.inlineSuffixScaled || (rawStr && /\d\s*(?:T|B|Bn|M|MM|Mn|K)\b/i.test(rawStr))) return val;
        return val * eff;
      };
      switch (info.role) {
        case "notional":
          rowObj.notional = applyMoneyScale(num.value, info.scale);
          rowObj.refs!.notional = ref;
          break;
        case "rate":
          rowObj.couponOrFixedPct = normalizePctValue(num.value, num.isPctFormat, info.isBps, rawStr, num.isBpsFormat);
          rowObj.refs!.couponOrFixedPct = ref;
          break;
        case "spread":
          // RT138-02: Normalize "1.75%" string -> 175 bps, Excel 0.0175% -> 175 bps, plain 175 -> 175 bps!
          rowObj.spreadBps = rawStr && /%/.test(rawStr) ? num.value * 100 : num.isPctFormat ? num.value * 10000 : num.value;
          rowObj.refs!.spreadBps = ref;
          break;
        case "mat":
          rowObj.maturityYrs = num.value;
          rowObj.refs!.maturityYrs = ref;
          break;
        case "dur":
          rowObj.modDurationYrs = num.value;
          rowObj.refs!.modDurationYrs = ref;
          break;
        case "dv01":
          rowObj.dv01 = applyMoneyScale(num.value, info.scale > 0 ? info.scale : 1);
          rowObj.refs!.dv01 = ref;
          break;
        case "mtm":
          rowObj.mtmValue = applyMoneyScale(num.value, info.scale);
          rowObj.refs!.mtmValue = ref;
          break;
      }
    }
    // RT138-14: Fallback to instrumentName when Type column is generic ("OTHER")!
    if (!rowObj.instrumentType || rowObj.instrumentType === "OTHER") rowObj.instrumentType = classifyInstrumentType(nameStr);
    if (numHits >= 2) rows.push(rowObj);
    else if (rows.length > 0) break;
  }
  return rows;
}

function extractInstrumentBookFromPdf(pdfModel: PdfExtractionResult, docScale: number): TreasuryInstrumentRow[] {
  const results: TreasuryInstrumentRow[] = [];
  for (let tblIdx = 0; tblIdx < pdfModel.tables.length; tblIdx++) {
    const tbl = pdfModel.tables[tblIdx]!;
    if (!tbl.headers || tbl.headers.length < 3 || !tbl.rows || tbl.rows.length < 2) continue;
    type ColRole = "name" | "type" | "notional" | "rate" | "spread" | "mat" | "dur" | "dv01" | "mtm";
    const classify = (h: string): { role: ColRole; scale: number; isBps: boolean } | null => {
      const s = h.replace(/\s+/g, " ").trim().toLowerCase();
      const isBps = /\bbps?\b/.test(s);
      const scale = detectInlineScale(h);
      if (/^(?:instrument|tranche|facility|swap|security|obligation)\b/.test(s)) return { role: "name", scale: 0, isBps: false };
      if (/^(?:type|category|class|instrument\s*type|side|leg)\b/.test(s)) return { role: "type", scale: 0, isBps: false };
      if (/\b(?:notional|par|principal)\b/.test(s)) return { role: "notional", scale, isBps: false };
      if (/\b(?:coupon|fixed\s*rate|rate)\b/.test(s)) return { role: "rate", scale: 0, isBps };
      if (/\b(?:spread|margin)\b/.test(s)) return { role: "spread", scale: 0, isBps: true };
      if (/\b(?:maturity|tenor|years?)\b/.test(s)) return { role: "mat", scale: 0, isBps: false };
      if (/\b(?:mod(?:ified)?\s*dur(?:ation)?|duration)\b/.test(s)) return { role: "dur", scale: 0, isBps: false };
      if (/\b(?:dv01|pv01)\b/.test(s)) return { role: "dv01", scale, isBps: false };
      if (/\b(?:mtm|fair\s*value)\b/.test(s)) return { role: "mtm", scale, isBps: false };
      return null;
    };
    const roleByIdx = new Map<number, { role: ColRole; scale: number; isBps: boolean }>();
    const roles = new Set<ColRole>();
    tbl.headers.forEach((h, idx) => {
      const c = classify(h);
      if (c && !roles.has(c.role)) {
        roleByIdx.set(idx, c);
        roles.add(c.role);
      }
    });
    if (!roles.has("notional") || !(roles.has("dur") || roles.has("dv01") || roles.has("mtm") || roles.has("rate"))) continue;

    const firstHeaderIsLabel = roleByIdx.get(0)?.role === "name";
    const firstRowMinColIdx = tbl.rows.reduce((min, r) => {
      for (const c of r.cells) if (c.colIndex < min) min = c.colIndex;
      return min;
    }, Number.POSITIVE_INFINITY);
    const colOffset = firstHeaderIsLabel && firstRowMinColIdx === 0 ? 1 : 0;
    const tblScale = Math.max(docScale, Number(tbl.bannerScale) || 1);

    for (let rIdx = 0; rIdx < tbl.rows.length; rIdx++) {
      const r = tbl.rows[rIdx]!;
      if (r.isTotal || r.isSubtotal) continue;
      const nameStr = r.label.replace(/\s+/g, " ").trim();
      if (!nameStr || isSummaryTotalRowLabel(nameStr)) continue;
      const rowObj: TreasuryInstrumentRow = {
        instrumentName: nameStr,
        row: rIdx + 1,
        instrumentType: classifyInstrumentType(nameStr),
        refs: {},
      };
      let hits = 0;
      for (const cell of r.cells) {
        const info = roleByIdx.get(cell.colIndex + colOffset);
        if (!info || info.role === "name") continue;
        if (info.role === "type") {
          const t = cell.rawText.replace(/\s+/g, " ").trim();
          if (t) {
            rowObj.rawTypeLabel = t;
            const fromType = classifyInstrumentType(t);
            rowObj.instrumentType = fromType !== "OTHER" ? fromType : classifyInstrumentType(nameStr);
          }
          continue;
        }
        if (cell.parsed.isZeroDash || /^(?:[-–—]+|n\/a|na)$/i.test(cell.rawText.trim())) continue;
        const parsed = parseInlineNumericValue(cell.rawText);
        const rawVal = parsed ? parsed.value : Number(cell.parsed.valueMicro) / 1_000_000;
        // RT138-09: Honor explicit column header scale (`DV01 ($K)`) even when PDF table applied a $M banner scale!
        const scaledMoneyVal =
          info.scale > 0 && cell.scaleSource === "banner"
            ? rawVal * info.scale
            : cell.scaleSource !== "none"
              ? Number(cell.parsed.valueMicro) / 1_000_000
              : /\d\s*(?:T|B|Bn|M|MM|Mn|K)\b/i.test(cell.rawText)
                ? rawVal
                : rawVal * (info.scale > 0 ? info.scale : tblScale);
        if (!Number.isFinite(rawVal)) continue;
        hits++;
        const ref: TreasuryIrsCellRef = {
          sheet: `Page ${tbl.page}`,
          address: `T${tblIdx + 1}R${rIdx + 1}C${cell.colIndex + 1}`,
          label: `${nameStr} ${info.role}`,
          sourceKind: "pdf",
        };
        switch (info.role) {
          case "notional":
            rowObj.notional = scaledMoneyVal;
            rowObj.refs!.notional = ref;
            break;
          case "rate":
            rowObj.couponOrFixedPct = (info.isBps || parsed?.isBps) && !(parsed?.isPct) ? rawVal / 100 : rawVal;
            rowObj.refs!.couponOrFixedPct = ref;
            break;
          case "spread":
            // RT138-02: Convert "1.75%" -> 175 bps in PDF books!
            rowObj.spreadBps = parsed?.isPct || cell.parsed.isPercent ? rawVal * 100 : rawVal;
            rowObj.refs!.spreadBps = ref;
            break;
          case "mat":
            rowObj.maturityYrs = rawVal;
            rowObj.refs!.maturityYrs = ref;
            break;
          case "dur":
            rowObj.modDurationYrs = rawVal;
            rowObj.refs!.modDurationYrs = ref;
            break;
          case "dv01":
            rowObj.dv01 = info.scale > 0 ? scaledMoneyVal : rawVal;
            rowObj.refs!.dv01 = ref;
            break;
          case "mtm":
            rowObj.mtmValue = scaledMoneyVal;
            rowObj.refs!.mtmValue = ref;
            break;
        }
      }
      if (hits >= 2) results.push(rowObj);
    }
    if (results.length >= 2) break;
  }
  return results;
}

export function runTreasuryIrsDurationAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: TreasuryIrsAuditOptions = {},
): TreasuryIrsAuditReport {
  const rawMinFixedPct = options.minFixedPct !== undefined && Number.isFinite(options.minFixedPct) ? options.minFixedPct : 50.0;
  const rawMaxHedgePct = options.maxHedgePct !== undefined && Number.isFinite(options.maxHedgePct) ? options.maxHedgePct : 110.0;
  const minFixedPct = Math.min(rawMinFixedPct, rawMaxHedgePct);
  const maxHedgePct = Math.max(rawMinFixedPct, rawMaxHedgePct);
  const maxDurationYrs = options.maxDurationYrs !== undefined && Number.isFinite(options.maxDurationYrs) ? options.maxDurationYrs : 8.0;
  const maxTrappedCashPct = options.maxTrappedCashPct !== undefined && Number.isFinite(options.maxTrappedCashPct) ? options.maxTrappedCashPct : 25.0;
  const minLiquidityCov = options.minLiquidityCov !== undefined && Number.isFinite(options.minLiquidityCov) ? options.minLiquidityCov : 1.25;

  const evaluatedAtIso = new Date().toISOString();
  const warnings: string[] = [];
  if (rawMinFixedPct > rawMaxHedgePct) {
    warnings.push(
      `Inverted policy band supplied (minFixedPct ${rawMinFixedPct.toFixed(1)}% > maxHedgePct ${rawMaxHedgePct.toFixed(1)}%); normalized band to [${minFixedPct.toFixed(1)}%, ${maxHedgePct.toFixed(1)}%].`,
    );
  }
  const mergedFields = new Map<FieldKey, ExtractedField>();
  const currencyVotes = new Map<string, number>();
  const allEvalErrors: Array<{ sheet: string; address: string; error: string }> = [];
  let instrumentBook: TreasuryInstrumentRow[] = [];
  let primarySheetName = "Treasury & IRS";
  let sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Untitled Treasury Pack";
  let sourceKind: "xlsx" | "pdf" | "none" = "none";

  const addCurrencyVote = (ccy: string | undefined, weight = 1) => {
    if (!ccy) return;
    const u = ccy.toUpperCase();
    currencyVotes.set(u, (currencyVotes.get(u) ?? 0) + weight);
  };

  const upsertField = (key: FieldKey, ef: ExtractedField) => {
    const prev = mergedFields.get(key);
    if (!prev || ef.score > prev.score) mergedFields.set(key, ef);
  };

  const ingestXlsx = (wb: XlsxWorkbookModel) => {
    sourceKind = "xlsx";
    sourceName = wb.fileName;

    const scoredSheets = wb.sheets.map((s) => ({ sheet: s, score: scoreSheetForTreasury(s) }));
    const hasExplicitSheet = scoredSheets.some((x) => EXPLICIT_TREASURY_SHEET_RE.test(x.sheet.name));
    const candidateSheets = scoredSheets
      .filter((x) => (hasExplicitSheet ? EXPLICIT_TREASURY_SHEET_RE.test(x.sheet.name) || x.score >= 15 : x.score >= 10))
      .sort((a, b) => b.score - a.score);
    const sheetsToScan = candidateSheets.length > 0 ? candidateSheets : scoredSheets.filter((x) => x.score > 0);
    if (sheetsToScan[0]) primarySheetName = sheetsToScan[0].sheet.name;

    for (const { sheet, score: sheetScore } of sheetsToScan) {
      let sheetScale = 1;
      let sheetCcy: string | undefined;
      for (const c of sheet.cells.values()) {
        const cv = getCellValue(c);
        if (c.row <= 8 && typeof cv === "string") {
          const b = detectTreasuryBannerScale(cv);
          if (b.multiplier > sheetScale) sheetScale = b.multiplier;
          if (b.currency && !sheetCcy) sheetCcy = b.currency;
        }
        const cerr = getCellError(c);
        if (cerr) allEvalErrors.push({ sheet: sheet.name, address: c.address, error: cerr });
      }
      if (sheetCcy) addCurrencyVote(sheetCcy, 3);

      if (instrumentBook.length === 0) {
        const book = extractInstrumentBookFromSheet(sheet, sheetScale);
        if (book.length > 0) instrumentBook = book;
      }

      const byRow = new Map<number, XlsxCellModel[]>();
      for (const c of sheet.cells.values()) {
        const list = byRow.get(c.row) ?? [];
        list.push(c);
        byRow.set(c.row, list);
      }

      const noteCols = new Set<number>();
      for (const [colIdx, hdr] of sheet.headersByCol.entries()) {
        if (/^(?:note|notes|ref|refs|footnote|#|no\.?|id)$/i.test(hdr.trim())) noteCols.add(colIdx);
      }

      for (const cells of byRow.values()) {
        cells.sort((a, b) => a.col - b.col);
        for (let i = 0; i < cells.length; i++) {
          const labelCell = cells[i]!;
          const lv = getCellValue(labelCell);
          if (typeof lv !== "string") continue;
          const labelText = lv.replace(/\s+/g, " ").trim();
          const cls = classifyTreasuryLabel(labelText);
          if (!cls) continue;

          let valCell: XlsxCellModel | undefined;
          let numInfo: { value: number; isPctFormat: boolean; isBpsFormat: boolean } | null = null;
          for (let j = i + 1; j < cells.length; j++) {
            const cand = cells[j]!;
            if (noteCols.has(cand.col)) continue;
            // RT138-12: Parse text compounding frequency ("Annual", "Semi-Annual", "Quarterly", "Monthly")!
            if (cls.key === "compoundingFreq") {
              const cv = getCellValue(cand);
              if (typeof cv === "string") {
                const fl = cv.trim().toLowerCase();
                const freqMap: Record<string, number> = { annual: 1, annually: 1, "semi-annual": 2, semiannual: 2, "semi-annually": 2, quarterly: 4, monthly: 12, continuous: 0 };
                if (freqMap[fl] !== undefined) {
                  valCell = cand;
                  numInfo = { value: freqMap[fl]!, isPctFormat: false, isBpsFormat: false };
                  break;
                }
              }
            }
            // RT138-21: Do NOT skip a zero-dash ("—") in the current column and grab prior-year data!
            if (cand.isZeroDash || (typeof getCellValue(cand) === "string" && /^[-–—]+$/.test(String(getCellValue(cand)).trim()))) {
              break;
            }
            const parsed = getNumericCell(cand);
            if (!parsed) continue;
            valCell = cand;
            numInfo = parsed;
            break;
          }
          if (!valCell || !numInfo) continue;

          const vcv = getCellValue(valCell);
          const rawStr = typeof vcv === "string" ? vcv : undefined;
          const rowCcy =
            detectCurrencyFromText(labelText) ??
            (rawStr ? detectCurrencyFromText(rawStr) : undefined) ??
            (valCell.numFmt ? detectCurrencyFromText(valCell.numFmt) : undefined);
          if (rowCcy) addCurrencyVote(rowCcy, 2);

          let finalVal = numInfo.value;
          const isPctLabel = /%|\bpct\b|\bpercent\b/i.test(labelText);
          if (!SCALAR_NON_MONEY_FIELDS.has(cls.key)) {
            const inlineScale = detectInlineScale(labelText);
            const effScale = inlineScale > 0 ? inlineScale : cls.key === "dv01" ? 1 : sheetScale;
            if (!valCell.inlineSuffixScaled && !(rawStr && /\d\s*(?:T|B|Bn|M|MM|Mn|K)\b/i.test(rawStr))) {
              finalVal *= effScale;
            }
          } else if (PCT_FIELDS.has(cls.key)) {
            finalVal = normalizePctValue(numInfo.value, numInfo.isPctFormat, cls.isBpsLabel, rawStr, numInfo.isBpsFormat);
          } else if (cls.key === "creditSpreadBps") {
            // RT138-02: Fix "1.75%" string (1.75 * 100 = 175 bps) vs Excel 0.0175% (0.0175 * 10000 = 175 bps) vs "(%)" label!
            if (rawStr && /%/.test(rawStr)) finalVal = numInfo.value * 100;
            else if (numInfo.isPctFormat) finalVal = numInfo.value * 10000;
            else if (isPctLabel) finalVal = numInfo.value * 100;
          }

          upsertField(cls.key, {
            value: finalVal,
            rawIsPctFormat: numInfo.isPctFormat,
            rawIsPctLabel: /%|\bpct\b|\bpercent\b/i.test(labelText),
            rawIsBpsLabel: cls.isBpsLabel || numInfo.isBpsFormat,
            ref: { sheet: sheet.name, address: valCell.address, label: labelText, sourceKind: "xlsx" },
            score: sheetScore + cls.priority,
          });
        }
      }
    }
  };

  const ingestPdf = (pdf: PdfExtractionResult) => {
    sourceKind = "pdf";
    sourceName = pdf.fileName;
    primarySheetName = "Page 1";

    let docScale = 1;
    for (const tbl of pdf.tables) {
      const b = detectTreasuryBannerScale([tbl.title, tbl.bannerText ?? ""].join(" "));
      const tScale = Math.max(b.multiplier, Number(tbl.bannerScale) || 1);
      if (tScale > docScale) docScale = tScale;
      if (b.currency) addCurrencyVote(b.currency, 3);
    }

    instrumentBook = extractInstrumentBookFromPdf(pdf, docScale);

    for (let tblIdx = 0; tblIdx < pdf.tables.length; tblIdx++) {
      const tbl = pdf.tables[tblIdx]!;
      let tblScale = Math.max(docScale, Number(tbl.bannerScale) || 1);
      const tb = detectTreasuryBannerScale([tbl.title, tbl.bannerText ?? "", ...tbl.headers].join(" "));
      if (tb.multiplier > 1) tblScale = tb.multiplier;
      if (tb.currency) addCurrencyVote(tb.currency, 2);

      for (let rIdx = 0; rIdx < tbl.rows.length; rIdx++) {
        const r = tbl.rows[rIdx]!;
        const cls = classifyTreasuryLabel(r.label);
        if (!cls) continue;
        const firstCell = r.cells.find((c) => {
          if (c.parsed.isZeroDash || /^(?:[-–—]+|n\/a|na)$/i.test(c.rawText.trim())) return false;
          const p = parseInlineNumericValue(c.rawText);
          return p !== undefined || Number.isFinite(Number(c.parsed.valueMicro));
        });
        if (!firstCell) continue;
        const parsed = parseInlineNumericValue(firstCell.rawText);
        let val = parsed ? parsed.value : Number(firstCell.parsed.valueMicro) / 1_000_000;
        if (!Number.isFinite(val)) continue;
        const rowCcy = detectCurrencyFromText(r.label) ?? parsed?.ccy ?? firstCell.parsed.currency;
        if (rowCcy) addCurrencyVote(rowCcy, 2);

        const isPctLbl = /%|\bpct\b|\bpercent\b/i.test(r.label);
        if (!SCALAR_NON_MONEY_FIELDS.has(cls.key)) {
          const inlineScale = detectInlineScale(r.label);
          const effScale = inlineScale > 0 ? inlineScale : cls.key === "dv01" ? 1 : tblScale;
          // RT138-09: Honor explicit inline scale (`DV01 ($K)`) and raw DV01 override even when PDF applied a $M banner!
          if (inlineScale > 0 && firstCell.scaleSource === "banner") {
            val = (parsed ? parsed.value : Number(firstCell.parsed.displayedValueMicro) / 1_000_000) * inlineScale;
          } else if (cls.key === "dv01" && inlineScale === 0 && firstCell.scaleSource === "banner") {
            val = parsed ? parsed.value : Number(firstCell.parsed.displayedValueMicro) / 1_000_000;
          } else if (firstCell.scaleSource !== "none") {
            val = Number(firstCell.parsed.valueMicro) / 1_000_000;
          } else if (!(parsed && /\d\s*(?:T|B|Bn|M|MM|Mn|K)\b/i.test(firstCell.rawText))) {
            val *= effScale;
          }
        } else if (PCT_FIELDS.has(cls.key)) {
          const isCellPct = Boolean(parsed?.isPct || firstCell.parsed.isPercent);
          if ((cls.isBpsLabel || parsed?.isBps || firstCell.parsed.isBps) && !isCellPct) val = val / 100;
        } else if (cls.key === "creditSpreadBps") {
          // RT138-02: Convert "1.75%" -> 175 bps in PDF summary tables!
          if (parsed?.isPct || firstCell.parsed.isPercent || isPctLbl) val = val * 100;
        }
        upsertField(cls.key, {
          value: val,
          rawIsPctFormat: Boolean(parsed?.isPct || firstCell.parsed.isPercent),
          rawIsPctLabel: isPctLbl,
          rawIsBpsLabel: cls.isBpsLabel || Boolean(parsed?.isBps || firstCell.parsed.isBps),
          ref: { sheet: `Page ${tbl.page}`, address: `T${tblIdx + 1}R${rIdx + 1}C${firstCell.colIndex + 1}`, label: r.label, sourceKind: "pdf" },
          score: 20 + cls.priority,
        });
      }
    }

    // RT138-15: Also ingest structured narrative claims from PDF treasury memos / debt footnotes!
    for (let ni = 0; ni < pdf.narrativeClaims.length; ni++) {
      const nc = pdf.narrativeClaims[ni]!;
      if (nc.parsed.isZeroDash) continue;
      const cls = classifyTreasuryLabel(nc.label);
      if (!cls) continue;
      let val = Number(nc.parsed.valueMicro) / 1_000_000;
      if (!Number.isFinite(val)) continue;
      const rowCcy = detectCurrencyFromText(nc.label) ?? nc.parsed.currency;
      if (rowCcy) addCurrencyVote(rowCcy, 2);
      const isPctLbl = /%|\bpct\b|\bpercent\b/i.test(nc.label);
      if (PCT_FIELDS.has(cls.key) && (cls.isBpsLabel || nc.parsed.isBps) && !nc.parsed.isPercent) val = val / 100;
      else if (cls.key === "creditSpreadBps" && (nc.parsed.isPercent || isPctLbl)) val = val * 100;
      upsertField(cls.key, {
        value: val,
        rawIsPctFormat: nc.parsed.isPercent,
        rawIsPctLabel: isPctLbl,
        rawIsBpsLabel: cls.isBpsLabel || nc.parsed.isBps,
        ref: { sheet: `Page ${nc.page}`, address: `N${ni + 1}`, label: nc.label, sourceKind: "pdf" },
        score: 12 + cls.priority,
      });
    }
  };

  if (input.xlsxModel) ingestXlsx(input.xlsxModel);
  const hasStrongXlsx = Array.from(mergedFields.keys()).some((k) => STRONG_TREASURY_ANCHORS.has(k));
  const hasXlsxAnchors = (mergedFields.size >= 2 && hasStrongXlsx) || instrumentBook.length >= 2;
  if (!hasXlsxAnchors && input.pdfModel) {
    mergedFields.clear();
    currencyVotes.clear();
    allEvalErrors.length = 0;
    warnings.length = 0;
    instrumentBook = [];
    ingestPdf(input.pdfModel);
  } else if (hasXlsxAnchors && input.pdfModel) {
    warnings.push(`Audited primary XLSX workbook (${sourceName}); companion PDF (${input.pdfModel.fileName}) was not merged into scalar Treasury/IRS totals.`);
  }

  const hasStrongAnchor = Array.from(mergedFields.keys()).some((k) => STRONG_TREASURY_ANCHORS.has(k));
  const hasAnchorSignals =
    (mergedFields.size >= 2 && hasStrongAnchor) ||
    instrumentBook.length >= 2 ||
    (hasStrongAnchor && allEvalErrors.length > 0);

  let currency = options.currency?.trim().toUpperCase() || "";
  if (!currency) {
    let bestCcy = "USD";
    let bestVotes = 0;
    for (const [ccy, votes] of currencyVotes.entries()) {
      if (votes > bestVotes) {
        bestVotes = votes;
        bestCcy = ccy;
      }
    }
    currency = bestCcy;
  }

  if (!hasAnchorSignals) {
    warnings.push(
      "No Institutional Corporate Treasury Cash Pooling, Interest Rate Swap (IRS) / SOFR Curve, Fixed-vs-Floating Debt Hedging, Modified Duration, or DV01/Convexity anchors were detected.",
    );
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, instrumentCount: 0, treasuryScore: 0, treasuryGrade: "F" },
      checks: [],
      instrumentBook: [],
      warnings,
    };
  }

  const getVal = (k: FieldKey): number | undefined => mergedFields.get(k)?.value;
  const getRef = (k: FieldKey): TreasuryIrsCellRef[] => {
    const f = mergedFields.get(k);
    return f ? [f.ref] : [];
  };
  const dedupeRefs = (refs: TreasuryIrsCellRef[]): TreasuryIrsCellRef[] => {
    const seen = new Set<string>();
    const out: TreasuryIrsCellRef[] = [];
    for (const r of refs) {
      const k = `${r.sourceKind ?? "xlsx"}:${r.sheet}!${r.address}`;
      if (!seen.has(k)) {
        seen.add(k);
        out.push(r);
      }
    }
    return out;
  };

  const checks: TreasuryIrsAuditCheck[] = [];
  let seq = 0;
  let criticalBreach = false;
  const pushCheck = (
    kind: TreasuryIrsCheckKind,
    category: string,
    title: string,
    unit: TreasuryIrsAuditCheck["unit"],
    status: "PASS" | "WARNING" | "FAIL",
    detail: string,
    refs: TreasuryIrsCellRef[],
    expectedValue?: number,
    actualValue?: number,
    isCritical = false,
  ) => {
    seq++;
    if (status === "FAIL" && isCritical) criticalBreach = true;
    const variance =
      expectedValue !== undefined && actualValue !== undefined && Number.isFinite(expectedValue) && Number.isFinite(actualValue)
        ? actualValue - expectedValue
        : undefined;
    checks.push({
      id: `TR-${String(seq).padStart(2, "0")}`,
      kind,
      sheetName: refs[0]?.sheet ?? primarySheetName,
      category,
      title,
      expectedValue,
      actualValue,
      variance,
      unit,
      currency,
      status,
      severity: status === "PASS" ? "GREEN" : status === "WARNING" ? "AMBER" : "RED",
      detail,
      refs: dedupeRefs(refs),
    });
  };

  // 0. Formula Integrity Gate
  if (allEvalErrors.length > 0) {
    const first = allEvalErrors.slice(0, 6);
    pushCheck(
      "TREASURY_EVAL_ERROR",
      "Formula Integrity Gate",
      "Spreadsheet Formula Error Gate (Zero #DIV/0! / #VALUE! / #REF!)",
      "MULT",
      "FAIL",
      `Detected ${allEvalErrors.length} spreadsheet formula evaluation error(s) on Treasury / IRS sheet(s): ${first.map((e) => `${e.sheet}!${e.address} (${e.error})`).join(", ")}.`,
      first.map((e) => ({ sheet: e.sheet, address: e.address, label: e.error, sourceKind: "xlsx" })),
      0,
      allEvalErrors.length,
      true,
    );
  }

  const unrestrictedCash = getVal("unrestrictedCash");
  const restrictedCash = getVal("restrictedCash");
  const grossCash = getVal("grossCash");
  const trappedCashPct = getVal("trappedCashPct");
  const undrawnRevolver = getVal("undrawnRevolver");
  const availableLiquidity = getVal("availableLiquidity");
  const pooledCashGross = getVal("pooledCashGross");
  const pooledOverdrafts = getVal("pooledOverdrafts");
  const netCashPool = getVal("netCashPool");
  const shortTermDebt = getVal("shortTermDebt");
  const liquidityCoverageX = getVal("liquidityCoverageX");

  const fixedRateDebt = getVal("fixedRateDebt");
  const floatingRateDebt = getVal("floatingRateDebt");
  const grossDebt = getVal("grossDebt");
  const payFixedSwapNotional = getVal("payFixedSwapNotional");
  const receiveFixedSwapNotional = getVal("receiveFixedSwapNotional");
  const netPayFixedSwapNotional = getVal("netPayFixedSwapNotional");
  const postSwapFixedDebt = getVal("postSwapFixedDebt");
  const postSwapFloatingDebt = getVal("postSwapFloatingDebt");
  const preSwapFloatingPct = getVal("preSwapFloatingPct");
  const postSwapFixedPct = getVal("postSwapFixedPct");
  const sofrRatePct = getVal("sofrRatePct");
  const creditSpreadBps = getVal("creditSpreadBps");
  const allInFloatingRatePct = getVal("allInFloatingRatePct");
  const swapFixedRatePct = getVal("swapFixedRatePct");
  const wacdPct = getVal("wacdPct");
  const annualSwapCarry = getVal("annualSwapCarry");
  const swapAssetMtm = getVal("swapAssetMtm");
  const swapLiabilityMtm = getVal("swapLiabilityMtm");
  const netSwapMtm = getVal("netSwapMtm");
  const csaThreshold = getVal("csaThreshold");
  const collateralReceivedHeld = getVal("collateralReceivedHeld");
  const collateralPosted = getVal("collateralPosted");

  const macaulayDurationYrs = getVal("macaulayDurationYrs");
  const modifiedDurationYrs = getVal("modifiedDurationYrs");
  const portfolioYieldPct = getVal("portfolioYieldPct");
  const rawCompoundingFreq = getVal("compoundingFreq");
  const compoundingFreq = rawCompoundingFreq ?? 2;
  const convexity = getVal("convexity");
  const dv01 = getVal("dv01");
  const rateShock100BpsPct = getVal("rateShock100BpsPct");
  const interestSensitivity100Bps = getVal("interestSensitivity100Bps");

  const scaleAnchor = Math.max(Math.abs(grossDebt ?? 0), Math.abs(grossCash ?? 0), Math.abs(availableLiquidity ?? 0), 1);
  const moneyTol =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : Math.max(1000, scaleAnchor * 0.001);
  const pctTol = 0.06;

  // RT138-11: Explicit non-negative guards for cash, debt, duration & CSA balances
  const nonNegChecks: Array<[FieldKey, string, number | undefined, TreasuryIrsCheckKind, TreasuryIrsAuditCheck["unit"]]> = [
    ["unrestrictedCash", "Unrestricted Cash", unrestrictedCash, "TREASURY_CASH_POOL", "MONEY"],
    ["restrictedCash", "Restricted Cash", restrictedCash, "TREASURY_CASH_POOL", "MONEY"],
    ["grossCash", "Total Gross Cash", grossCash, "TREASURY_CASH_POOL", "MONEY"],
    ["shortTermDebt", "Short-Term Debt Maturities", shortTermDebt, "TREASURY_CASH_POOL", "MONEY"],
    ["fixedRateDebt", "Fixed-Rate Debt", fixedRateDebt, "TREASURY_IRS_HEDGE", "MONEY"],
    ["floatingRateDebt", "Floating-Rate Debt", floatingRateDebt, "TREASURY_IRS_HEDGE", "MONEY"],
    ["grossDebt", "Total Gross Debt", grossDebt, "TREASURY_IRS_HEDGE", "MONEY"],
    ["swapAssetMtm", "Swap Asset Fair Value", swapAssetMtm, "TREASURY_IRS_HEDGE", "MONEY"],
    ["csaThreshold", "CSA Threshold", csaThreshold, "TREASURY_IRS_HEDGE", "MONEY"],
    ["collateralReceivedHeld", "CSA Collateral Held", collateralReceivedHeld, "TREASURY_IRS_HEDGE", "MONEY"],
    ["collateralPosted", "CSA Collateral Posted", collateralPosted, "TREASURY_IRS_HEDGE", "MONEY"],
    ["macaulayDurationYrs", "Macaulay Duration", macaulayDurationYrs, "TREASURY_DURATION_DV01", "YRS"],
    ["modifiedDurationYrs", "Modified Duration", modifiedDurationYrs, "TREASURY_DURATION_DV01", "YRS"],
  ];
  for (const [k, lbl, v, ck, unit] of nonNegChecks) {
    if (v !== undefined && v < 0) {
      pushCheck(
        ck,
        "Input Sign & Domain Integrity",
        `Non-Negative Domain Guard (${lbl})`,
        unit,
        "FAIL",
        `${lbl} is reported as negative (${formatTreasuryVal(v, unit, currency)}), violating institutional domain constraints.`,
        getRef(k),
        0,
        v,
        true,
      );
    }
  }

  // ── 1. Global Cash Pooling, Trapped Cash & Liquidity Coverage ──
  const resolvedGrossCash = grossCash ?? (unrestrictedCash !== undefined && restrictedCash !== undefined ? unrestrictedCash + restrictedCash : undefined);
  if (unrestrictedCash !== undefined && restrictedCash !== undefined && grossCash !== undefined) {
    const exp = unrestrictedCash + restrictedCash;
    const diff = Math.abs(grossCash - exp);
    pushCheck(
      "TREASURY_CASH_POOL",
      "Cash Pooling & Liquidity",
      "Gross Cash Identity (Unrestricted + Restricted Cash)",
      "MONEY",
      diff <= moneyTol ? "PASS" : "FAIL",
      `Expected Gross Cash ${formatTreasuryMoney(exp, currency)} (${formatTreasuryMoney(unrestrictedCash, currency)} + ${formatTreasuryMoney(restrictedCash, currency)}) vs Reported ${formatTreasuryMoney(grossCash, currency)}.`,
      [...getRef("unrestrictedCash"), ...getRef("restrictedCash"), ...getRef("grossCash")],
      exp,
      grossCash,
      diff > moneyTol * 5,
    );
  }

  const resolvedAvailLiq =
    availableLiquidity ?? (unrestrictedCash !== undefined && undrawnRevolver !== undefined ? unrestrictedCash + undrawnRevolver : undefined);
  if (unrestrictedCash !== undefined && undrawnRevolver !== undefined && availableLiquidity !== undefined) {
    const exp = unrestrictedCash + undrawnRevolver;
    const diff = Math.abs(availableLiquidity - exp);
    pushCheck(
      "TREASURY_CASH_POOL",
      "Cash Pooling & Liquidity",
      "Available Liquidity Bridge (Unrestricted Cash + Undrawn Revolver)",
      "MONEY",
      diff <= moneyTol ? "PASS" : "FAIL",
      `Expected Available Liquidity ${formatTreasuryMoney(exp, currency)} (${formatTreasuryMoney(unrestrictedCash, currency)} + ${formatTreasuryMoney(undrawnRevolver, currency)}) vs Reported ${formatTreasuryMoney(availableLiquidity, currency)}.`,
      [...getRef("unrestrictedCash"), ...getRef("undrawnRevolver"), ...getRef("availableLiquidity")],
      exp,
      availableLiquidity,
      diff > moneyTol * 5,
    );
  }

  let resolvedTrappedPct = trappedCashPct;
  if (restrictedCash !== undefined && restrictedCash > 0 && resolvedGrossCash !== undefined && resolvedGrossCash <= 0) {
    pushCheck(
      "TREASURY_CASH_POOL",
      "Cash Pooling & Liquidity",
      "Trapped Cash Denominator Guard (Gross Cash > 0)",
      "MONEY",
      "FAIL",
      `Restricted Cash (${formatTreasuryMoney(restrictedCash, currency)}) is positive while Gross Cash (${formatTreasuryMoney(resolvedGrossCash, currency)}) is zero or negative.`,
      [...getRef("restrictedCash"), ...getRef("grossCash")],
      restrictedCash,
      resolvedGrossCash,
      true,
    );
  } else if (restrictedCash !== undefined && resolvedGrossCash !== undefined && resolvedGrossCash > 0) {
    const expTrapped = (restrictedCash / resolvedGrossCash) * 100;
    if (trappedCashPct !== undefined) {
      const diff = Math.abs(trappedCashPct - expTrapped);
      pushCheck(
        "TREASURY_CASH_POOL",
        "Cash Pooling & Liquidity",
        "Trapped / Restricted Cash Share Proof",
        "PCT",
        diff <= pctTol ? "PASS" : "FAIL",
        `Expected Trapped Cash ${expTrapped.toFixed(2)}% (${formatTreasuryMoney(restrictedCash, currency)} / ${formatTreasuryMoney(resolvedGrossCash, currency)}) vs Reported ${trappedCashPct.toFixed(2)}%.`,
        [...getRef("restrictedCash"), ...getRef("grossCash"), ...getRef("trappedCashPct")],
        expTrapped,
        trappedCashPct,
        diff > 0.5,
      );
    } else {
      resolvedTrappedPct = expTrapped;
    }
  }
  if (resolvedTrappedPct !== undefined) {
    const severe = resolvedTrappedPct > 50;
    const status = severe ? "FAIL" : resolvedTrappedPct > maxTrappedCashPct ? "WARNING" : "PASS";
    pushCheck(
      "TREASURY_CASH_POOL",
      "Cash Pooling & Liquidity",
      `Trapped Cash Concentration Cap (<= ${maxTrappedCashPct.toFixed(1)}%)`,
      "PCT",
      status,
      `Trapped / Restricted Cash is ${resolvedTrappedPct.toFixed(2)}% of Gross Cash vs treasury cap ${maxTrappedCashPct.toFixed(1)}% (CRITICAL FAIL > 50%).`,
      getRef("trappedCashPct").length > 0 ? getRef("trappedCashPct") : [...getRef("restrictedCash"), ...getRef("grossCash")],
      maxTrappedCashPct,
      resolvedTrappedPct,
      severe,
    );
  }

  if (pooledCashGross !== undefined && pooledOverdrafts !== undefined && netCashPool !== undefined) {
    const expNet = pooledCashGross - Math.abs(pooledOverdrafts);
    const diff = Math.abs(netCashPool - expNet);
    pushCheck(
      "TREASURY_CASH_POOL",
      "Cash Pooling & Liquidity",
      "Notional Cash Pool Net Position (Pooled Cash − Overdrafts)",
      "MONEY",
      diff <= moneyTol ? "PASS" : "FAIL",
      `Expected Net Cash Pool ${formatTreasuryMoney(expNet, currency)} (${formatTreasuryMoney(pooledCashGross, currency)} − ${formatTreasuryMoney(Math.abs(pooledOverdrafts), currency)}) vs Reported ${formatTreasuryMoney(netCashPool, currency)}.`,
      [...getRef("pooledCashGross"), ...getRef("pooledOverdrafts"), ...getRef("netCashPool")],
      expNet,
      netCashPool,
      diff > moneyTol * 5,
    );
  }

  let resolvedLiqCov = liquidityCoverageX;
  if (liquidityCoverageX !== undefined && shortTermDebt !== undefined && shortTermDebt <= 0) {
    pushCheck(
      "TREASURY_CASH_POOL",
      "Cash Pooling & Liquidity",
      "Short-Term Debt Coverage Denominator Guard (Short-Term Debt > 0)",
      "MONEY",
      "FAIL",
      `Liquidity Coverage (${liquidityCoverageX.toFixed(2)}x) is reported while Short-Term Debt Maturities (${formatTreasuryMoney(shortTermDebt, currency)}) is zero or negative.`,
      [...getRef("liquidityCoverageX"), ...getRef("shortTermDebt")],
      1,
      shortTermDebt,
      true,
    );
  } else if (resolvedAvailLiq !== undefined && shortTermDebt !== undefined && shortTermDebt > 0) {
    const expCov = resolvedAvailLiq / shortTermDebt;
    if (liquidityCoverageX !== undefined) {
      const diff = Math.abs(liquidityCoverageX - expCov);
      pushCheck(
        "TREASURY_CASH_POOL",
        "Cash Pooling & Liquidity",
        "Short-Term Debt / CP Liquidity Coverage Proof",
        "MULT",
        diff <= 0.03 ? "PASS" : "FAIL",
        `Expected Liquidity Coverage ${expCov.toFixed(2)}x (${formatTreasuryMoney(resolvedAvailLiq, currency)} / ${formatTreasuryMoney(shortTermDebt, currency)}) vs Reported ${liquidityCoverageX.toFixed(2)}x.`,
        [...getRef("availableLiquidity"), ...getRef("shortTermDebt"), ...getRef("liquidityCoverageX")],
        expCov,
        liquidityCoverageX,
        diff > 0.15,
      );
    } else {
      resolvedLiqCov = expCov;
    }
  }
  if (resolvedLiqCov !== undefined) {
    const critical = resolvedLiqCov < 1.0;
    const status = critical ? "FAIL" : resolvedLiqCov < minLiquidityCov ? "WARNING" : "PASS";
    pushCheck(
      "TREASURY_CASH_POOL",
      "Cash Pooling & Liquidity",
      `Short-Term Maturity Liquidity Coverage Floor (>= ${minLiquidityCov.toFixed(2)}x)`,
      "MULT",
      status,
      `Available Liquidity covers ${resolvedLiqCov.toFixed(2)}x of Short-Term Debt / CP maturities vs policy floor ${minLiquidityCov.toFixed(2)}x (CRITICAL FAIL < 1.00x).`,
      getRef("liquidityCoverageX").length > 0 ? getRef("liquidityCoverageX") : [...getRef("availableLiquidity"), ...getRef("shortTermDebt")],
      minLiquidityCov,
      resolvedLiqCov,
      critical,
    );
  }

  // ── 2. Fixed-vs-Floating Debt Mix, IRS Hedge Ratio & SOFR Curve Carry ──
  const resolvedGrossDebt = grossDebt ?? (fixedRateDebt !== undefined && floatingRateDebt !== undefined ? fixedRateDebt + floatingRateDebt : undefined);
  if (fixedRateDebt !== undefined && floatingRateDebt !== undefined && grossDebt !== undefined) {
    const exp = fixedRateDebt + floatingRateDebt;
    const diff = Math.abs(grossDebt - exp);
    pushCheck(
      "TREASURY_IRS_HEDGE",
      "Fixed/Floating Debt & IRS Hedging",
      "Gross Debt Composition (Fixed-Rate + Floating-Rate Debt)",
      "MONEY",
      diff <= moneyTol ? "PASS" : "FAIL",
      `Expected Gross Debt ${formatTreasuryMoney(exp, currency)} (Fixed ${formatTreasuryMoney(fixedRateDebt, currency)} + Floating ${formatTreasuryMoney(floatingRateDebt, currency)}) vs Reported ${formatTreasuryMoney(grossDebt, currency)}.`,
      [...getRef("fixedRateDebt"), ...getRef("floatingRateDebt"), ...getRef("grossDebt")],
      exp,
      grossDebt,
      diff > moneyTol * 5,
    );
  }

  const absReceiveFixed = receiveFixedSwapNotional !== undefined ? Math.abs(receiveFixedSwapNotional) : undefined;
  const resolvedNetPayFixed =
    netPayFixedSwapNotional ??
    (payFixedSwapNotional !== undefined
      ? payFixedSwapNotional - (absReceiveFixed ?? 0)
      : absReceiveFixed !== undefined
        ? -absReceiveFixed
        : undefined);
  if (payFixedSwapNotional !== undefined && absReceiveFixed !== undefined && netPayFixedSwapNotional !== undefined) {
    const expNet = payFixedSwapNotional - absReceiveFixed;
    const diff = Math.abs(netPayFixedSwapNotional - expNet);
    pushCheck(
      "TREASURY_IRS_HEDGE",
      "Fixed/Floating Debt & IRS Hedging",
      "Net Pay-Fixed Swap Notional (Pay-Fixed − Receive-Fixed)",
      "MONEY",
      diff <= moneyTol ? "PASS" : "FAIL",
      `Expected Net Pay-Fixed IRS Notional ${formatTreasuryMoney(expNet, currency)} (${formatTreasuryMoney(payFixedSwapNotional, currency)} − ${formatTreasuryMoney(absReceiveFixed, currency)}) vs Reported ${formatTreasuryMoney(netPayFixedSwapNotional, currency)}.`,
      [...getRef("payFixedSwapNotional"), ...getRef("receiveFixedSwapNotional"), ...getRef("netPayFixedSwapNotional")],
      expNet,
      netPayFixedSwapNotional,
      diff > moneyTol * 5,
    );
  }

  // RT138-22: Pre-Swap Floating Debt Share Proof
  if (floatingRateDebt !== undefined && resolvedGrossDebt !== undefined && resolvedGrossDebt > 0 && preSwapFloatingPct !== undefined) {
    const expPreFloat = (floatingRateDebt / resolvedGrossDebt) * 100;
    const diff = Math.abs(preSwapFloatingPct - expPreFloat);
    pushCheck(
      "TREASURY_IRS_HEDGE",
      "Fixed/Floating Debt & IRS Hedging",
      "Pre-Swap Floating Debt Share Proof",
      "PCT",
      diff <= pctTol ? "PASS" : "FAIL",
      `Expected Pre-Swap Floating Share ${expPreFloat.toFixed(2)}% (${formatTreasuryMoney(floatingRateDebt, currency)} / ${formatTreasuryMoney(resolvedGrossDebt, currency)}) vs Reported ${preSwapFloatingPct.toFixed(2)}%.`,
      [...getRef("floatingRateDebt"), ...getRef("grossDebt"), ...getRef("preSwapFloatingPct")],
      expPreFloat,
      preSwapFloatingPct,
      diff > 0.5,
    );
  }

  const resolvedPostSwapFixed =
    postSwapFixedDebt ??
    (fixedRateDebt !== undefined && resolvedNetPayFixed !== undefined ? fixedRateDebt + resolvedNetPayFixed : fixedRateDebt);
  const resolvedPostSwapFloating =
    postSwapFloatingDebt ??
    (floatingRateDebt !== undefined && resolvedNetPayFixed !== undefined ? floatingRateDebt - resolvedNetPayFixed : floatingRateDebt);

  if (fixedRateDebt !== undefined && resolvedNetPayFixed !== undefined && postSwapFixedDebt !== undefined) {
    const exp = fixedRateDebt + resolvedNetPayFixed;
    const diff = Math.abs(postSwapFixedDebt - exp);
    pushCheck(
      "TREASURY_IRS_HEDGE",
      "Fixed/Floating Debt & IRS Hedging",
      "Post-Swap Fixed Debt Bridge (Fixed Debt + Net Pay-Fixed IRS)",
      "MONEY",
      diff <= moneyTol ? "PASS" : "FAIL",
      `Expected Post-Swap Fixed Debt ${formatTreasuryMoney(exp, currency)} (${formatTreasuryMoney(fixedRateDebt, currency)} + ${formatTreasuryMoney(resolvedNetPayFixed, currency)}) vs Reported ${formatTreasuryMoney(postSwapFixedDebt, currency)}.`,
      [...getRef("fixedRateDebt"), ...getRef("payFixedSwapNotional"), ...getRef("netPayFixedSwapNotional"), ...getRef("postSwapFixedDebt")],
      exp,
      postSwapFixedDebt,
      diff > moneyTol * 5,
    );
  }

  if (floatingRateDebt !== undefined && resolvedNetPayFixed !== undefined && postSwapFloatingDebt !== undefined) {
    const exp = floatingRateDebt - resolvedNetPayFixed;
    const diff = Math.abs(postSwapFloatingDebt - exp);
    pushCheck(
      "TREASURY_IRS_HEDGE",
      "Fixed/Floating Debt & IRS Hedging",
      "Post-Swap Floating Debt Bridge (Floating Debt − Net Pay-Fixed IRS)",
      "MONEY",
      diff <= moneyTol ? "PASS" : "FAIL",
      `Expected Post-Swap Floating Debt ${formatTreasuryMoney(exp, currency)} (${formatTreasuryMoney(floatingRateDebt, currency)} − ${formatTreasuryMoney(resolvedNetPayFixed, currency)}) vs Reported ${formatTreasuryMoney(postSwapFloatingDebt, currency)}.`,
      [...getRef("floatingRateDebt"), ...getRef("payFixedSwapNotional"), ...getRef("netPayFixedSwapNotional"), ...getRef("postSwapFloatingDebt")],
      exp,
      postSwapFloatingDebt,
      diff > moneyTol * 5,
    );
  }

  let resolvedPostSwapFixedPct = postSwapFixedPct;
  if (postSwapFixedPct !== undefined && resolvedGrossDebt !== undefined && resolvedGrossDebt <= 0) {
    pushCheck(
      "TREASURY_IRS_HEDGE",
      "Fixed/Floating Debt & IRS Hedging",
      "Post-Swap Fixed Share Denominator Guard (Gross Debt > 0)",
      "MONEY",
      "FAIL",
      `Post-Swap Fixed Share (${postSwapFixedPct.toFixed(2)}%) is reported while Gross Debt (${formatTreasuryMoney(resolvedGrossDebt, currency)}) is zero or negative.`,
      [...getRef("postSwapFixedPct"), ...getRef("grossDebt")],
      1,
      resolvedGrossDebt,
      true,
    );
  } else if (resolvedPostSwapFixed !== undefined && resolvedGrossDebt !== undefined && resolvedGrossDebt > 0) {
    const expPct = (resolvedPostSwapFixed / resolvedGrossDebt) * 100;
    if (postSwapFixedPct !== undefined) {
      const diff = Math.abs(postSwapFixedPct - expPct);
      pushCheck(
        "TREASURY_IRS_HEDGE",
        "Fixed/Floating Debt & IRS Hedging",
        "Post-Swap Fixed Debt Share Proof",
        "PCT",
        diff <= pctTol ? "PASS" : "FAIL",
        `Expected Post-Swap Fixed Share ${expPct.toFixed(2)}% (${formatTreasuryMoney(resolvedPostSwapFixed, currency)} / ${formatTreasuryMoney(resolvedGrossDebt, currency)}) vs Reported ${postSwapFixedPct.toFixed(2)}%.`,
        [...getRef("postSwapFixedDebt"), ...getRef("grossDebt"), ...getRef("postSwapFixedPct")],
        expPct,
        postSwapFixedPct,
        diff > 0.5,
      );
    } else {
      resolvedPostSwapFixedPct = expPct;
    }
  }

  if (resolvedPostSwapFixedPct !== undefined) {
    const overHedged = resolvedPostSwapFixedPct > maxHedgePct;
    const severelyUnderHedged = resolvedPostSwapFixedPct < Math.min(25, minFixedPct);
    const status = overHedged || severelyUnderHedged ? "FAIL" : resolvedPostSwapFixedPct < minFixedPct ? "WARNING" : "PASS";
    pushCheck(
      "TREASURY_IRS_HEDGE",
      "Fixed/Floating Debt & IRS Hedging",
      `Post-Swap Fixed Debt Policy Band (${minFixedPct.toFixed(0)}%..${maxHedgePct.toFixed(0)}%)`,
      "PCT",
      status,
      overHedged
        ? `SPECULATIVE OVER-HEDGE ALERT: Post-Swap Fixed Debt Share (${resolvedPostSwapFixedPct.toFixed(2)}%) exceeds ${maxHedgePct.toFixed(0)}% cap (Swap Notional exceeds underlying debt!).`
        : `Post-Swap Fixed Debt Share is ${resolvedPostSwapFixedPct.toFixed(2)}% vs policy band [${minFixedPct.toFixed(0)}%, ${maxHedgePct.toFixed(0)}%].`,
      getRef("postSwapFixedPct").length > 0 ? getRef("postSwapFixedPct") : [...getRef("postSwapFixedDebt"), ...getRef("grossDebt")],
      overHedged ? maxHedgePct : minFixedPct,
      resolvedPostSwapFixedPct,
      overHedged || severelyUnderHedged,
    );
  }

  // All-in floating rate = SOFR + credit spread
  if (sofrRatePct !== undefined && creditSpreadBps !== undefined && allInFloatingRatePct !== undefined) {
    const expAllIn = sofrRatePct + creditSpreadBps / 100;
    const diff = Math.abs(allInFloatingRatePct - expAllIn);
    pushCheck(
      "TREASURY_IRS_HEDGE",
      "SOFR Curve & IRS Carry",
      "All-In Floating Rate Identity (SOFR + Credit Spread)",
      "PCT",
      diff <= pctTol ? "PASS" : "FAIL",
      `Expected All-In Floating Rate ${expAllIn.toFixed(2)}% (SOFR ${sofrRatePct.toFixed(2)}% + ${creditSpreadBps.toFixed(1)} bps) vs Reported ${allInFloatingRatePct.toFixed(2)}%.`,
      [...getRef("sofrRatePct"), ...getRef("creditSpreadBps"), ...getRef("allInFloatingRatePct")],
      expAllIn,
      allInFloatingRatePct,
      diff > 0.25,
    );
  }

  // RT138-05: Annualized IRS Net Carry uses Net Pay-Fixed Swap Notional (Pay-Fixed - Receive-Fixed)!
  const swapNotionalForCarry = resolvedNetPayFixed ?? payFixedSwapNotional;
  if (swapNotionalForCarry !== undefined && sofrRatePct !== undefined && swapFixedRatePct !== undefined && annualSwapCarry !== undefined) {
    const expCarry = swapNotionalForCarry * ((sofrRatePct - swapFixedRatePct) / 100);
    const diff = Math.abs(annualSwapCarry - expCarry);
    const carryTol = Math.max(moneyTol, Math.abs(expCarry) * 0.01);
    const carryTitle =
      swapNotionalForCarry < 0
        ? "Annualized Net Receive-Fixed IRS Carry [Net Notional × (SOFR − Fixed)]"
        : "Annualized Net Pay-Fixed IRS Carry [Net Notional × (SOFR − Fixed)]";
    pushCheck(
      "TREASURY_IRS_HEDGE",
      "SOFR Curve & IRS Carry",
      carryTitle,
      "MONEY",
      diff <= carryTol ? "PASS" : "FAIL",
      `Expected Annual Swap Carry ${formatTreasuryMoney(expCarry, currency)} (${formatTreasuryMoney(swapNotionalForCarry, currency)} × (${sofrRatePct.toFixed(2)}% − ${swapFixedRatePct.toFixed(2)}%)) vs Reported ${formatTreasuryMoney(annualSwapCarry, currency)}.`,
      [...getRef("netPayFixedSwapNotional"), ...getRef("payFixedSwapNotional"), ...getRef("receiveFixedSwapNotional"), ...getRef("sofrRatePct"), ...getRef("swapFixedRatePct"), ...getRef("annualSwapCarry")],
      expCarry,
      annualSwapCarry,
      diff > carryTol * 3,
    );
  }

  // IRS Net MtM = Swap Asset Fair Value - Swap Liability Fair Value
  if (swapAssetMtm !== undefined && swapLiabilityMtm !== undefined && netSwapMtm !== undefined) {
    const expNetMtm = swapAssetMtm - Math.abs(swapLiabilityMtm);
    const diff = Math.abs(netSwapMtm - expNetMtm);
    pushCheck(
      "TREASURY_IRS_HEDGE",
      "SOFR Curve & IRS Carry",
      "IRS Net Mark-to-Market Bridge (Swap Assets − Swap Liabilities)",
      "MONEY",
      diff <= moneyTol ? "PASS" : "FAIL",
      `Expected Net Swap MtM ${formatTreasuryMoney(expNetMtm, currency)} (${formatTreasuryMoney(swapAssetMtm, currency)} − ${formatTreasuryMoney(Math.abs(swapLiabilityMtm), currency)}) vs Reported ${formatTreasuryMoney(netSwapMtm, currency)}.`,
      [...getRef("swapAssetMtm"), ...getRef("swapLiabilityMtm"), ...getRef("netSwapMtm")],
      expNetMtm,
      netSwapMtm,
      diff > moneyTol * 5,
    );
  }

  // RT138-10: Two-Sided ISDA CSA Counterparty Collateral Gate (Asset MtM -> Collateral Held; Liability MtM -> Collateral Posted)
  const effectiveCollateralHeld = collateralReceivedHeld ?? (swapLiabilityMtm === undefined ? collateralPosted : undefined);
  if (swapAssetMtm !== undefined && swapAssetMtm >= 0 && csaThreshold !== undefined && csaThreshold >= 0 && effectiveCollateralHeld !== undefined && effectiveCollateralHeld >= 0) {
    const reqCollateral = Math.max(0, swapAssetMtm - csaThreshold);
    const shortfall = reqCollateral - effectiveCollateralHeld;
    pushCheck(
      "TREASURY_IRS_HEDGE",
      "Counterparty Credit & CSA",
      "ISDA CSA Asset-Side Collateral Held Adequacy (Held >= max(0, Asset MtM − Threshold))",
      "MONEY",
      shortfall <= moneyTol ? "PASS" : "FAIL",
      shortfall <= moneyTol
        ? `CSA Collateral Held (${formatTreasuryMoney(effectiveCollateralHeld, currency)}) covers Required Collateral (${formatTreasuryMoney(reqCollateral, currency)}) above CSA Threshold (${formatTreasuryMoney(csaThreshold, currency)}).`
        : `CSA COLLATERAL DEFICIT (Asset MtM): Required Collateral ${formatTreasuryMoney(reqCollateral, currency)} (Asset MtM ${formatTreasuryMoney(swapAssetMtm, currency)} − Threshold ${formatTreasuryMoney(csaThreshold, currency)}) exceeds Collateral Held ${formatTreasuryMoney(effectiveCollateralHeld, currency)} by ${formatTreasuryMoney(shortfall, currency)}.`,
      [...getRef("swapAssetMtm"), ...getRef("csaThreshold"), ...(collateralReceivedHeld !== undefined ? getRef("collateralReceivedHeld") : getRef("collateralPosted"))],
      reqCollateral,
      effectiveCollateralHeld,
      shortfall > moneyTol * 2,
    );
  }
  if (swapLiabilityMtm !== undefined && csaThreshold !== undefined && csaThreshold >= 0 && collateralPosted !== undefined && collateralPosted >= 0) {
    const absLiab = Math.abs(swapLiabilityMtm);
    const reqPosted = Math.max(0, absLiab - csaThreshold);
    const shortfall = reqPosted - collateralPosted;
    pushCheck(
      "TREASURY_IRS_HEDGE",
      "Counterparty Credit & CSA",
      "ISDA CSA Liability-Side Collateral Posting Adequacy (Posted >= max(0, |Liab MtM| − Threshold))",
      "MONEY",
      shortfall <= moneyTol ? "PASS" : "FAIL",
      shortfall <= moneyTol
        ? `CSA Collateral Posted (${formatTreasuryMoney(collateralPosted, currency)}) covers Required Posting (${formatTreasuryMoney(reqPosted, currency)}) on Swap Liability MtM (${formatTreasuryMoney(absLiab, currency)}).`
        : `CSA COLLATERAL POSTING DEFICIT (Liability MtM): Required Posting ${formatTreasuryMoney(reqPosted, currency)} (|Liab MtM| ${formatTreasuryMoney(absLiab, currency)} − Threshold ${formatTreasuryMoney(csaThreshold, currency)}) exceeds Collateral Posted ${formatTreasuryMoney(collateralPosted, currency)} by ${formatTreasuryMoney(shortfall, currency)}.`,
      [...getRef("swapLiabilityMtm"), ...getRef("csaThreshold"), ...getRef("collateralPosted")],
      reqPosted,
      collateralPosted,
      shortfall > moneyTol * 2,
    );
  }

  // ── 3. Modified Duration, Macaulay Duration, DV01 / PV01, Convexity & +100 bps Shock ──
  // RT138-12: Validate compounding frequency (must be integer >= 0; 0 = continuous compounding)
  if (rawCompoundingFreq !== undefined && (rawCompoundingFreq < 0 || !Number.isInteger(rawCompoundingFreq))) {
    pushCheck(
      "TREASURY_DURATION_DV01",
      "Duration, DV01 & Convexity",
      "Compounding Frequency Domain Guard (Integer >= 0; 0 = Continuous)",
      "MULT",
      "FAIL",
      `Invalid Compounding Frequency (${rawCompoundingFreq}); expected non-negative integer (0 = continuous, 1 = annual, 2 = semi-annual, 4 = quarterly, 12 = monthly).`,
      getRef("compoundingFreq"),
      2,
      rawCompoundingFreq,
      true,
    );
  }
  if (macaulayDurationYrs !== undefined && modifiedDurationYrs !== undefined && macaulayDurationYrs >= 0 && modifiedDurationYrs >= 0) {
    const yld = portfolioYieldPct ?? wacdPct;
    if (portfolioYieldPct === undefined && wacdPct !== undefined) {
      warnings.push(
        `Portfolio Yield omitted; used Weighted Avg Cost of Debt (WACD ${wacdPct.toFixed(2)}%) as fallback yield for Modified Duration proof.`,
      );
    }
    const refs = [...getRef("macaulayDurationYrs"), ...getRef("modifiedDurationYrs"), ...getRef("portfolioYieldPct"), ...getRef("wacdPct"), ...getRef("compoundingFreq")];
    if (yld !== undefined && yld >= 0 && modifiedDurationYrs > macaulayDurationYrs + 0.02) {
      pushCheck(
        "TREASURY_DURATION_DV01",
        "Duration, DV01 & Convexity",
        "Modified Duration <= Macaulay Duration Coherence",
        "YRS",
        "FAIL",
        `Mathematical contradiction: Modified Duration (${modifiedDurationYrs.toFixed(2)} yrs) exceeds Macaulay Duration (${macaulayDurationYrs.toFixed(2)} yrs) at positive yield (${yld.toFixed(2)}%).`,
        refs,
        macaulayDurationYrs,
        modifiedDurationYrs,
        true,
      );
    } else if (yld !== undefined && compoundingFreq >= 0 && Number.isInteger(compoundingFreq)) {
      if (compoundingFreq === 0) {
        const expMod = macaulayDurationYrs;
        const diff = Math.abs(modifiedDurationYrs - expMod);
        pushCheck(
          "TREASURY_DURATION_DV01",
          "Duration, DV01 & Convexity",
          "Modified Duration Proof [Continuous Compounding: ModDur = MacDur]",
          "YRS",
          diff <= 0.04 ? "PASS" : "FAIL",
          `Expected Continuous-Compounding Modified Duration ${expMod.toFixed(3)} yrs (= Macaulay Duration) vs Reported ${modifiedDurationYrs.toFixed(3)} yrs.`,
          refs,
          expMod,
          modifiedDurationYrs,
          diff > 0.25,
        );
      } else {
        const denom = 1 + yld / 100 / compoundingFreq;
        if (denom <= 0) {
          pushCheck(
            "TREASURY_DURATION_DV01",
            "Duration, DV01 & Convexity",
            "Modified Duration Yield Pole Guard (1 + y/m > 0)",
            "YRS",
            "FAIL",
            `Invalid negative yield pole: 1 + (${yld.toFixed(2)}% / ${compoundingFreq}) = ${denom.toFixed(4)} <= 0.`,
            refs,
            1,
            denom,
            true,
          );
        } else {
          const expMod = macaulayDurationYrs / denom;
          const diff = Math.abs(modifiedDurationYrs - expMod);
          pushCheck(
            "TREASURY_DURATION_DV01",
            "Duration, DV01 & Convexity",
            `Modified Duration Proof [MacDur / (1 + y/${compoundingFreq})]`,
            "YRS",
            diff <= 0.04 ? "PASS" : "FAIL",
            `Expected Modified Duration ${expMod.toFixed(3)} yrs (${macaulayDurationYrs.toFixed(3)} / (1 + ${yld.toFixed(2)}%/${compoundingFreq})) vs Reported ${modifiedDurationYrs.toFixed(3)} yrs.`,
            refs,
            expMod,
            modifiedDurationYrs,
            diff > 0.25,
          );
        }
      }
    }
  }

  if (modifiedDurationYrs !== undefined && modifiedDurationYrs >= 0) {
    const severe = modifiedDurationYrs > maxDurationYrs * 1.5;
    const status = severe ? "FAIL" : modifiedDurationYrs > maxDurationYrs ? "WARNING" : "PASS";
    pushCheck(
      "TREASURY_DURATION_DV01",
      "Duration, DV01 & Convexity",
      `Portfolio Modified Duration Mandate Cap (<= ${maxDurationYrs.toFixed(1)} yrs)`,
      "YRS",
      status,
      `Portfolio Modified Duration is ${modifiedDurationYrs.toFixed(2)} yrs vs policy cap ${maxDurationYrs.toFixed(1)} yrs (FAIL > ${(maxDurationYrs * 1.5).toFixed(1)} yrs).`,
      getRef("modifiedDurationYrs"),
      maxDurationYrs,
      modifiedDurationYrs,
      severe,
    );
  }

  // RT138-13: DV01 Proof explicitly labeled as Gross Debt Par Proxy
  if (dv01 !== undefined && modifiedDurationYrs !== undefined && modifiedDurationYrs >= 0 && resolvedGrossDebt !== undefined && resolvedGrossDebt > 0) {
    const expDv01 = resolvedGrossDebt * modifiedDurationYrs * 0.0001;
    const actualAbsDv01 = Math.abs(dv01);
    const diff = Math.abs(actualAbsDv01 - expDv01);
    const dv01Tol = Math.max(500, expDv01 * 0.02);
    pushCheck(
      "TREASURY_DURATION_DV01",
      "Duration, DV01 & Convexity",
      "Portfolio DV01 / PV01 Proof (Gross Debt Par Proxy × ModDur × 1 bp)",
      "MONEY",
      diff <= dv01Tol ? "PASS" : "FAIL",
      `Expected |DV01| par proxy ${formatTreasuryMoney(expDv01, currency)} (${formatTreasuryMoney(resolvedGrossDebt, currency)} × ${modifiedDurationYrs.toFixed(2)} yrs × 0.0001) vs Reported ${formatTreasuryMoney(actualAbsDv01, currency)}.`,
      [...getRef("grossDebt"), ...getRef("modifiedDurationYrs"), ...getRef("dv01")],
      expDv01,
      actualAbsDv01,
      diff > dv01Tol * 5,
    );
  }

  // RT138-22: +100 bps Parallel Rate Shock Taylor Expansion Proof (bond-price ΔP/P convention; note omitted convexity)
  if (rateShock100BpsPct !== undefined && modifiedDurationYrs !== undefined && modifiedDurationYrs >= 0) {
    const dy = 0.01; // +100 bps
    const expShockPct = (-modifiedDurationYrs * dy + (convexity !== undefined ? 0.5 * convexity * dy * dy : 0)) * 100;
    const missingConvLongDur = convexity === undefined && Math.abs(modifiedDurationYrs) >= 5;
    if (missingConvLongDur) {
      warnings.push(
        `Portfolio Convexity omitted on long-duration book (${modifiedDurationYrs.toFixed(2)} yrs); +100 bps shock verified using first-order linear duration approximation with widened tolerance.`,
      );
    }
    const shockTol = missingConvLongDur ? 0.25 : 0.12;
    const diff = Math.abs(rateShock100BpsPct - expShockPct);
    pushCheck(
      "TREASURY_DURATION_DV01",
      "Duration, DV01 & Convexity",
      "+100 bps Parallel Rate Shock Taylor Expansion (Bond Price ΔP/P = −ModDur·Δy + ½·Conv·Δy²)",
      "PCT",
      diff <= shockTol ? "PASS" : "FAIL",
      `Expected +100 bps Bond-Price MV Impact ${expShockPct.toFixed(2)}% (−${modifiedDurationYrs.toFixed(2)}×1%${convexity !== undefined ? ` + 0.5×${convexity.toFixed(1)}×(1%)²` : ", linear proxy without convexity"}) vs Reported ${rateShock100BpsPct.toFixed(2)}%.`,
      [...getRef("modifiedDurationYrs"), ...getRef("convexity"), ...getRef("rateShock100BpsPct")],
      expShockPct,
      rateShock100BpsPct,
      diff > 0.5,
    );
  }

  // RT138-04: Signed +100 bps Annual Interest Expense Sensitivity = Post-Swap Floating Debt × 1.00%
  if (interestSensitivity100Bps !== undefined && resolvedPostSwapFloating !== undefined) {
    const expSens = resolvedPostSwapFloating * 0.01;
    const diff = Math.abs(interestSensitivity100Bps - expSens);
    const sensTol = Math.max(moneyTol, Math.abs(expSens) * 0.02);
    pushCheck(
      "TREASURY_DURATION_DV01",
      "Duration, DV01 & Convexity",
      "+100 bps Annual Interest Expense Sensitivity (Signed Post-Swap Floating × 1%)",
      "MONEY",
      diff <= sensTol ? "PASS" : "FAIL",
      `Expected Signed +100 bps Annual Interest Impact ${formatTreasuryMoney(expSens, currency)} (${formatTreasuryMoney(resolvedPostSwapFloating, currency)} × 1.00%) vs Reported ${formatTreasuryMoney(interestSensitivity100Bps, currency)}.`,
      [...getRef("postSwapFloatingDebt"), ...getRef("floatingRateDebt"), ...getRef("interestSensitivity100Bps")],
      expSens,
      interestSensitivity100Bps,
      diff > sensTol * 5,
    );
  }

  // ── 4. Multi-Instrument Debt & IRS Book Verification ──
  let bookDebtNotional: number | undefined;
  let bookSwapNotional: number | undefined;
  let bookTotalDv01: number | undefined;
  let bookTotalMtm: number | undefined;
  let bookWeightedDurationYrs: number | undefined;

  if (instrumentBook.length > 0) {
    // RT138-13: Positive Notional & Maturity Guard on Book Schedule
    const nonPosBook = instrumentBook.filter(
      (r) => (r.notional !== undefined && r.notional <= 0) || (r.maturityYrs !== undefined && r.maturityYrs <= 0),
    );
    if (nonPosBook.length > 0) {
      pushCheck(
        "TREASURY_IRS_HEDGE",
        "Debt & Swap Book Schedule",
        "Per-Instrument Positive Notional & Maturity Guard",
        "MULT",
        "FAIL",
        `Detected non-positive notional or maturity on ${nonPosBook.length} book row(s): ${nonPosBook.map((r) => `${r.instrumentName} (Notional ${r.notional ?? "—"}, Maturity ${r.maturityYrs ?? "—"})`).join("; ")}.`,
        nonPosBook.flatMap((r) => [r.refs?.notional, r.refs?.maturityYrs].filter((x): x is TreasuryIrsCellRef => Boolean(x))),
        0,
        nonPosBook.length,
        true,
      );
    }

    // Duplicate instrument guard
    const seenInst = new Map<string, number>();
    const dupes: string[] = [];
    for (const r of instrumentBook) {
      const k = r.instrumentName.toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
      const prev = seenInst.get(k) ?? 0;
      seenInst.set(k, prev + 1);
      if (prev === 1) dupes.push(r.instrumentName);
    }
    if (dupes.length > 0) {
      pushCheck(
        "TREASURY_IRS_HEDGE",
        "Debt & Swap Book Schedule",
        "Duplicate Instrument Row Integrity Guard",
        "MULT",
        "FAIL",
        `Detected duplicate debt/swap row(s) in schedule: ${dupes.join(", ")}.`,
        instrumentBook.flatMap((r) => Object.values(r.refs ?? {}).filter((x): x is TreasuryIrsCellRef => Boolean(x))).slice(0, 6),
        0,
        dupes.length,
        true,
      );
    }

    // Per-instrument DV01 verification (RT138-13: check whenever dv01Checked >= 1)
    const badDv01: string[] = [];
    let dv01Checked = 0;
    for (const r of instrumentBook) {
      if (r.notional !== undefined && r.modDurationYrs !== undefined && r.dv01 !== undefined) {
        dv01Checked++;
        const exp = Math.abs(r.notional) * Math.abs(r.modDurationYrs) * 0.0001;
        if (Math.abs(Math.abs(r.dv01) - exp) > Math.max(500, exp * 0.03)) {
          badDv01.push(`${r.instrumentName} (exp ${formatTreasuryMoney(exp, currency)} vs ${formatTreasuryMoney(Math.abs(r.dv01), currency)})`);
        }
      }
    }
    if (dv01Checked >= 1) {
      pushCheck(
        "TREASURY_DURATION_DV01",
        "Debt & Swap Book Schedule",
        "Per-Instrument DV01 Proof (Notional × ModDur × 0.0001)",
        "MONEY",
        badDv01.length === 0 ? "PASS" : "FAIL",
        badDv01.length === 0
          ? `All ${dv01Checked} book instrument(s) reconcile exactly on DV01 = Notional × ModDur × 1 bp.`
          : `DV01 formula break on ${badDv01.length} instrument(s): ${badDv01.join("; ")}.`,
        instrumentBook.map((r) => r.refs?.dv01).filter((x): x is TreasuryIrsCellRef => Boolean(x)),
        0,
        badDv01.length,
        badDv01.length > 0,
      );
    }

    const debtRows = instrumentBook.filter((r) => r.instrumentType === "FIXED_DEBT" || r.instrumentType === "FLOATING_DEBT");
    const payFixedRows = instrumentBook.filter((r) => r.instrumentType === "PAY_FIXED_IRS");
    const recvFixedRows = instrumentBook.filter((r) => r.instrumentType === "RECEIVE_FIXED_IRS");
    const swapRows = [...payFixedRows, ...recvFixedRows];
    if (debtRows.length > 0) {
      bookDebtNotional = debtRows.reduce((s, r) => s + (r.notional ?? 0), 0);
      if (resolvedGrossDebt !== undefined) {
        const diff = Math.abs(bookDebtNotional - resolvedGrossDebt);
        pushCheck(
          "TREASURY_IRS_HEDGE",
          "Debt & Swap Book Schedule",
          "Book Debt Tranches Foot to Summary Gross Debt",
          "MONEY",
          diff <= moneyTol ? "PASS" : "FAIL",
          `Sum of ${debtRows.length} debt tranche(s) (${formatTreasuryMoney(bookDebtNotional, currency)}) vs Summary Gross Debt (${formatTreasuryMoney(resolvedGrossDebt, currency)}).`,
          [...getRef("grossDebt"), ...debtRows.map((r) => r.refs?.notional).filter((x): x is TreasuryIrsCellRef => Boolean(x))],
          resolvedGrossDebt,
          bookDebtNotional,
          diff > moneyTol * 5,
        );
      }
    }
    // RT138-14: Reconcile Pay-Fixed, Receive-Fixed & Net Book IRS Notionals independently!
    if (swapRows.length > 0) {
      const bookPayFixedSum = payFixedRows.reduce((s, r) => s + Math.abs(r.notional ?? 0), 0);
      const bookRecvFixedSum = recvFixedRows.reduce((s, r) => s + Math.abs(r.notional ?? 0), 0);
      bookSwapNotional = swapRows.reduce((s, r) => s + (r.notional ?? 0), 0);
      if (payFixedRows.length > 0 && payFixedSwapNotional !== undefined) {
        const diff = Math.abs(bookPayFixedSum - payFixedSwapNotional);
        pushCheck(
          "TREASURY_IRS_HEDGE",
          "Debt & Swap Book Schedule",
          "Book Pay-Fixed IRS Schedule Foots to Summary Swap Notional",
          "MONEY",
          diff <= moneyTol ? "PASS" : "FAIL",
          `Sum of ${payFixedRows.length} pay-fixed swap(s) (${formatTreasuryMoney(bookPayFixedSum, currency)}) vs Summary Pay-Fixed IRS Notional (${formatTreasuryMoney(payFixedSwapNotional, currency)}).`,
          [...getRef("payFixedSwapNotional"), ...payFixedRows.map((r) => r.refs?.notional).filter((x): x is TreasuryIrsCellRef => Boolean(x))],
          payFixedSwapNotional,
          bookPayFixedSum,
          diff > moneyTol * 5,
        );
      }
      if (recvFixedRows.length > 0 && absReceiveFixed !== undefined) {
        const diff = Math.abs(bookRecvFixedSum - absReceiveFixed);
        pushCheck(
          "TREASURY_IRS_HEDGE",
          "Debt & Swap Book Schedule",
          "Book Receive-Fixed IRS Schedule Foots to Summary Swap Notional",
          "MONEY",
          diff <= moneyTol ? "PASS" : "FAIL",
          `Sum of ${recvFixedRows.length} receive-fixed swap(s) (${formatTreasuryMoney(bookRecvFixedSum, currency)}) vs Summary Receive-Fixed IRS Notional (${formatTreasuryMoney(absReceiveFixed, currency)}).`,
          [...getRef("receiveFixedSwapNotional"), ...recvFixedRows.map((r) => r.refs?.notional).filter((x): x is TreasuryIrsCellRef => Boolean(x))],
          absReceiveFixed,
          bookRecvFixedSum,
          diff > moneyTol * 5,
        );
      }
      if (payFixedRows.length > 0 && recvFixedRows.length > 0 && resolvedNetPayFixed !== undefined) {
        const bookNetSwap = bookPayFixedSum - bookRecvFixedSum;
        const diff = Math.abs(bookNetSwap - resolvedNetPayFixed);
        pushCheck(
          "TREASURY_IRS_HEDGE",
          "Debt & Swap Book Schedule",
          "Book Net IRS Notional Foots to Summary Net Pay-Fixed IRS",
          "MONEY",
          diff <= moneyTol ? "PASS" : "FAIL",
          `Net book IRS notional (${formatTreasuryMoney(bookNetSwap, currency)}) vs Summary Net Pay-Fixed IRS Notional (${formatTreasuryMoney(resolvedNetPayFixed, currency)}).`,
          [...getRef("netPayFixedSwapNotional"), ...swapRows.map((r) => r.refs?.notional).filter((x): x is TreasuryIrsCellRef => Boolean(x))],
          resolvedNetPayFixed,
          bookNetSwap,
          diff > moneyTol * 5,
        );
      }
    }
    if (instrumentBook.some((r) => r.dv01 !== undefined)) {
      bookTotalDv01 = instrumentBook.reduce((s, r) => s + (r.dv01 ?? 0), 0);
      if (swapRows.length === 0 && debtRows.length > 0 && dv01 !== undefined) {
        const diff = Math.abs(Math.abs(bookTotalDv01) - Math.abs(dv01));
        const tol = Math.max(500, Math.abs(dv01) * 0.03);
        pushCheck(
          "TREASURY_DURATION_DV01",
          "Debt & Swap Book Schedule",
          "Book Debt DV01 Foots to Summary Portfolio DV01",
          "MONEY",
          diff <= tol ? "PASS" : "FAIL",
          `Sum of book debt DV01 (${formatTreasuryMoney(Math.abs(bookTotalDv01), currency)}) vs Summary Portfolio DV01 (${formatTreasuryMoney(Math.abs(dv01), currency)}).`,
          [...getRef("dv01"), ...debtRows.map((r) => r.refs?.dv01).filter((x): x is TreasuryIrsCellRef => Boolean(x))],
          Math.abs(dv01),
          Math.abs(bookTotalDv01),
          diff > tol * 5,
        );
      }
    }
    if (instrumentBook.some((r) => r.mtmValue !== undefined)) {
      bookTotalMtm = instrumentBook.reduce((s, r) => s + (r.mtmValue ?? 0), 0);
    }
    const durWeightDenom = debtRows.reduce((s, r) => s + (r.modDurationYrs !== undefined ? Math.abs(r.notional ?? 0) : 0), 0);
    if (durWeightDenom > 0) {
      bookWeightedDurationYrs =
        debtRows.reduce((s, r) => s + (r.modDurationYrs !== undefined ? Math.abs(r.notional ?? 0) * r.modDurationYrs : 0), 0) / durWeightDenom;
      if (swapRows.length === 0 && modifiedDurationYrs !== undefined) {
        const diff = Math.abs(bookWeightedDurationYrs - modifiedDurationYrs);
        pushCheck(
          "TREASURY_DURATION_DV01",
          "Debt & Swap Book Schedule",
          "Book Weighted-Avg Debt Duration Foots to Summary Modified Duration",
          "YRS",
          diff <= 0.08 ? "PASS" : "FAIL",
          `Book notional-weighted debt duration (${bookWeightedDurationYrs.toFixed(2)} yrs) vs Summary Modified Duration (${modifiedDurationYrs.toFixed(2)} yrs).`,
          [...getRef("modifiedDurationYrs"), ...debtRows.map((r) => r.refs?.modDurationYrs).filter((x): x is TreasuryIrsCellRef => Boolean(x))],
          modifiedDurationYrs,
          bookWeightedDurationYrs,
          diff > 0.35,
        );
      }
    }
  }

  if (checks.length === 0) {
    warnings.push("Insufficient paired Treasury / IRS / Duration fields to run cross-checking identities.");
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, instrumentCount: instrumentBook.length, treasuryScore: 0, treasuryGrade: "F" },
      checks: [],
      instrumentBook,
      warnings,
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: TreasuryIrsAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let rawScore = Math.round(((passCount + warningCount * 0.5) / checks.length) * 100);
  if (criticalBreach) rawScore = Math.min(rawScore, 40);
  else if (failCount > 0) rawScore = Math.min(rawScore, 69);
  const treasuryScore = Math.max(0, Math.min(100, rawScore));
  const treasuryGrade: TreasuryIrsMetrics["treasuryGrade"] =
    treasuryScore >= 97 ? "A+" : treasuryScore >= 90 ? "A" : treasuryScore >= 85 ? "B+" : treasuryScore >= 80 ? "B" : treasuryScore >= 70 ? "C" : treasuryScore >= 55 ? "D" : "F";

  return {
    version: CROSSFOOT_VERSION,
    sourceName,
    sourceKind,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency,
      unrestrictedCash,
      restrictedCash,
      grossCash: resolvedGrossCash,
      trappedCashPct: resolvedTrappedPct,
      undrawnRevolver,
      availableLiquidity: resolvedAvailLiq,
      pooledCashGross,
      pooledOverdrafts,
      netCashPool,
      shortTermDebt,
      liquidityCoverageX: resolvedLiqCov,
      fixedRateDebt,
      floatingRateDebt,
      grossDebt: resolvedGrossDebt,
      payFixedSwapNotional,
      receiveFixedSwapNotional,
      netPayFixedSwapNotional: resolvedNetPayFixed,
      postSwapFixedDebt: resolvedPostSwapFixed,
      postSwapFloatingDebt: resolvedPostSwapFloating,
      preSwapFloatingPct,
      postSwapFixedPct: resolvedPostSwapFixedPct,
      sofrRatePct,
      creditSpreadBps,
      allInFloatingRatePct,
      swapFixedRatePct,
      wacdPct,
      annualSwapCarry,
      swapAssetMtm,
      swapLiabilityMtm,
      netSwapMtm,
      csaThreshold,
      collateralReceivedHeld,
      collateralPosted,
      macaulayDurationYrs,
      modifiedDurationYrs,
      portfolioYieldPct,
      compoundingFreq,
      convexity,
      dv01,
      rateShock100BpsPct,
      interestSensitivity100Bps,
      instrumentCount: instrumentBook.length,
      bookDebtNotional,
      bookSwapNotional,
      bookTotalDv01,
      bookTotalMtm,
      bookWeightedDurationYrs,
      treasuryScore,
      treasuryGrade,
    },
    checks,
    instrumentBook,
    warnings,
  };
}

export function renderTreasuryIrsMarkdown(
  report: TreasuryIrsAuditReport,
  engagement?: EngagementMetadata,
): string {
  const cleanMd = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
      .replace(/\|/g, "\\|")
      .replace(/\r?\n/g, " ")
      .trim();

  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fm = (v?: number) => (v !== undefined && Number.isFinite(v) ? formatTreasuryMoney(v, ccy) : "—");
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fx = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");

  const lines: string[] = [
    `# Crossfoot Institutional Treasury Cash Pooling, IRS / SOFR Hedging & Duration / DV01 Audit`,
    ``,
    `- **Source:** ${cleanMd(report.sourceName)} (${report.sourceKind.toUpperCase()})`,
    `- **Engine:** Crossfoot v${report.version}`,
    ...(engagement?.clientName ? [`- **Entity / Treasurer:** ${cleanMd(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Period:** ${cleanMd(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${cleanMd(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${cleanMd(engagement.reviewer)}`] : []),
    `- **Verdict:** **${report.overallStatus}** · Score **${m.treasuryScore}/100 (${m.treasuryGrade})** · ${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail`,
    ``,
    `## Key Treasury, IRS Hedging & Rate-Risk Metrics (${ccy})`,
    `- **Available Liquidity / Trapped Cash / ST Coverage:** ${fm(m.availableLiquidity)} / ${fp(m.trappedCashPct)} / ${fx(m.liquidityCoverageX)}`,
    `- **Gross Debt / Pre-Swap Floating / Post-Swap Fixed / Net Pay-Fixed IRS:** ${fm(m.grossDebt)} / ${fp(m.preSwapFloatingPct)} / ${fp(m.postSwapFixedPct)} / ${fm(m.netPayFixedSwapNotional)}`,
    `- **SOFR / Credit Spread / Swap Fixed / WACD:** ${fp(m.sofrRatePct)} / ${m.creditSpreadBps !== undefined && Number.isFinite(m.creditSpreadBps) ? `${m.creditSpreadBps.toFixed(1)} bps` : "—"} / ${fp(m.swapFixedRatePct)} / ${fp(m.wacdPct)}`,
    `- **Annual Swap Carry / Net MtM / CSA Threshold / Held / Posted:** ${fm(m.annualSwapCarry)} / ${fm(m.netSwapMtm)} / ${fm(m.csaThreshold)} / ${fm(m.collateralReceivedHeld)} / ${fm(m.collateralPosted)}`,
    `- **Modified Duration / Convexity / Portfolio DV01 / +100 bps MV Shock / +100 bps Interest Sens:** ${m.modifiedDurationYrs !== undefined && Number.isFinite(m.modifiedDurationYrs) ? `${m.modifiedDurationYrs.toFixed(2)} yrs` : "—"} / ${m.convexity !== undefined && Number.isFinite(m.convexity) ? m.convexity.toFixed(1) : "—"} / ${fm(m.dv01)} / ${fp(m.rateShock100BpsPct)} / ${fm(m.interestSensitivity100Bps)}`,
    ...(m.instrumentCount > 0
      ? [
          `- **Book Aggregates (${m.instrumentCount} rows):** Debt Notional ${fm(m.bookDebtNotional)} · Swap Notional ${fm(m.bookSwapNotional)} · Total DV01 ${fm(m.bookTotalDv01)} · Weighted Debt Dur ${m.bookWeightedDurationYrs !== undefined && Number.isFinite(m.bookWeightedDurationYrs) ? `${m.bookWeightedDurationYrs.toFixed(2)} yrs` : "—"}`,
        ]
      : []),
    ``,
    `## Deterministic Audit Proofs`,
    `| ID | Category | Proof | Expected | Actual | Status | Cells | Detail |`,
    `| --- | --- | --- | ---: | ---: | :---: | --- | --- |`,
  ];

  for (const c of report.checks) {
    const refs = Array.from(
      new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`))),
    ).join(", ");
    lines.push(
      `| ${cleanMd(c.id)} | ${cleanMd(c.category)} | ${cleanMd(c.title)} | ${cleanMd(formatTreasuryVal(c.expectedValue, c.unit, ccy))} | ${cleanMd(formatTreasuryVal(c.actualValue, c.unit, ccy))} | ${c.status} | ${cleanMd(refs || "—")} | ${cleanMd(c.detail)} |`,
    );
  }

  if (report.instrumentBook.length > 0) {
    lines.push(
      ``,
      `## Debt & Interest Rate Swap (IRS) Book (${report.instrumentBook.length} Instruments)`,
      `| Instrument | Type | Notional | Rate % | Mod Dur (yrs) | DV01 | MtM |`,
      `| --- | --- | ---: | ---: | ---: | ---: | ---: |`,
    );
    for (const r of report.instrumentBook) {
      lines.push(
        `| ${cleanMd(r.instrumentName)} | ${cleanMd(r.rawTypeLabel ?? r.instrumentType ?? "—")} | ${fm(r.notional)} | ${fp(r.couponOrFixedPct)} | ${r.modDurationYrs !== undefined && Number.isFinite(r.modDurationYrs) ? r.modDurationYrs.toFixed(2) : "—"} | ${fm(r.dv01)} | ${fm(r.mtmValue)} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Scope Notes & Warnings`);
    for (const w of report.warnings) lines.push(`- ${cleanMd(w)}`);
  }

  return lines.join("\n");
}
