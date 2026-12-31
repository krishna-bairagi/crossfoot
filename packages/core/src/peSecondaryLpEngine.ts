/**
 * Crossfoot v14.4.0 — Enterprise Platform Super-Engine #22 (1,570 CANONICAL FNS!):
 * Institutional PE/VC Fund-of-Funds & Secondary LP Portfolio J-Curve, TVPI/DPI/RVPI/MOIC,
 * Direct Alpha / Kaplan-Schoar PME, Unfunded Commitment & Over-Commitment Liquidity Coverage Engine
 *
 * Deterministic, zero-upload verification of Institutional LP Portfolio Reports, Fund-of-Funds
 * Quarterly Statements, and Secondary LP / GP-Led Continuation Vehicle Pricing Models:
 *  1. Commitment Roll-Forward & Over-Commitment Liquidity Coverage:
 *     Total Commitment === Paid-In Capital + Unfunded Commitment (− Recallable Distributions);
 *     Called % (PIC %) = Paid-In / Total Commitment × 100;
 *     Over-Commitment Ratio (%) = Total Commitment / Target Allocation (watch > 130%);
 *     Liquidity Coverage Ratio (×) = (Cash & Liquid Reserves + Credit Line Available) / Unfunded Commitment
 *  2. Core LP Multiple Identities & Gross-to-Net Fee Drag:
 *     DPI (×) = Distributions / Paid-In; RVPI (×) = Residual NAV / Paid-In;
 *     TVPI (×) = (Distributions + Residual NAV) / Paid-In === DPI + RVPI;
 *     Total Value ($) = Distributions + Residual NAV; Net Gain / (Loss) = Total Value − Paid-In;
 *     Gross-to-Net Fee Drag (bps) = Gross IRR − Net IRR (>= 0, FAIL if Net > Gross, WATCH > 600 bps);
 *     Gross MOIC >= Net TVPI guard
 *  3. Secondary Purchase Pricing, NAV Discount, Day-1 Uplift & PME Consistency:
 *     Purchase Price = Reference NAV × (% of NAV / 100);
 *     Secondary Discount / (Premium) (%) = 100% − % of NAV;
 *     Day-1 Implied Uplift ($) = Reference NAV − Purchase Price; Day-1 Uplift (%) = (Ref NAV / Price − 1) × 100;
 *     Upfront Equity Funded = Purchase Price − Deferred Payment; Total Exposure = Purchase Price + Assumed Unfunded;
 *     KS-PME (>= 1.00× benchmark) & CRITICAL KS-PME vs Direct Alpha Sign-Consistency Gate!
 *  4. Multi-Fund LP Portfolio Schedule (XLSX & PDF):
 *     Per-Fund Commitment/Paid-In/Unfunded & TVPI === DPI + RVPI Proofs + Duplicate Fund Guard +
 *     Paid-In-Weighted Portfolio TVPI Proof (catches simple-average TVPI presentation manipulation!)
 *  5. Fail-Closed Formula Integrity Gate, Multi-Currency Isolation (XLSX/PDF/Funds) & Warnings Surfacing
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

export interface PeLpCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type PeLpCheckKind =
  | "LP_EVAL_ERROR"
  | "LP_COMMITMENT_LIQUIDITY"
  | "LP_MULTIPLE_IDENTITIES"
  | "LP_SECONDARY_PME";

export interface PeLpAuditCheck {
  id: string;
  kind: PeLpCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULT" | "BPS";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: PeLpCellRef[];
}

export interface PeFundRow {
  fundName: string;
  row: number;
  vintageYear?: number;
  commitment?: number;
  paidIn?: number;
  unfunded?: number;
  distributions?: number;
  residualNav?: number;
  dpi?: number;
  rvpi?: number;
  tvpi?: number;
  netIrrPct?: number;
  ksPme?: number;
  refs?: Partial<
    Record<
      "commitment" | "paidIn" | "unfunded" | "distributions" | "residualNav" | "dpi" | "rvpi" | "tvpi" | "netIrrPct" | "ksPme",
      PeLpCellRef
    >
  >;
}

export interface PeLpMetrics {
  currency: string;
  // Commitment & Liquidity
  totalCommitment?: number;
  paidInCapital?: number;
  recallableDistributions?: number;
  unfundedCommitment?: number;
  calledPct?: number;
  targetAllocation?: number;
  overCommitmentRatioPct?: number;
  liquidReserves?: number;
  creditLineAvailable?: number;
  liquidityCoverageRatio?: number;
  // Core LP Multiples & Value Creation
  cumulativeDistributions?: number;
  residualNav?: number;
  totalValue?: number;
  netGainLoss?: number;
  dpi?: number;
  rvpi?: number;
  tvpi?: number;
  grossMoic?: number;
  grossIrrPct?: number;
  netIrrPct?: number;
  feeDragBps?: number;
  // Secondary Pricing & PME
  referenceNav?: number;
  purchasePricePctOfNav?: number;
  secondaryDiscountPct?: number;
  purchasePrice?: number;
  deferredPayment?: number;
  upfrontEquityFunded?: number;
  assumedUnfunded?: number;
  totalSecondaryExposure?: number;
  day1UpliftDollars?: number;
  day1UpliftPct?: number;
  ksPme?: number;
  directAlphaBps?: number;
  // Score
  lpScore: number;
  lpGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface PeLpAuditReport {
  version: string;
  evaluatedAtIso: string;
  sourceName: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: PeLpMetrics;
  fundSchedule: PeFundRow[];
  checks: PeLpAuditCheck[];
  warnings: string[];
}

export interface PeLpAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface PeLpAuditOptions {
  /** Maximum Over-Commitment Ratio (%) before Watch (default 130.0%) */
  maxOvercommitPct?: number;
  /** Minimum Unfunded Liquidity Coverage Ratio (x) before Watch (default 0.50x; <0.25x is FAIL) */
  minLiquidityCov?: number;
  /** Minimum Kaplan-Schoar PME (x) before public-market underperformance Watch (default 1.00x) */
  minPme?: number;
  /** Maximum Gross-to-Net IRR Fee Drag (bps) before Watch (default 600 bps) */
  maxFeeDragBps?: number;
  /** Materiality tolerance in currency units */
  materiality?: number;
  /** Optional explicit ISO-4217 currency override */
  currency?: string;
}

interface ExtractedItem {
  value: number;
  rawValue: number;
  isPctFormat: boolean;
  ref: PeLpCellRef;
  label: string;
  col: number;
  row: number;
  scale: number;
  currency?: string;
}

interface PeLpFieldMap {
  totalCommitment?: ExtractedItem;
  paidInCapital?: ExtractedItem;
  recallableDistributions?: ExtractedItem;
  unfundedCommitment?: ExtractedItem;
  calledPct?: ExtractedItem;
  targetAllocation?: ExtractedItem;
  overCommitmentRatioPct?: ExtractedItem;
  liquidReserves?: ExtractedItem;
  creditLineAvailable?: ExtractedItem;
  liquidityCoverageRatio?: ExtractedItem;

  cumulativeDistributions?: ExtractedItem;
  residualNav?: ExtractedItem;
  totalValue?: ExtractedItem;
  netGainLoss?: ExtractedItem;
  dpi?: ExtractedItem;
  rvpi?: ExtractedItem;
  tvpi?: ExtractedItem;
  grossMoic?: ExtractedItem;
  grossIrrPct?: ExtractedItem;
  netIrrPct?: ExtractedItem;
  feeDragBps?: ExtractedItem;

  referenceNav?: ExtractedItem;
  purchasePricePctOfNav?: ExtractedItem;
  secondaryDiscountPct?: ExtractedItem;
  purchasePrice?: ExtractedItem;
  deferredPayment?: ExtractedItem;
  upfrontEquityFunded?: ExtractedItem;
  assumedUnfunded?: ExtractedItem;
  totalSecondaryExposure?: ExtractedItem;
  day1UpliftDollars?: ExtractedItem;
  day1UpliftPct?: ExtractedItem;
  ksPme?: ExtractedItem;
  directAlphaBps?: ExtractedItem;
}

const EXCEL_ERR_RE = /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|FIELD!|UNKNOWN!|GETTING_DATA)$/i;

const LP_PCT_KEYS = new Set<keyof PeLpFieldMap>([
  "calledPct",
  "overCommitmentRatioPct",
  "grossIrrPct",
  "netIrrPct",
  "purchasePricePctOfNav",
  "secondaryDiscountPct",
  "day1UpliftPct",
]);

const LP_RATIO_PCT_KEYS = new Set<keyof PeLpFieldMap>([
  "overCommitmentRatioPct",
  "purchasePricePctOfNav",
]);

const LP_MULT_KEYS = new Set<keyof PeLpFieldMap>([
  "liquidityCoverageRatio",
  "dpi",
  "rvpi",
  "tvpi",
  "grossMoic",
  "ksPme",
]);

const LP_BPS_KEYS = new Set<keyof PeLpFieldMap>([
  "feeDragBps",
  "directAlphaBps",
]);

const LP_ANCHOR_KEYS = new Set<keyof PeLpFieldMap>([
  "dpi",
  "rvpi",
  "tvpi",
  "ksPme",
  "directAlphaBps",
  "unfundedCommitment",
  "paidInCapital",
  "overCommitmentRatioPct",
  "purchasePricePctOfNav",
  "secondaryDiscountPct",
  "day1UpliftDollars",
  "day1UpliftPct",
  "recallableDistributions",
]);

function isNonMoneyKey(k: keyof PeLpFieldMap): boolean {
  return LP_PCT_KEYS.has(k) || LP_MULT_KEYS.has(k) || LP_BPS_KEYS.has(k);
}

function normLabel(s: string): string {
  return s
    .toLowerCase()
    .replace(/[\u2010-\u2015\u2212]/g, "-")
    .replace(/\s+/g, " ")
    .trim();
}

function isIndexMarkerCell(s: string): boolean {
  const t = s.trim();
  if (!t) return true;
  if (/^\(?\d{1,3}[a-z]?\)?[.)]?$/i.test(t)) return true;
  if (/^\([a-z]\)$/i.test(t)) return true;
  if (/^[a-z]\)$/i.test(t)) return true;
  if (/^(?:i{1,3}|iv|v|vi{0,3}|ix|x)\.?$/i.test(t)) return true;
  return false;
}

// Day-1 RT133-03 hardened currency detector: US$ BEFORE S$, `(?<![A-Za-z])` on all 2-char prefixes!
function detectCurrencyFromNumFmt(fmt: string | undefined): string | undefined {
  if (!fmt) return undefined;
  const cleaned = fmt
    .replace(/\[[^\]]*\]/g, (m) => {
      if (/\[\$(?:€|EUR)/i.test(m)) return " __EUR__ ";
      if (/\[\$(?:£|GBP)/i.test(m)) return " __GBP__ ";
      if (/\[\$(?:¥|JPY)/i.test(m)) return " __JPY__ ";
      if (/\[\$(?:CNY|CN¥)/i.test(m)) return " __CNY__ ";
      if (/\[\$(?:CHF)/i.test(m)) return " __CHF__ ";
      if (/\[\$(?:CAD|C\$)/i.test(m)) return " __CAD__ ";
      if (/\[\$(?:AUD|A\$)/i.test(m)) return " __AUD__ ";
      if (/\[\$(?:NZD|NZ\$)/i.test(m)) return " __NZD__ ";
      if (/\[\$(?:HKD|HK\$)/i.test(m)) return " __HKD__ ";
      if (/\[\$(?:SGD|S\$)/i.test(m)) return " __SGD__ ";
      if (/\[\$(?:INR|₹)/i.test(m)) return " __INR__ ";
      if (/\[\$(?:KRW|₩)/i.test(m)) return " __KRW__ ";
      if (/\[\$(?:BRL|R\$)/i.test(m)) return " __BRL__ ";
      if (/\[\$(?:MXN|MX\$)/i.test(m)) return " __MXN__ ";
      if (/\[\$(?:TWD|NT\$)/i.test(m)) return " __TWD__ ";
      if (/\[\$(?:USD|US\$|\$-|\$)/i.test(m)) return " __USD__ ";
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
  if (/(?<![A-Za-z])\$/.test(cleaned)) return "USD";
  return undefined;
}

function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  if (/€|\bEUR\b/i.test(text)) return "EUR";
  if (/£|\bGBP\b/i.test(text)) return "GBP";
  if (/\bJPY\b|¥(?=\s*(?:\d|in\b|mm?|bn?|k\b))/i.test(text)) return "JPY";
  if (/\bCNY\b/i.test(text)) return "CNY";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/(?<![A-Za-z])US\$|\bUSD\b/i.test(text)) return "USD";
  if (/(?<![A-Za-z])(?:CA|C)\$|\bCAD\b/i.test(text)) return "CAD";
  if (/(?<![A-Za-z])(?:AU|A)\$|\bAUD\b/i.test(text)) return "AUD";
  if (/(?<![A-Za-z])NZ\$|\bNZD\b/i.test(text)) return "NZD";
  if (/(?<![A-Za-z])HK\$|\bHKD\b/i.test(text)) return "HKD";
  if (/(?<![A-Za-z])S\$|\bSGD\b/i.test(text)) return "SGD";
  if (/₹|\bINR\b/i.test(text)) return "INR";
  if (/₩|\bKRW\b/i.test(text)) return "KRW";
  if (/(?<![A-Za-z])R\$|\bBRL\b/i.test(text)) return "BRL";
  if (/(?<![A-Za-z])MX\$|\bMXN\b/i.test(text)) return "MXN";
  if (/(?<![A-Za-z])NT\$|\bTWD\b/i.test(text)) return "TWD";
  if (/(?<![A-Za-z])\$/.test(text)) return "USD";
  return undefined;
}

const CCY_TOK = "(?:(?:us|ca|au|nz|hk|mx|nt|c|a|s|r)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|cny|hkd|sgd|inr|krw|brl|mxn|twd)";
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

function detectUnitScaleFromLabel(label: string): number | undefined {
  if (BILLION_LABEL_RE.test(label)) return 1e9;
  if (MILLION_LABEL_RE.test(label)) return 1e6;
  if (THOUSAND_LABEL_RE.test(label)) return 1e3;
  return undefined;
}

function normalizeSpacedWordSuffix(raw: string): { text: string; wordScale: number } {
  const strippedCcy = raw.trim().replace(/(?<![A-Za-z])(?:US|CA|AU|NZ|HK|MX|NT|C|A|S|R)\$/i, "$");
  const m = /^(.+?)\s+(billions?|bn|millions?|mn|thousands?)\s*$/i.exec(strippedCcy);
  if (!m) return { text: strippedCcy, wordScale: 1 };
  const u = m[2]!.toLowerCase();
  if (u.startsWith("b")) return { text: m[1]!.trim(), wordScale: 1e9 };
  if (u.startsWith("m")) return { text: m[1]!.trim(), wordScale: 1e6 };
  return { text: m[1]!.trim(), wordScale: 1e3 };
}

function classifyPeLpLabel(rawLabel: string): keyof PeLpFieldMap | undefined {
  const s = normLabel(rawLabel);
  if (!s || s.length > 140) return undefined;

  const isPctHint = /(?:\(%\)|%|\b(?:pct|percent|rate|irr|discount|uplift\s*%|ratio)\b)/i.test(s);
  const isMoneyHint =
    /(?:\(\s*(?:(?:us|ca|au|nz|hk|s|r)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|chf|jpy|hkd|sgd)?\s*(?:mm?|mn|k|bn|b)?\s*\)|[$€£¥₹₩]|\b(?:dollars?|amount|capital|cash|reserves?|price|payment|exposure|gain|loss|value|millions?|thousands?|billions?)\b)/i.test(
      s,
    );

  // 1. Commitment & Liquidity (RT134-01 + RT134-07 hardened: no \b before/after % or ), full ILPA/Burgiss/Preqin aliases!)
  if (/\b(?:total\s*(?:lp\s*|fund\s*|portfolio\s*)?commitments?|aggregate\s*commitments?|committed\s*capital)\b/.test(s) && !isPctHint && !/\b(?:unfunded|assumed|over[\s-]*commitment)\b/.test(s)) {
    return "totalCommitment";
  }
  if (/\b(?:paid[\s-]*in\s*capital|called\s*capital|capital\s*called|capital\s*contributions?|cumulative\s*(?:paid[\s-]*in|contributions|capital\s*calls)|contributions\s*to\s*date)\b/.test(s) && !isPctHint) {
    return "paidInCapital";
  }
  if (/\b(?:recallable\s*(?:distributions?|capital)|recycled\s*(?:distributions?|capital))\b/.test(s) && !isPctHint) {
    return "recallableDistributions";
  }
  if (/\b(?:assumed\s*unfunded(?:\s*commitments?)?|secondary\s*unfunded(?:\s*commitments?)?)\b/.test(s) && !isPctHint) {
    return "assumedUnfunded";
  }
  if (/\b(?:unfunded\s*(?:commitments?|liability|liabilities)|remaining\s*unfunded|dry\s*powder|uncalled\s*commitments?|total\s*unfunded)\b/.test(s) && !isPctHint && !/\bcoverage\b/.test(s)) {
    return "unfundedCommitment";
  }
  if (/\b(?:called|paid[\s-]*in|pic)\s*(?:\(\s*(?:%|pct|percent|ratio)\s*\)|%|pct\b|percent\b|ratio\b)|\bpercent\s*called\b/.test(s) && !isMoneyHint) {
    return "calledPct";
  }
  if (/\b(?:target\s*(?:pe\s*|private\s*equity\s*|lp\s*)?allocation|target\s*nav|target\s*exposure)\b/.test(s) && !isPctHint) {
    return "targetAllocation";
  }
  if (/\bover[\s-]*commitment\s*(?:\(\s*(?:%|pct|percent|ratio)\s*\)|ratio\b|%|pct\b|percent\b)|\bcommitment[\s-]*to[\s-]*allocation\b/.test(s)) {
    return "overCommitmentRatioPct";
  }
  if (/\b(?:cash\s*(?:&|and)\s*liquid\s*reserves?|liquid\s*reserves?|lp\s*liquidity\s*reserves?|available\s*cash\s*reserves?)\b/.test(s) && !isPctHint) {
    return "liquidReserves";
  }
  if (/\b(?:credit\s*line\s*available|subscription\s*(?:credit\s*)?line(?:\s*available)?|revolver\s*availability|nav\s*facility(?:\s*available)?)\b/.test(s) && !isPctHint) {
    return "creditLineAvailable";
  }
  if (/\b(?:unfunded\s*liquidity\s*coverage|liquidity\s*coverage\s*(?:ratio|multiple)?|dry\s*powder\s*coverage)\b/.test(s)) {
    return "liquidityCoverageRatio";
  }

  // 2. Core LP Multiples & Value Creation (RT134-01 + RT134-02: totalValue BEFORE cumulativeDistributions; grossMoic BEFORE tvpi!)
  if (/\b(?:total\s*(?:lp\s*|portfolio\s*)?value(?:\s*\(dist\s*\+\s*nav\))?|(?:total\s*)?distributions?\s*\+\s*nav)\b/.test(s) && !isPctHint) {
    return "totalValue";
  }
  if (/\b(?:cumulative\s*distributions?|total\s*(?:lp\s*)?distributions?|realized\s*distributions?|distributions\s*to\s*date)\b/.test(s) && !isPctHint && !/\brecallable\b|\+\s*nav\b/.test(s)) {
    return "cumulativeDistributions";
  }
  if (/\b(?:reference\s*nav|pricing\s*date\s*nav|seller\s*nav|secondary\s*reference\s*nav)\b/.test(s) && !isPctHint && !/%|\b(?:pct|price|discount)\b/.test(s)) {
    return "referenceNav";
  }
  if (/\b(?:residual\s*(?:nav|fair\s*value)|remaining\s*(?:fair\s*)?value|ending\s*nav|portfolio\s*nav|fair\s*market\s*value(?:\s*\(nav\))?|net\s*asset\s*value(?:\s*\(nav\))?)/.test(s) && !isPctHint) {
    return "residualNav";
  }
  if (/\b(?:net\s*gain(?:\s*\/\s*\(?loss\)?)?|total\s*net\s*gain|net\s*value\s*created|lp\s*net\s*profit)\b/.test(s) && !isPctHint) {
    return "netGainLoss";
  }
  if (/\b(?:dpi|distributions?\s*to\s*paid[\s-]*in)\b/.test(s) && !isMoneyHint) return "dpi";
  if (/\b(?:rvpi|residual\s*value\s*to\s*paid[\s-]*in)\b/.test(s) && !isMoneyHint) return "rvpi";
  if (/\b(?:gross\s*moic|gross\s*tvpi|gross\s*multiple)\b/.test(s) && !isMoneyHint) return "grossMoic";
  if (/\b(?:net\s*tvpi|tvpi|total\s*value\s*to\s*paid[\s-]*in|net\s*moic|net\s*multiple)\b/.test(s) && !isMoneyHint && !/\bgross\b/.test(s)) return "tvpi";
  if (/\b(?:gross\s*(?:portfolio\s*|fund\s*)?irr)\b/.test(s)) return "grossIrrPct";
  if (/\b(?:net\s*(?:lp\s*|portfolio\s*|fund\s*)?irr)\b/.test(s)) return "netIrrPct";
  if (/\b(?:gross[\s-]*to[\s-]*net\s*(?:fee\s*)?drag|fee\s*(?:&|and)?\s*carry\s*drag|irr\s*fee\s*drag|fee\s*drag)\b/.test(s) && !isMoneyHint) return "feeDragBps";

  // 3. Secondary Pricing, Day-1 Uplift & PME (RT134-01: support "(% of NAV)" & "% of NAV" without \b before % or after )!)
  if (
    /(?:\b(?:secondary\s*)?(?:purchase\s*price|pricing)\s*(?:\(\s*(?:as\s*)?(?:%|pct|percent)\s*of\s*(?:reference\s*)?nav\s*\)|(?:as\s*)?(?:%|pct|percent)\s*of\s*(?:reference\s*)?nav|\(\s*%\s*\))|(?:^|[\s(])(?:%|pct|percent)\s*of\s*(?:reference\s*)?nav(?:\)|$|\s))/.test(
      s,
    )
  ) {
    return "purchasePricePctOfNav";
  }
  if (/\b(?:secondary\s*discount(?:\s*to\s*nav)?|discount\s*(?:\/\s*\(?premium\)?\s*)?to\s*nav|nav\s*discount)\b/.test(s)) {
    if (isMoneyHint && !isPctHint) return "day1UpliftDollars";
    return "secondaryDiscountPct";
  }
  if (/\b(?:secondary\s*purchase\s*price|headline\s*purchase\s*price|purchase\s*price)\b/.test(s) && !isPctHint && !/(?:%|pct|percent)\s*of\s*nav\b/.test(s)) {
    return "purchasePrice";
  }
  if (/\b(?:deferred\s*payment|seller\s*financing|deferred\s*consideration)\b/.test(s) && !isPctHint) {
    return "deferredPayment";
  }
  if (/\b(?:upfront\s*(?:equity\s*)?(?:funded|payment|cash)|closing\s*cash\s*payment)\b/.test(s) && !isPctHint) {
    return "upfrontEquityFunded";
  }
  if (/\b(?:total\s*secondary\s*exposure|all[\s-]*in\s*secondary\s*exposure|purchase\s*price\s*\+\s*unfunded)\b/.test(s) && !isPctHint) {
    return "totalSecondaryExposure";
  }
  if (/\b(?:day[\s-]*1\s*(?:implied\s*)?uplift|immediate\s*nav\s*uplift|secondary\s*nav\s*uplift)\b/.test(s)) {
    if (isPctHint && !isMoneyHint) return "day1UpliftPct";
    return "day1UpliftDollars";
  }
  if (/\b(?:ks[\s-]*pme|kaplan[\s-]*schoar\s*pme|public\s*market\s*equivalent(?:\s*\(pme\))?|\bpme\b)\b/.test(s) && !isMoneyHint && !/\balpha\b/.test(s)) {
    return "ksPme";
  }
  if (/\b(?:direct\s*alpha|pme\s*alpha|excess\s*return\s*vs\s*pme)\b/.test(s)) {
    return "directAlphaBps";
  }

  return undefined;
}

function parsePeLpCellValue(
  cell: XlsxCellModel,
  key: keyof PeLpFieldMap,
  sheetScale: number,
  rowLabel: string,
): { value: number; rawValue: number; isPctFormat: boolean; currency?: string } | undefined {
  const numFmt = cell.numFmt ?? "";
  const isPctFmt = /%/.test(numFmt) && !/["'][^"']*%[^"']*["']/.test(numFmt);
  const fmtCcy = detectCurrencyFromNumFmt(numFmt);
  const rawVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  const isRatioPct = LP_RATIO_PCT_KEYS.has(key);
  const labelSaysBps = /\bbps\b/i.test(rowLabel);
  const labelSaysPct = /%|\b(?:pct|percent)\b/i.test(rowLabel);

  if (typeof rawVal === "number" && Number.isFinite(rawVal)) {
    if (LP_PCT_KEYS.has(key)) {
      const pctVal = isPctFmt
        ? rawVal * 100
        : isRatioPct
          ? rawVal > 0 && rawVal <= 5.0
            ? rawVal * 100
            : rawVal
          : Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 1.0
            ? rawVal * 100
            : rawVal;
      return { value: pctVal, rawValue: rawVal, isPctFormat: isPctFmt, currency: fmtCcy };
    }
    if (LP_BPS_KEYS.has(key)) {
      // RT134-08: Honor explicit row label unit hints (`(bps)` vs `(%)`/`(pct)`)!
      const bpsVal = isPctFmt
        ? rawVal * 10_000
        : labelSaysBps
          ? rawVal
          : labelSaysPct
            ? rawVal * 100
            : Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 0.25
              ? rawVal * 10_000
              : rawVal;
      return { value: bpsVal, rawValue: rawVal, isPctFormat: isPctFmt, currency: fmtCcy };
    }
    if (LP_MULT_KEYS.has(key)) {
      return { value: rawVal, rawValue: rawVal, isPctFormat: false, currency: fmtCcy };
    }
    const labelScale = detectUnitScaleFromLabel(rowLabel);
    const scale = labelScale ?? sheetScale;
    return { value: rawVal * scale, rawValue: rawVal, isPctFormat: false, currency: fmtCcy };
  }

  if (typeof rawVal === "string") {
    const t = rawVal.trim();
    if (!t || EXCEL_ERR_RE.test(t) || /^(?:—|–|-|n\/a|na|tbd|nr|none|nm)$/i.test(t)) return undefined;
    const isBpsTxt = /\bbps\b/i.test(t);
    const isPctTxt = /%/.test(t);
    const txtCcy = detectCurrencyFromText(t);
    const cleanedMult = LP_MULT_KEYS.has(key) ? t.replace(/[x×]\s*$/i, "").trim() : t;
    const { text: normT, wordScale } = normalizeSpacedWordSuffix(cleanedMult);
    const parsed = parseFinancialNumber(normT, { bannerScale: 1n, allowYearLikeNumber: false });
    if (!parsed) return undefined;
    const num = Number(parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(num)) return undefined;
    if (LP_PCT_KEYS.has(key)) {
      const val = isPctTxt
        ? num
        : isRatioPct
          ? num > 0 && num <= 5.0
            ? num * 100
            : num
          : Math.abs(num) > 0 && Math.abs(num) <= 1.0
            ? num * 100
            : num;
      return { value: val, rawValue: num, isPctFormat: isPctTxt, currency: txtCcy ?? fmtCcy };
    }
    if (LP_BPS_KEYS.has(key)) {
      const val = isBpsTxt
        ? num
        : isPctTxt
          ? num * 100
          : labelSaysBps
            ? num
            : labelSaysPct
              ? num * 100
              : Math.abs(num) > 0 && Math.abs(num) <= 0.25
                ? num * 10_000
                : num;
      return { value: val, rawValue: num, isPctFormat: isPctTxt, currency: txtCcy ?? fmtCcy };
    }
    if (LP_MULT_KEYS.has(key)) {
      return { value: num, rawValue: num, isPctFormat: false, currency: txtCcy ?? fmtCcy };
    }
    const hasInlineUnit = parsed.scaleMultiplier > 1n || wordScale > 1;
    const labelScale = detectUnitScaleFromLabel(rowLabel);
    const scale = hasInlineUnit ? wordScale : (labelScale ?? sheetScale);
    return { value: num * scale, rawValue: num, isPctFormat: false, currency: txtCcy ?? fmtCcy };
  }
  return undefined;
}

function parseGenericFundCell(
  cell: XlsxCellModel,
  kind: "MONEY" | "PCT" | "MULT" | "YEAR",
  sheetScale: number,
  colHeaderScale?: number,
): { value: number; currency?: string } | undefined {
  const numFmt = cell.numFmt ?? "";
  const isPctFmt = /%/.test(numFmt) && !/["'][^"']*%[^"']*["']/.test(numFmt);
  const fmtCcy = detectCurrencyFromNumFmt(numFmt);
  const rawVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;

  if (typeof rawVal === "number" && Number.isFinite(rawVal)) {
    if (kind === "YEAR") return rawVal >= 1980 && rawVal <= 2100 ? { value: Math.trunc(rawVal) } : undefined;
    if (kind === "PCT") return { value: isPctFmt ? rawVal * 100 : Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 1.0 ? rawVal * 100 : rawVal, currency: fmtCcy };
    if (kind === "MULT") return { value: rawVal, currency: fmtCcy };
    return { value: rawVal * (colHeaderScale ?? sheetScale), currency: fmtCcy };
  }
  if (typeof rawVal === "string") {
    const t = rawVal.trim();
    if (!t || EXCEL_ERR_RE.test(t) || /^(?:—|–|-|n\/a|na|tbd|nr|none|nm)$/i.test(t)) return undefined;
    if (kind === "YEAR") {
      const ym = /\b((?:19|20)\d{2})\b/.exec(t);
      return ym ? { value: Number(ym[1]) } : undefined;
    }
    const isPctTxt = /%/.test(t);
    const txtCcy = detectCurrencyFromText(t);
    const cleaned = kind === "MULT" ? t.replace(/[x×]\s*$/i, "").trim() : t;
    const { text: normT, wordScale } = normalizeSpacedWordSuffix(cleaned);
    const parsed = parseFinancialNumber(normT, { bannerScale: 1n, allowYearLikeNumber: false });
    if (!parsed) return undefined;
    const num = Number(parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(num)) return undefined;
    if (kind === "PCT") return { value: isPctTxt ? num : Math.abs(num) > 0 && Math.abs(num) <= 1.0 ? num * 100 : num, currency: txtCcy ?? fmtCcy };
    if (kind === "MULT") return { value: num, currency: txtCcy ?? fmtCcy };
    const hasInlineUnit = parsed.scaleMultiplier > 1n || wordScale > 1;
    return { value: num * (hasInlineUnit ? wordScale : (colHeaderScale ?? sheetScale)), currency: txtCcy ?? fmtCcy };
  }
  return undefined;
}

// RT134-04: Match `FoF_Def` / `PE_FoF` tab names and `%\s*of\s*nav` / secondary pricing anchors cleanly!
function sheetLooksLikePeLp(sheet: XlsxSheetModel): boolean {
  const sn = sheet.name.toLowerCase();
  if (/(?:(?:^|[\s_-])fof(?:$|[\s_-])|fund[\s_-]*of[\s_-]*funds|secondary|lp[\s_-]*portfolio|j[\s_-]*curve|tvpi|pme|vintage)/.test(sn)) return true;
  let hits = 0;
  for (const c of sheet.cells.values()) {
    const v = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
    if (typeof v === "string") {
      const s = v.toLowerCase();
      if (
        /%\s*of\s*(?:reference\s*)?nav|\b(?:tvpi|dpi|rvpi|ks[\s-]*pme|kaplan[\s-]*schoar|direct\s*alpha|unfunded\s*(?:commitment|liability)|over[\s-]*commitment|paid[\s-]*in\s*capital|secondary\s*discount|secondary\s*purchase\s*price|reference\s*nav|upfront\s*equity\s*funded|day[\s-]*1\s*(?:implied\s*)?uplift|recallable\s*(?:distribution|capital))\b/.test(
          s,
        )
      ) {
        hits++;
        if (hits >= 2) return true;
      }
    }
  }
  return false;
}

// RT134-05: Strict total-row predicate so real funds like "Total Return PE Fund IV" are NEVER truncated while "Grand Total" IS excluded!
function isSummaryTotalRowLabel(label: string): boolean {
  const s = normLabel(label);
  if (!s) return false;
  if (/\b(?:fund|partners|lp|capital|ventures?|buyout|growth|opportunities|credit|equity\s+[ivx]+|iii|iv|vi?)\b/i.test(s)) {
    return false;
  }
  return (
    /^(?:(?:grand|portfolio|sub)[\s-]*)?totals?(?:\s*\([^)]*\))?\s*:?$/i.test(s) ||
    /^(?:total\s+(?:portfolio|funds?|all|commitments?|lp|nav)|weighted\s*average|simple\s*average|portfolio\s*summary|summary)\s*:?$/i.test(s)
  );
}

interface SheetExtractionResult {
  fields: PeLpFieldMap;
  fieldCount: number;
  anchorCount: number;
  fundSchedule: PeFundRow[];
  evalErrors: Array<{ sheet: string; address: string; code: string }>;
  currencyVotes: Map<string, number>;
  scale: number;
  sheetName: string;
  warnings: string[];
  duplicateFunds: string[];
}

function extractFromXlsxSheet(sheet: XlsxSheetModel): SheetExtractionResult {
  const fields: PeLpFieldMap = {};
  const fundSchedule: PeFundRow[] = [];
  const evalErrors: Array<{ sheet: string; address: string; code: string }> = [];
  const currencyVotes = new Map<string, number>();
  const sheetWarnings: string[] = [];
  const duplicateFunds: string[] = [];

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

  // RT134-03: Give explicit sheet banner currency priority (+10 votes) so a single conflicting inline cell ("€90") NEVER outvotes "$ in millions"!
  let sheetScale = 1;
  let bannerCurrency: string | undefined;
  for (let r = 1; r <= Math.min(8, maxRow); r++) {
    const rowCells = byRow.get(r);
    if (!rowCells) continue;
    for (const c of rowCells) {
      const v = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
      if (typeof v !== "string") continue;
      if (sheetScale === 1) {
        const sc = Number(detectScaleBanner(v));
        if (sc > 1) sheetScale = sc;
      }
      const ccy = detectCurrencyFromText(v);
      if (ccy) {
        if (!bannerCurrency) bannerCurrency = ccy;
        currencyVotes.set(ccy, (currencyVotes.get(ccy) ?? 0) + 10);
      }
    }
  }

  let sheetDominantCcy: string | undefined = bannerCurrency;
  if (!sheetDominantCcy) {
    let bestV = 0;
    for (const [c, v] of currencyVotes.entries()) {
      if (v > bestV) {
        bestV = v;
        sheetDominantCcy = c;
      }
    }
  }

  // RT134-06 + RT134-14: Score ALL candidate fund tables (preferring explicit Fund/Manager labelCol, Vintage/Commitment cols & higher metric count) so summary tables above never hijack fundSchedule!
  interface FundColMap {
    headerRow: number;
    labelCol: number;
    hasExplicitLabelHeader: boolean;
    score: number;
    vintageCol?: number;
    commCol?: number;
    commScale?: number;
    paidCol?: number;
    paidScale?: number;
    unfundedCol?: number;
    unfundedScale?: number;
    distCol?: number;
    distScale?: number;
    navCol?: number;
    navScale?: number;
    dpiCol?: number;
    rvpiCol?: number;
    tvpiCol?: number;
    irrCol?: number;
    pmeCol?: number;
  }

  const candidateFundTables: FundColMap[] = [];
  for (let r = 1; r <= maxRow; r++) {
    const rowCells = byRow.get(r);
    if (!rowCells || rowCells.length < 4) continue;
    let labelCol: number | undefined;
    let hasExplicitLabelHeader = false;
    let vintageCol: number | undefined;
    let commCol: number | undefined;
    let commScale: number | undefined;
    let paidCol: number | undefined;
    let paidScale: number | undefined;
    let unfundedCol: number | undefined;
    let unfundedScale: number | undefined;
    let distCol: number | undefined;
    let distScale: number | undefined;
    let navCol: number | undefined;
    let navScale: number | undefined;
    let dpiCol: number | undefined;
    let rvpiCol: number | undefined;
    let tvpiCol: number | undefined;
    let irrCol: number | undefined;
    let pmeCol: number | undefined;

    for (const c of rowCells) {
      const v = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
      if (typeof v !== "string") continue;
      const h = normLabel(v);
      if (!h) continue;
      if (/\b(?:fund(?:\s*name)?|manager|partnership|vehicle|underlying\s*fund|gp)\b/.test(h) && labelCol === undefined) {
        labelCol = c.col;
        hasExplicitLabelHeader = true;
      } else if (/\bvintage\b/.test(h) && vintageCol === undefined) {
        vintageCol = c.col;
      } else if (/\bunfunded\b|\buncalled\b|\bdry\s*powder\b/.test(h) && unfundedCol === undefined) {
        unfundedCol = c.col;
        unfundedScale = detectUnitScaleFromLabel(v);
      } else if (/\bcommitment\b|\bcommitted\b/.test(h) && commCol === undefined) {
        commCol = c.col;
        commScale = detectUnitScaleFromLabel(v);
      } else if (/\b(?:paid[\s-]*in|called|contributions?)\b/.test(h) && !/%|\bpct\b|\bpercent\b/.test(h) && paidCol === undefined) {
        paidCol = c.col;
        paidScale = detectUnitScaleFromLabel(v);
      } else if (/\bdistributions?\b/.test(h) && !/\b(?:dpi|recallable)\b/.test(h) && distCol === undefined) {
        distCol = c.col;
        distScale = detectUnitScaleFromLabel(v);
      } else if (/\b(?:nav|residual\s*value|fmv|fair\s*value)\b/.test(h) && !/%|\b(?:rvpi|pct|percent|discount)\b/.test(h) && navCol === undefined) {
        navCol = c.col;
        navScale = detectUnitScaleFromLabel(v);
      } else if (/\bdpi\b/.test(h) && dpiCol === undefined) {
        dpiCol = c.col;
      } else if (/\brvpi\b/.test(h) && rvpiCol === undefined) {
        rvpiCol = c.col;
      } else if (/\btvpi\b|\bmoic\b/.test(h) && !/\bgross\b/.test(h) && tvpiCol === undefined) {
        tvpiCol = c.col;
      } else if (/\birr\b/.test(h) && irrCol === undefined) {
        irrCol = c.col;
      } else if (/\bpme\b/.test(h) && pmeCol === undefined) {
        pmeCol = c.col;
      }
    }

    const metricCols = [commCol, paidCol, unfundedCol, distCol, navCol, dpiCol, rvpiCol, tvpiCol, irrCol, pmeCol].filter((x) => x !== undefined).length;
    const hasCoreLpCol = dpiCol !== undefined || rvpiCol !== undefined || tvpiCol !== undefined || (paidCol !== undefined && (navCol !== undefined || distCol !== undefined));
    if (hasCoreLpCol && metricCols >= 3) {
      const score =
        metricCols * 3 +
        (hasExplicitLabelHeader ? 25 : 0) +
        (vintageCol !== undefined ? 12 : 0) +
        (commCol !== undefined ? 8 : 0);
      candidateFundTables.push({
        headerRow: r,
        labelCol: labelCol ?? rowCells[0]!.col,
        hasExplicitLabelHeader,
        score,
        vintageCol,
        commCol,
        commScale,
        paidCol,
        paidScale,
        unfundedCol,
        unfundedScale,
        distCol,
        distScale,
        navCol,
        navScale,
        dpiCol,
        rvpiCol,
        tvpiCol,
        irrCol,
        pmeCol,
      });
    }
  }
  candidateFundTables.sort((a, b) => b.score - a.score);
  const fundTable = candidateFundTables[0];

  const fundRowNumbers = new Set<number>();
  if (fundTable) {
    fundRowNumbers.add(fundTable.headerRow);
    const seenFundNames = new Set<string>();
    const firstDataCol = Math.min(
      ...[
        fundTable.vintageCol,
        fundTable.commCol,
        fundTable.paidCol,
        fundTable.unfundedCol,
        fundTable.distCol,
        fundTable.navCol,
        fundTable.dpiCol,
        fundTable.rvpiCol,
        fundTable.tvpiCol,
        fundTable.irrCol,
        fundTable.pmeCol,
      ].filter((x): x is number => x !== undefined),
    );
    let blankStreak = 0;

    for (let r = fundTable.headerRow + 1; r <= maxRow; r++) {
      const rowCells = byRow.get(r);
      if (!rowCells || rowCells.length === 0) {
        if (fundSchedule.length > 0) {
          blankStreak++;
          if (blankStreak > 1) break;
        }
        continue;
      }
      const byCol = new Map<number, XlsxCellModel>();
      for (const c of rowCells) byCol.set(c.col, c);

      let labelCell = byCol.get(fundTable.labelCol);
      let labelText =
        labelCell && typeof (labelCell.evaluatedValue ?? labelCell.cachedValue) === "string"
          ? String(labelCell.evaluatedValue ?? labelCell.cachedValue).trim()
          : "";
      if (isIndexMarkerCell(labelText)) {
        const alt = rowCells.find(
          (c) => c.col > fundTable!.labelCol && c.col < firstDataCol && typeof (c.evaluatedValue ?? c.cachedValue) === "string",
        );
        if (alt) {
          labelCell = alt;
          labelText = String(alt.evaluatedValue ?? alt.cachedValue).trim();
        }
      }
      if (!labelText) {
        if (fundSchedule.length > 0) {
          blankStreak++;
          if (blankStreak > 1) break;
        }
        continue;
      }
      if (/\bsubtotal\b/i.test(labelText)) continue;
      if (isSummaryTotalRowLabel(labelText)) {
        break;
      }
      blankStreak = 0;

      const rowObj: PeFundRow = { fundName: labelText, row: r, refs: {} };
      const mkRef = (c: XlsxCellModel): PeLpCellRef => ({ sheet: sheet.name, address: c.address, label: labelText, sourceKind: "xlsx" });

      const acceptMoney = (c: XlsxCellModel, p: { value: number; currency?: string }): boolean => {
        if (p.currency) {
          if (!sheetDominantCcy) sheetDominantCcy = p.currency;
          else if (p.currency !== sheetDominantCcy) {
            sheetWarnings.push(`Ignored mixed-currency fund cell ${sheet.name}!${c.address} (${p.currency} vs ${sheetDominantCcy}).`);
            return false;
          }
          currencyVotes.set(p.currency, (currencyVotes.get(p.currency) ?? 0) + 1);
        }
        return true;
      };

      if (fundTable.vintageCol !== undefined) {
        const c = byCol.get(fundTable.vintageCol);
        if (c) {
          const p = parseGenericFundCell(c, "YEAR", sheetScale);
          if (p) rowObj.vintageYear = p.value;
        }
      }
      if (fundTable.commCol !== undefined) {
        const c = byCol.get(fundTable.commCol);
        if (c) {
          const p = parseGenericFundCell(c, "MONEY", sheetScale, fundTable.commScale);
          if (p && acceptMoney(c, p)) {
            rowObj.commitment = p.value;
            rowObj.refs!.commitment = mkRef(c);
          }
        }
      }
      if (fundTable.paidCol !== undefined) {
        const c = byCol.get(fundTable.paidCol);
        if (c) {
          const p = parseGenericFundCell(c, "MONEY", sheetScale, fundTable.paidScale);
          if (p && acceptMoney(c, p)) {
            rowObj.paidIn = p.value;
            rowObj.refs!.paidIn = mkRef(c);
          }
        }
      }
      if (fundTable.unfundedCol !== undefined) {
        const c = byCol.get(fundTable.unfundedCol);
        if (c) {
          const p = parseGenericFundCell(c, "MONEY", sheetScale, fundTable.unfundedScale);
          if (p && acceptMoney(c, p)) {
            rowObj.unfunded = p.value;
            rowObj.refs!.unfunded = mkRef(c);
          }
        }
      }
      if (fundTable.distCol !== undefined) {
        const c = byCol.get(fundTable.distCol);
        if (c) {
          const p = parseGenericFundCell(c, "MONEY", sheetScale, fundTable.distScale);
          if (p && acceptMoney(c, p)) {
            rowObj.distributions = p.value;
            rowObj.refs!.distributions = mkRef(c);
          }
        }
      }
      if (fundTable.navCol !== undefined) {
        const c = byCol.get(fundTable.navCol);
        if (c) {
          const p = parseGenericFundCell(c, "MONEY", sheetScale, fundTable.navScale);
          if (p && acceptMoney(c, p)) {
            rowObj.residualNav = p.value;
            rowObj.refs!.residualNav = mkRef(c);
          }
        }
      }
      if (fundTable.dpiCol !== undefined) {
        const c = byCol.get(fundTable.dpiCol);
        if (c) {
          const p = parseGenericFundCell(c, "MULT", sheetScale);
          if (p) {
            rowObj.dpi = p.value;
            rowObj.refs!.dpi = mkRef(c);
          }
        }
      }
      if (fundTable.rvpiCol !== undefined) {
        const c = byCol.get(fundTable.rvpiCol);
        if (c) {
          const p = parseGenericFundCell(c, "MULT", sheetScale);
          if (p) {
            rowObj.rvpi = p.value;
            rowObj.refs!.rvpi = mkRef(c);
          }
        }
      }
      if (fundTable.tvpiCol !== undefined) {
        const c = byCol.get(fundTable.tvpiCol);
        if (c) {
          const p = parseGenericFundCell(c, "MULT", sheetScale);
          if (p) {
            rowObj.tvpi = p.value;
            rowObj.refs!.tvpi = mkRef(c);
          }
        }
      }
      if (fundTable.irrCol !== undefined) {
        const c = byCol.get(fundTable.irrCol);
        if (c) {
          const p = parseGenericFundCell(c, "PCT", sheetScale);
          if (p) {
            rowObj.netIrrPct = p.value;
            rowObj.refs!.netIrrPct = mkRef(c);
          }
        }
      }
      if (fundTable.pmeCol !== undefined) {
        const c = byCol.get(fundTable.pmeCol);
        if (c) {
          const p = parseGenericFundCell(c, "MULT", sheetScale);
          if (p) {
            rowObj.ksPme = p.value;
            rowObj.refs!.ksPme = mkRef(c);
          }
        }
      }

      const populatedCount = [rowObj.commitment, rowObj.paidIn, rowObj.unfunded, rowObj.distributions, rowObj.residualNav, rowObj.dpi, rowObj.rvpi, rowObj.tvpi].filter(
        (x) => x !== undefined,
      ).length;
      if (populatedCount >= 2) {
        const nk = normLabel(labelText);
        if (seenFundNames.has(nk)) duplicateFunds.push(labelText);
        seenFundNames.add(nk);
        fundSchedule.push(rowObj);
        fundRowNumbers.add(r);
      } else if (fundSchedule.length > 0) {
        break;
      }
    }
  }

  // Second pass: key-value LP summary metrics
  for (let r = 1; r <= maxRow; r++) {
    if (fundRowNumbers.has(r)) continue;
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

    const key = classifyPeLpLabel(labelText);
    if (!key) continue;

    for (const vc of rowCells) {
      if (vc.col <= labelCell.col) continue;
      const parsed = parsePeLpCellValue(vc, key, sheetScale, labelText);
      if (!parsed) continue;
      // RT134-03: Enforce same-sheet mixed-currency isolation on key-value monetary cells against latched banner/sheetDominantCcy!
      if (parsed.currency && !isNonMoneyKey(key)) {
        if (sheetDominantCcy && parsed.currency !== sheetDominantCcy) {
          sheetWarnings.push(`Ignored mixed-currency cell ${sheet.name}!${vc.address} (${parsed.currency} vs sheet currency ${sheetDominantCcy}).`);
          break;
        }
        if (!sheetDominantCcy) sheetDominantCcy = parsed.currency;
      }
      if (!fields[key]) {
        fields[key] = {
          value: parsed.value,
          rawValue: parsed.rawValue,
          isPctFormat: parsed.isPctFormat,
          ref: { sheet: sheet.name, address: vc.address, label: labelText, sourceKind: "xlsx" },
          label: labelText,
          col: vc.col,
          row: r,
          scale: sheetScale,
          currency: parsed.currency,
        };
        if (parsed.currency && !isNonMoneyKey(key)) {
          currencyVotes.set(parsed.currency, (currencyVotes.get(parsed.currency) ?? 0) + 2);
        }
      }
      break;
    }
  }

  const fieldKeys = Object.keys(fields) as Array<keyof PeLpFieldMap>;
  const anchorCount = fieldKeys.filter((k) => LP_ANCHOR_KEYS.has(k)).length + (fundSchedule.length >= 2 ? 3 : 0);

  return {
    fields,
    fieldCount: fieldKeys.length,
    anchorCount,
    fundSchedule,
    evalErrors,
    currencyVotes,
    scale: sheetScale,
    sheetName: sheet.name,
    warnings: sheetWarnings,
    duplicateFunds,
  };
}

interface PdfExtractionSummary {
  fields: PeLpFieldMap;
  fieldCount: number;
  anchorCount: number;
  fundSchedule: PeFundRow[];
  currencyVotes: Map<string, number>;
  warnings: string[];
  duplicateFunds: string[];
}

function extractFromPdf(pdfDoc: PdfExtractionResult, overrideCurrency?: string): PdfExtractionSummary {
  const fields: PeLpFieldMap = {};
  const fundSchedule: PeFundRow[] = [];
  const currencyVotes = new Map<string, number>();
  const warnings: string[] = [];
  const duplicateFunds: string[] = [];
  const seenFunds = new Set<string>();
  let primaryCcy: string | undefined = overrideCurrency?.toUpperCase();

  for (const tbl of pdfDoc.tables) {
    const tblScale = Number(tbl.bannerScale ?? 1n);
    const tblBannerText = [tbl.title ?? "", tbl.bannerText ?? "", ...(tbl.headers ?? [])].join(" ");
    const tblCcy = detectCurrencyFromText(tblBannerText);
    if (tblCcy) {
      if (!primaryCcy) primaryCcy = tblCcy;
      else if (tblCcy !== primaryCcy) {
        warnings.push(`Skipped secondary PDF table on Page ${tbl.page} denominated in ${tblCcy} (primary currency ${primaryCcy}).`);
        continue;
      }
      currencyVotes.set(tblCcy, (currencyVotes.get(tblCcy) ?? 0) + 1);
    }

    const hdrs = (tbl.headers ?? []).map((h) => normLabel(h));
    let commIdx = -1;
    let paidIdx = -1;
    let unfIdx = -1;
    let distIdx = -1;
    let navIdx = -1;
    let dpiIdx = -1;
    let rvpiIdx = -1;
    let tvpiIdx = -1;
    let irrIdx = -1;
    let pmeIdx = -1;

    for (let i = 0; i < hdrs.length; i++) {
      const h = hdrs[i]!;
      if (/\bunfunded\b|\buncalled\b/.test(h) && unfIdx < 0) unfIdx = i;
      else if (/\bcommitment\b|\bcommitted\b/.test(h) && commIdx < 0) commIdx = i;
      else if (/\b(?:paid[\s-]*in|called|contributions?)\b/.test(h) && !/%/.test(h) && paidIdx < 0) paidIdx = i;
      else if (/\bdistributions?\b/.test(h) && !/\b(?:dpi|recallable)\b/.test(h) && distIdx < 0) distIdx = i;
      else if (/\b(?:nav|residual\s*value|fmv)\b/.test(h) && !/%|\b(?:rvpi|pct|percent|discount)\b/.test(h) && navIdx < 0) navIdx = i;
      else if (/\bdpi\b/.test(h) && dpiIdx < 0) dpiIdx = i;
      else if (/\brvpi\b/.test(h) && rvpiIdx < 0) rvpiIdx = i;
      else if (/\btvpi\b|\bmoic\b/.test(h) && !/\bgross\b/.test(h) && tvpiIdx < 0) tvpiIdx = i;
      else if (/\birr\b/.test(h) && irrIdx < 0) irrIdx = i;
      else if (/\bpme\b/.test(h) && pmeIdx < 0) pmeIdx = i;
    }

    const metricColCount = [commIdx, paidIdx, unfIdx, distIdx, navIdx, dpiIdx, rvpiIdx, tvpiIdx, irrIdx, pmeIdx].filter((x) => x >= 0).length;
    const isPdfFundTable = metricColCount >= 3 && (dpiIdx >= 0 || rvpiIdx >= 0 || tvpiIdx >= 0 || (paidIdx >= 0 && navIdx >= 0));

    const parsePdfNum = (
      rawText: string,
      kind: "MONEY" | "PCT" | "RATIO_PCT" | "MULT" | "BPS",
      appliedScale?: bigint,
      rowLabel = "",
    ): number | undefined => {
      const t = rawText.trim();
      if (!t || /^(?:—|–|-|n\/a|na|nr|none|nm)$/i.test(t)) return undefined;
      const isPctTxt = /%/.test(t);
      const isBpsTxt = /\bbps\b/i.test(t);
      const labelSaysBps = /\bbps\b/i.test(rowLabel);
      const labelSaysPct = /%|\b(?:pct|percent)\b/i.test(rowLabel);
      const cleaned = kind === "MULT" ? t.replace(/[x×]\s*$/i, "").trim() : t;
      const { text: normT, wordScale } = normalizeSpacedWordSuffix(cleaned);
      const parsed = parseFinancialNumber(normT, { bannerScale: 1n, allowYearLikeNumber: false });
      if (!parsed) return undefined;
      const num = Number(parsed.valueMicro) / 1_000_000;
      if (!Number.isFinite(num)) return undefined;
      if (kind === "PCT") return isPctTxt ? num : Math.abs(num) > 0 && Math.abs(num) <= 1.0 ? num * 100 : num;
      if (kind === "RATIO_PCT") return isPctTxt ? num : num > 0 && num <= 5.0 ? num * 100 : num;
      if (kind === "BPS") {
        return isBpsTxt
          ? num
          : isPctTxt
            ? num * 100
            : labelSaysBps
              ? num
              : labelSaysPct
                ? num * 100
                : Math.abs(num) > 0 && Math.abs(num) <= 0.25
                  ? num * 10_000
                  : num;
      }
      if (kind === "MULT") return num;
      const hasInline = parsed.scaleMultiplier > 1n || wordScale > 1;
      const sc = hasInline ? wordScale : Number(appliedScale ?? BigInt(tblScale));
      return num * sc;
    };

    for (let rIdx = 0; rIdx < tbl.rows.length; rIdx++) {
      const row = tbl.rows[rIdx]!;
      const label = row.label.trim();
      if (!label || isIndexMarkerCell(label)) continue;

      if (isPdfFundTable && !/\bsubtotal\b/i.test(label) && !isSummaryTotalRowLabel(label)) {
        const mkRef = (colName: string): PeLpCellRef => ({
          sheet: `PDF p.${tbl.page} (${colName})`,
          address: `R${rIdx + 1}`,
          label,
          sourceKind: "pdf",
        });
        const getCell = (idx: number) => (idx >= 0 ? row.cells.find((c) => c.colIndex === idx) : undefined);
        const checkCcy = (rawText: string): boolean => {
          const ccy = detectCurrencyFromText(rawText);
          if (!ccy) return true;
          if (!primaryCcy) {
            primaryCcy = ccy;
            currencyVotes.set(ccy, (currencyVotes.get(ccy) ?? 0) + 1);
            return true;
          }
          if (ccy !== primaryCcy) {
            warnings.push(`Ignored mixed-currency PDF fund cell for "${label}" (${ccy} vs primary ${primaryCcy}).`);
            return false;
          }
          currencyVotes.set(ccy, (currencyVotes.get(ccy) ?? 0) + 1);
          return true;
        };

        const fr: PeFundRow = { fundName: label, row: rIdx + 1, refs: {} };
        const cComm = getCell(commIdx);
        if (cComm && checkCcy(cComm.rawText)) {
          const v = parsePdfNum(cComm.rawText, "MONEY", cComm.appliedScale);
          if (v !== undefined) {
            fr.commitment = v;
            fr.refs!.commitment = mkRef("Commitment");
          }
        }
        const cPaid = getCell(paidIdx);
        if (cPaid && checkCcy(cPaid.rawText)) {
          const v = parsePdfNum(cPaid.rawText, "MONEY", cPaid.appliedScale);
          if (v !== undefined) {
            fr.paidIn = v;
            fr.refs!.paidIn = mkRef("Paid-In");
          }
        }
        const cUnf = getCell(unfIdx);
        if (cUnf && checkCcy(cUnf.rawText)) {
          const v = parsePdfNum(cUnf.rawText, "MONEY", cUnf.appliedScale);
          if (v !== undefined) {
            fr.unfunded = v;
            fr.refs!.unfunded = mkRef("Unfunded");
          }
        }
        const cDist = getCell(distIdx);
        if (cDist && checkCcy(cDist.rawText)) {
          const v = parsePdfNum(cDist.rawText, "MONEY", cDist.appliedScale);
          if (v !== undefined) {
            fr.distributions = v;
            fr.refs!.distributions = mkRef("Distributions");
          }
        }
        const cNav = getCell(navIdx);
        if (cNav && checkCcy(cNav.rawText)) {
          const v = parsePdfNum(cNav.rawText, "MONEY", cNav.appliedScale);
          if (v !== undefined) {
            fr.residualNav = v;
            fr.refs!.residualNav = mkRef("NAV");
          }
        }
        const cDpi = getCell(dpiIdx);
        if (cDpi) {
          const v = parsePdfNum(cDpi.rawText, "MULT");
          if (v !== undefined) {
            fr.dpi = v;
            fr.refs!.dpi = mkRef("DPI");
          }
        }
        const cRvpi = getCell(rvpiIdx);
        if (cRvpi) {
          const v = parsePdfNum(cRvpi.rawText, "MULT");
          if (v !== undefined) {
            fr.rvpi = v;
            fr.refs!.rvpi = mkRef("RVPI");
          }
        }
        const cTvpi = getCell(tvpiIdx);
        if (cTvpi) {
          const v = parsePdfNum(cTvpi.rawText, "MULT");
          if (v !== undefined) {
            fr.tvpi = v;
            fr.refs!.tvpi = mkRef("TVPI");
          }
        }
        const cIrr = getCell(irrIdx);
        if (cIrr) {
          const v = parsePdfNum(cIrr.rawText, "PCT");
          if (v !== undefined) {
            fr.netIrrPct = v;
            fr.refs!.netIrrPct = mkRef("Net IRR");
          }
        }
        const cPme = getCell(pmeIdx);
        if (cPme) {
          const v = parsePdfNum(cPme.rawText, "MULT");
          if (v !== undefined) {
            fr.ksPme = v;
            fr.refs!.ksPme = mkRef("KS-PME");
          }
        }
        const pop = [fr.commitment, fr.paidIn, fr.unfunded, fr.distributions, fr.residualNav, fr.dpi, fr.rvpi, fr.tvpi].filter((x) => x !== undefined).length;
        if (pop >= 2) {
          const nk = normLabel(label);
          if (seenFunds.has(nk)) duplicateFunds.push(label);
          seenFunds.add(nk);
          fundSchedule.push(fr);
          continue;
        }
      }

      const key = classifyPeLpLabel(label);
      if (!key || fields[key]) continue;
      for (const c of row.cells) {
        const rawText = c.rawText.trim();
        if (!rawText) continue;
        const cellCcy = detectCurrencyFromText(rawText);
        if (cellCcy && !isNonMoneyKey(key)) {
          if (!primaryCcy) primaryCcy = cellCcy;
          else if (cellCcy !== primaryCcy) {
            warnings.push(`Ignored PDF value for "${label}" in ${cellCcy} (primary currency ${primaryCcy}).`);
            break;
          }
          currencyVotes.set(cellCcy, (currencyVotes.get(cellCcy) ?? 0) + 2);
        }
        const kind = LP_RATIO_PCT_KEYS.has(key)
          ? "RATIO_PCT"
          : LP_PCT_KEYS.has(key)
            ? "PCT"
            : LP_BPS_KEYS.has(key)
              ? "BPS"
              : LP_MULT_KEYS.has(key)
                ? "MULT"
                : "MONEY";
        const labelScale = detectUnitScaleFromLabel(label);
        const appliedSc = labelScale ? BigInt(labelScale) : c.appliedScale;
        const val = parsePdfNum(rawText, kind, appliedSc, label);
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

  const fieldKeys = Object.keys(fields) as Array<keyof PeLpFieldMap>;
  const anchorCount = fieldKeys.filter((k) => LP_ANCHOR_KEYS.has(k)).length + (fundSchedule.length >= 2 ? 3 : 0);

  return {
    fields,
    fieldCount: fieldKeys.length,
    anchorCount,
    fundSchedule,
    currencyVotes,
    warnings,
    duplicateFunds,
  };
}

export function formatPeLpMoney(amount: number, currency = "USD"): string {
  if (!Number.isFinite(amount)) return "—";
  const sign = amount < 0 ? "-" : "";
  const abs = Math.abs(amount);
  const sym =
    currency === "EUR"
      ? "€"
      : currency === "GBP"
        ? "£"
        : currency === "JPY"
          ? "¥"
          : currency === "INR"
            ? "₹"
            : currency === "KRW"
              ? "₩"
              : currency === "CHF"
                ? "CHF "
                : currency === "USD"
                  ? "$"
                  : `${currency} `;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(2)}K`;
  const zeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(currency);
  return `${sign}${sym}${abs.toFixed(zeroDec ? 0 : 2)}`;
}

function clampGrade(score: number): "A+" | "A" | "B" | "C" | "D" | "F" {
  if (score >= 95) return "A+";
  if (score >= 88) return "A";
  if (score >= 78) return "B";
  if (score >= 65) return "C";
  if (score >= 50) return "D";
  return "F";
}

export function runPeSecondaryLpAudit(
  input: PeLpAuditInput,
  options?: PeLpAuditOptions,
): PeLpAuditReport {
  const maxOvercommitPct = options?.maxOvercommitPct ?? 130.0;
  const minLiquidityCov = options?.minLiquidityCov ?? 0.5;
  const minPme = options?.minPme ?? 1.0;
  const maxFeeDragBps = options?.maxFeeDragBps ?? 600;
  const evaluatedAtIso = new Date().toISOString();
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "LP Portfolio Model";

  const warnings: string[] = [];
  const checks: PeLpAuditCheck[] = [];
  const mergedFields: PeLpFieldMap = {};
  let fundSchedule: PeFundRow[] = [];
  const allEvalErrors: Array<{ sheet: string; address: string; code: string }> = [];
  const duplicateFunds: string[] = [];
  const currencyVotes = new Map<string, number>();
  let primarySheetName = "LP_Portfolio";
  let totalAnchorCount = 0;

  if (input.xlsxModel && input.xlsxModel.sheets.length > 0) {
    const sheetResults: SheetExtractionResult[] = [];
    for (const sh of input.xlsxModel.sheets) {
      if (!sheetLooksLikePeLp(sh)) continue;
      const res = extractFromXlsxSheet(sh);
      if (res.fieldCount > 0 || res.fundSchedule.length > 0 || res.evalErrors.length > 0) {
        sheetResults.push(res);
      }
    }
    sheetResults.sort((a, b) => b.anchorCount + b.fieldCount + b.fundSchedule.length * 3 - (a.anchorCount + a.fieldCount + a.fundSchedule.length * 3));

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
      if (primarySheetName === "LP_Portfolio") primarySheetName = sr.sheetName;
      for (const [c, v] of sr.currencyVotes.entries()) currencyVotes.set(c, (currencyVotes.get(c) ?? 0) + v);
      allEvalErrors.push(...sr.evalErrors);
      warnings.push(...sr.warnings);
      duplicateFunds.push(...sr.duplicateFunds);
      totalAnchorCount += sr.anchorCount;

      if (fundSchedule.length === 0 && sr.fundSchedule.length > 0) fundSchedule = sr.fundSchedule;
      for (const k of Object.keys(sr.fields) as Array<keyof PeLpFieldMap>) {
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

  // Automatic PDF fallback when XLSX has no LP/FoF data
  if (totalAnchorCount < 2 && fundSchedule.length < 2 && allEvalErrors.length === 0 && input.pdfDoc && input.pdfDoc.tables.length > 0) {
    const pdfRes = extractFromPdf(input.pdfDoc, options?.currency);
    warnings.push(...pdfRes.warnings);
    duplicateFunds.push(...pdfRes.duplicateFunds);
    for (const k of Object.keys(pdfRes.fields) as Array<keyof PeLpFieldMap>) mergedFields[k] = pdfRes.fields[k];
    fundSchedule = pdfRes.fundSchedule;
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

  if (totalAnchorCount < 2 && fundSchedule.length < 2 && allEvalErrors.length === 0) {
    return {
      version: CROSSFOOT_VERSION,
      evaluatedAtIso,
      sourceName,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, lpScore: 0, lpGrade: "F" },
      fundSchedule: [],
      checks: [],
      warnings: [
        ...warnings,
        "No Institutional PE/VC Fund-of-Funds, Secondary LP Pricing, or TVPI/DPI/RVPI/PME portfolio schedule detected.",
      ],
    };
  }

  const scaleRef = Math.max(
    Math.abs(mergedFields.totalCommitment?.value ?? 0),
    Math.abs(mergedFields.paidInCapital?.value ?? 0),
    Math.abs(mergedFields.residualNav?.value ?? 0),
    Math.abs(mergedFields.referenceNav?.value ?? 0),
    fundSchedule.reduce((s, fr) => s + Math.abs(fr.commitment ?? fr.paidIn ?? 0), 0),
  );
  const moneyTol =
    options?.materiality !== undefined
      ? Math.max(0, options.materiality)
      : scaleRef >= 1e8
        ? 50_000
        : scaleRef >= 1e6
          ? 5_000
          : scaleRef >= 1e4
            ? 100
            : 1;
  const multTol = 0.02;
  const pctTol = 0.15;

  let checkSeq = 1;
  const pushCheck = (c: Omit<PeLpAuditCheck, "id" | "severity" | "currency"> & { currency?: string }) => {
    const id = `LP-${String(checkSeq++).padStart(2, "0")}`;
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
      kind: "LP_EVAL_ERROR",
      sheetName: err.sheet,
      category: "Formula Integrity Gate",
      title: `Live Formula Error at ${err.sheet}!${err.address}`,
      unit: "MULT",
      status: "FAIL",
      detail: `Cell ${err.sheet}!${err.address} evaluated to ${err.code}. LP quarterly performance & capital-account figures cannot be certified with live formula errors.`,
      refs: [{ sheet: err.sheet, address: err.address, sourceKind: "xlsx" }],
    });
  }
  if (allEvalErrors.length > maxErrChecks) {
    warnings.push(`Formula Integrity Gate truncated at ${maxErrChecks} checks (${allEvalErrors.length - maxErrChecks} additional formula errors detected).`);
  }

  if (duplicateFunds.length > 0) {
    pushCheck({
      kind: "LP_COMMITMENT_LIQUIDITY",
      sheetName: primarySheetName,
      category: "Portfolio Schedule Integrity",
      title: "Duplicate Underlying Fund Row Guard",
      unit: "MULT",
      status: "FAIL",
      detail: `Duplicate fund rows detected (${Array.from(new Set(duplicateFunds)).join(", ")}), risking double-counted commitments, NAV, and unfunded dry powder.`,
      refs: [],
    });
  }

  const f = mergedFields;

  // RT134-08: Harmonize paired unformatted Gross IRR / Net IRR convention so one <= 1.0 (0.85%) and one > 1.0 (1.20%) don't mismatch by 100x!
  if (
    f.grossIrrPct &&
    f.netIrrPct &&
    !f.grossIrrPct.isPctFormat &&
    !f.netIrrPct.isPctFormat &&
    ((Math.abs(f.grossIrrPct.rawValue) <= 1.0 && Math.abs(f.netIrrPct.rawValue) > 1.0) ||
      (Math.abs(f.netIrrPct.rawValue) <= 1.0 && Math.abs(f.grossIrrPct.rawValue) > 1.0))
  ) {
    f.grossIrrPct = { ...f.grossIrrPct, value: f.grossIrrPct.rawValue };
    f.netIrrPct = { ...f.netIrrPct, value: f.netIrrPct.rawValue };
  }

  // Non-negativity domain guards
  const nonNegFields: Array<[keyof PeLpFieldMap, string]> = [
    ["totalCommitment", "Total Commitment"],
    ["paidInCapital", "Paid-In Capital"],
    ["recallableDistributions", "Recallable Distributions"],
    ["unfundedCommitment", "Unfunded Commitment"],
    ["cumulativeDistributions", "Cumulative Distributions"],
    ["residualNav", "Residual NAV"],
    ["liquidReserves", "Cash & Liquid Reserves"],
    ["creditLineAvailable", "Credit Line Available"],
    ["referenceNav", "Secondary Reference NAV"],
    ["purchasePrice", "Secondary Purchase Price"],
    ["deferredPayment", "Deferred Payment"],
    ["assumedUnfunded", "Assumed Unfunded Commitment"],
  ];
  for (const [k, label] of nonNegFields) {
    const item = f[k];
    if (item && item.value < -1e-6) {
      pushCheck({
        kind: "LP_COMMITMENT_LIQUIDITY",
        sheetName: item.ref.sheet,
        category: "Domain Integrity Guard",
        title: `Non-Negative ${label} Guard`,
        expectedValue: 0,
        actualValue: item.value,
        variance: item.value,
        unit: "MONEY",
        status: "FAIL",
        detail: `${label} is negative (${formatPeLpMoney(item.value, currency)}).`,
        refs: [item.ref],
      });
    }
  }

  // ── 1. Multi-Fund Schedule Proofs & Portfolio Aggregation ───────────────────
  const fundsWithComm = fundSchedule.filter((r) => r.commitment !== undefined);
  const fundsWithPaid = fundSchedule.filter((r) => r.paidIn !== undefined);
  const fundsWithUnf = fundSchedule.filter((r) => r.unfunded !== undefined);
  const fundsWithDist = fundSchedule.filter((r) => r.distributions !== undefined);
  const fundsWithNav = fundSchedule.filter((r) => r.residualNav !== undefined);

  const sumFundComm = fundsWithComm.reduce((s, r) => s + (r.commitment ?? 0), 0);
  const sumFundPaid = fundsWithPaid.reduce((s, r) => s + (r.paidIn ?? 0), 0);
  const sumFundUnf = fundsWithUnf.reduce((s, r) => s + (r.unfunded ?? 0), 0);
  const sumFundDist = fundsWithDist.reduce((s, r) => s + (r.distributions ?? 0), 0);
  const sumFundNav = fundsWithNav.reduce((s, r) => s + (r.residualNav ?? 0), 0);

  const effRecallableForFunds = f.recallableDistributions?.value ?? 0;

  for (const fr of fundSchedule) {
    // RT134-10: Fund-level non-negativity & domain integrity guards!
    const fundNegPairs: Array<[number | undefined, string, keyof NonNullable<PeFundRow["refs"]>, "MONEY" | "MULT"]> = [
      [fr.commitment, "Commitment", "commitment", "MONEY"],
      [fr.paidIn, "Paid-In Capital", "paidIn", "MONEY"],
      [fr.unfunded, "Unfunded Commitment", "unfunded", "MONEY"],
      [fr.distributions, "Distributions", "distributions", "MONEY"],
      [fr.residualNav, "Residual NAV", "residualNav", "MONEY"],
      [fr.dpi, "DPI", "dpi", "MULT"],
      [fr.rvpi, "RVPI", "rvpi", "MULT"],
      [fr.tvpi, "TVPI", "tvpi", "MULT"],
    ];
    for (const [val, lbl, rKey, unit] of fundNegPairs) {
      if (val !== undefined && val < -1e-6) {
        pushCheck({
          kind: unit === "MULT" ? "LP_MULTIPLE_IDENTITIES" : "LP_COMMITMENT_LIQUIDITY",
          sheetName: fr.refs?.[rKey]?.sheet ?? primarySheetName,
          category: "Fund-Level Domain Guard",
          title: `${fr.fundName}: Non-Negative ${lbl} Guard`,
          expectedValue: 0,
          actualValue: val,
          variance: val,
          unit,
          status: "FAIL",
          detail: `${fr.fundName} reports negative ${lbl} (${unit === "MONEY" ? formatPeLpMoney(val, currency) : `${val.toFixed(2)}×`}).`,
          refs: fr.refs?.[rKey] ? [fr.refs[rKey]!] : [],
        });
      }
    }
    if (fr.ksPme !== undefined && fr.ksPme <= 0) {
      pushCheck({
        kind: "LP_SECONDARY_PME",
        sheetName: fr.refs?.ksPme?.sheet ?? primarySheetName,
        category: "Fund-Level Domain Guard",
        title: `${fr.fundName}: Positive KS-PME Guard`,
        expectedValue: 1,
        actualValue: fr.ksPme,
        variance: fr.ksPme,
        unit: "MULT",
        status: "FAIL",
        detail: `${fr.fundName} KS-PME (${fr.ksPme.toFixed(2)}×) must be strictly positive.`,
        refs: fr.refs?.ksPme ? [fr.refs.ksPme] : [],
      });
    }
    if (fr.netIrrPct !== undefined && fr.netIrrPct < -100) {
      pushCheck({
        kind: "LP_MULTIPLE_IDENTITIES",
        sheetName: fr.refs?.netIrrPct?.sheet ?? primarySheetName,
        category: "Fund-Level Domain Guard",
        title: `${fr.fundName}: Net IRR Lower-Bound Guard (>= -100%)`,
        expectedValue: -100,
        actualValue: fr.netIrrPct,
        variance: fr.netIrrPct + 100,
        unit: "PCT",
        status: "FAIL",
        detail: `${fr.fundName} Net IRR (${fr.netIrrPct.toFixed(2)}%) is below -100% — mathematically impossible for limited-liability LP interests.`,
        refs: fr.refs?.netIrrPct ? [fr.refs.netIrrPct] : [],
      });
    }
    if (fr.paidIn !== undefined && Math.abs(fr.paidIn) <= 1e-6 && ((fr.dpi ?? 0) > multTol || (fr.rvpi ?? 0) > multTol || (fr.tvpi ?? 0) > multTol)) {
      pushCheck({
        kind: "LP_MULTIPLE_IDENTITIES",
        sheetName: fr.refs?.paidIn?.sheet ?? primarySheetName,
        category: "Fund-Level Multiple Identities",
        title: `${fr.fundName}: Non-Zero Multiple With $0 Paid-In Capital`,
        expectedValue: 0,
        actualValue: fr.tvpi ?? fr.dpi ?? fr.rvpi,
        unit: "MULT",
        status: "FAIL",
        detail: `${fr.fundName} reports positive DPI/RVPI/TVPI despite $0 Paid-In Capital.`,
        refs: [fr.refs?.paidIn, fr.refs?.tvpi, fr.refs?.dpi, fr.refs?.rvpi].filter((r): r is PeLpCellRef => Boolean(r)),
      });
    }

    if (fr.commitment !== undefined && fr.paidIn !== undefined && fr.unfunded !== undefined) {
      const expUnf = fr.commitment - fr.paidIn;
      const diff = fr.unfunded - expUnf;
      if (Math.abs(diff) > moneyTol) {
        // RT134-10: When portfolio discloses Recallable Distributions and excess unfunded is positive & <= Recallable, emit WARNING instead of false FAIL!
        const plausiblyRecallable = effRecallableForFunds > moneyTol && diff > 0 && diff <= effRecallableForFunds + moneyTol;
        pushCheck({
          kind: "LP_COMMITMENT_LIQUIDITY",
          sheetName: fr.refs?.unfunded?.sheet ?? primarySheetName,
          category: "Fund-Level Commitment Roll-Forward",
          title: `${fr.fundName}: Unfunded === Commitment − Paid-In`,
          expectedValue: expUnf,
          actualValue: fr.unfunded,
          variance: diff,
          unit: "MONEY",
          status: plausiblyRecallable ? "WARNING" : "FAIL",
          detail: plausiblyRecallable
            ? `${fr.fundName} Unfunded (${formatPeLpMoney(fr.unfunded, currency)}) exceeds Commitment − Paid-In by ${formatPeLpMoney(diff, currency)}, consistent with portfolio Recallable Distributions (${formatPeLpMoney(effRecallableForFunds, currency)}).`
            : `${fr.fundName} reports Unfunded ${formatPeLpMoney(fr.unfunded, currency)} vs Commitment − Paid-In = ${formatPeLpMoney(expUnf, currency)} (Δ ${formatPeLpMoney(diff, currency)}).`,
          refs: [fr.refs?.commitment, fr.refs?.paidIn, fr.refs?.unfunded].filter((r): r is PeLpCellRef => Boolean(r)),
        });
      }
    }
    if (fr.paidIn !== undefined && fr.paidIn > 0) {
      const compDpi = fr.distributions !== undefined ? fr.distributions / fr.paidIn : undefined;
      const compRvpi = fr.residualNav !== undefined ? fr.residualNav / fr.paidIn : undefined;
      if (compDpi !== undefined && fr.dpi !== undefined && Math.abs(fr.dpi - compDpi) > multTol) {
        pushCheck({
          kind: "LP_MULTIPLE_IDENTITIES",
          sheetName: fr.refs?.dpi?.sheet ?? primarySheetName,
          category: "Fund-Level Multiple Identities",
          title: `${fr.fundName}: DPI === Distributions / Paid-In`,
          expectedValue: compDpi,
          actualValue: fr.dpi,
          variance: fr.dpi - compDpi,
          unit: "MULT",
          status: "FAIL",
          detail: `${fr.fundName} DPI ${fr.dpi.toFixed(2)}× differs from Distributions / Paid-In (${compDpi.toFixed(2)}×).`,
          refs: [fr.refs?.distributions, fr.refs?.paidIn, fr.refs?.dpi].filter((r): r is PeLpCellRef => Boolean(r)),
        });
      }
      if (compRvpi !== undefined && fr.rvpi !== undefined && Math.abs(fr.rvpi - compRvpi) > multTol) {
        pushCheck({
          kind: "LP_MULTIPLE_IDENTITIES",
          sheetName: fr.refs?.rvpi?.sheet ?? primarySheetName,
          category: "Fund-Level Multiple Identities",
          title: `${fr.fundName}: RVPI === Residual NAV / Paid-In`,
          expectedValue: compRvpi,
          actualValue: fr.rvpi,
          variance: fr.rvpi - compRvpi,
          unit: "MULT",
          status: "FAIL",
          detail: `${fr.fundName} RVPI ${fr.rvpi.toFixed(2)}× differs from NAV / Paid-In (${compRvpi.toFixed(2)}×).`,
          refs: [fr.refs?.residualNav, fr.refs?.paidIn, fr.refs?.rvpi].filter((r): r is PeLpCellRef => Boolean(r)),
        });
      }
    }
    if (fr.dpi !== undefined && fr.rvpi !== undefined && fr.tvpi !== undefined) {
      const expTvpi = fr.dpi + fr.rvpi;
      const diff = fr.tvpi - expTvpi;
      const pass = Math.abs(diff) <= multTol;
      pushCheck({
        kind: "LP_MULTIPLE_IDENTITIES",
        sheetName: fr.refs?.tvpi?.sheet ?? primarySheetName,
        category: "Fund-Level Multiple Identities",
        title: `${fr.fundName}: TVPI === DPI + RVPI`,
        expectedValue: expTvpi,
        actualValue: fr.tvpi,
        variance: diff,
        unit: "MULT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `${fr.fundName} TVPI ${fr.tvpi.toFixed(2)}× reconciles to DPI (${fr.dpi.toFixed(2)}×) + RVPI (${fr.rvpi.toFixed(2)}×).`
          : `${fr.fundName} TVPI ${fr.tvpi.toFixed(2)}× breaks DPI + RVPI (${expTvpi.toFixed(2)}×) by ${diff.toFixed(2)}×.`,
        refs: [fr.refs?.dpi, fr.refs?.rvpi, fr.refs?.tvpi].filter((r): r is PeLpCellRef => Boolean(r)),
      });
    }
  }

  // Portfolio-to-Schedule aggregation footings
  const aggPairs: Array<[PeFundRow[], number, ExtractedItem | undefined, string, keyof NonNullable<PeFundRow["refs"]>]> = [
    [fundsWithComm, sumFundComm, f.totalCommitment, "Total Commitment Portfolio Footing", "commitment"],
    [fundsWithPaid, sumFundPaid, f.paidInCapital, "Paid-In Capital Portfolio Footing", "paidIn"],
    [fundsWithUnf, sumFundUnf, f.unfundedCommitment, "Unfunded Commitment Portfolio Footing", "unfunded"],
    [fundsWithDist, sumFundDist, f.cumulativeDistributions, "Cumulative Distributions Portfolio Footing", "distributions"],
    [fundsWithNav, sumFundNav, f.residualNav, "Residual NAV Portfolio Footing", "residualNav"],
  ];
  for (const [rows, sumVal, summaryItem, title, refKey] of aggPairs) {
    if (rows.length >= 2 && rows.length === fundSchedule.length && summaryItem !== undefined) {
      const diff = summaryItem.value - sumVal;
      const pass = Math.abs(diff) <= moneyTol;
      pushCheck({
        kind: "LP_COMMITMENT_LIQUIDITY",
        sheetName: summaryItem.ref.sheet,
        category: "Portfolio Schedule Aggregation",
        title,
        expectedValue: sumVal,
        actualValue: summaryItem.value,
        variance: diff,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `${title}: ${formatPeLpMoney(summaryItem.value, currency)} foots across ${rows.length} underlying funds.`
          : `${title}: Summary ${formatPeLpMoney(summaryItem.value, currency)} disagrees with sum of ${rows.length} funds (${formatPeLpMoney(sumVal, currency)}) by ${formatPeLpMoney(diff, currency)}.`,
        refs: [...rows.map((r) => r.refs?.[refKey]).filter((x): x is PeLpCellRef => Boolean(x)), summaryItem.ref],
      });
    }
  }

  // Effective portfolio totals
  const effCommitment = f.totalCommitment?.value ?? (fundsWithComm.length === fundSchedule.length && fundSchedule.length > 0 ? sumFundComm : undefined);
  const effPaidIn = f.paidInCapital?.value ?? (fundsWithPaid.length === fundSchedule.length && fundSchedule.length > 0 ? sumFundPaid : undefined);
  const effRecallable = f.recallableDistributions?.value ?? 0;
  const effUnfunded = f.unfundedCommitment?.value ?? (fundsWithUnf.length === fundSchedule.length && fundSchedule.length > 0 ? sumFundUnf : undefined);
  const effDist = f.cumulativeDistributions?.value ?? (fundsWithDist.length === fundSchedule.length && fundSchedule.length > 0 ? sumFundDist : undefined);
  const effNav = f.residualNav?.value ?? (fundsWithNav.length === fundSchedule.length && fundSchedule.length > 0 ? sumFundNav : undefined);

  // ── 2. Commitment Roll-Forward & Over-Commitment Liquidity Coverage ─────────
  if (effCommitment !== undefined && effPaidIn !== undefined && effUnfunded !== undefined) {
    const expUnf = effCommitment - effPaidIn + effRecallable;
    const diff = effUnfunded - expUnf;
    const pass = Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "LP_COMMITMENT_LIQUIDITY",
      sheetName: f.unfundedCommitment?.ref.sheet ?? primarySheetName,
      category: "Commitment Roll-Forward",
      title: "Portfolio Unfunded Commitment Identity (Commitment − Paid-In + Recallable)",
      expectedValue: expUnf,
      actualValue: effUnfunded,
      variance: diff,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Unfunded Commitment ${formatPeLpMoney(effUnfunded, currency)} reconciles to Total Commitment (${formatPeLpMoney(effCommitment, currency)}) − Paid-In (${formatPeLpMoney(effPaidIn, currency)})${effRecallable > 0 ? ` + Recallable (${formatPeLpMoney(effRecallable, currency)})` : ""}.`
        : `Unfunded Commitment ${formatPeLpMoney(effUnfunded, currency)} differs from Commitment − Paid-In${effRecallable > 0 ? " + Recallable" : ""} (${formatPeLpMoney(expUnf, currency)}) by ${formatPeLpMoney(diff, currency)}.`,
      refs: [f.totalCommitment?.ref, f.paidInCapital?.ref, f.recallableDistributions?.ref, f.unfundedCommitment?.ref].filter((r): r is PeLpCellRef => Boolean(r)),
    });
  }

  let effCalledPct = f.calledPct?.value;
  if (effCommitment !== undefined && effCommitment > 0 && effPaidIn !== undefined) {
    const compCalled = (effPaidIn / effCommitment) * 100;
    if (f.calledPct !== undefined) {
      const diff = f.calledPct.value - compCalled;
      const pass = Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "LP_COMMITMENT_LIQUIDITY",
        sheetName: f.calledPct.ref.sheet,
        category: "Commitment Roll-Forward",
        title: "Paid-In / Called Capital (%) Reconciliation",
        expectedValue: compCalled,
        actualValue: f.calledPct.value,
        variance: diff,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Called % (${f.calledPct.value.toFixed(2)}%) reconciles to Paid-In / Total Commitment (${compCalled.toFixed(2)}%).`
          : `Reported Called % (${f.calledPct.value.toFixed(2)}%) disagrees with Paid-In / Total Commitment (${compCalled.toFixed(2)}%).`,
        refs: [f.paidInCapital?.ref, f.totalCommitment?.ref, f.calledPct.ref].filter((r): r is PeLpCellRef => Boolean(r)),
      });
    } else {
      effCalledPct = compCalled;
    }
    if (compCalled > 100.05 && effRecallable <= moneyTol) {
      pushCheck({
        kind: "LP_COMMITMENT_LIQUIDITY",
        sheetName: f.paidInCapital?.ref.sheet ?? primarySheetName,
        category: "Commitment Roll-Forward",
        title: "Paid-In Exceeds 100% of Commitment Without Recallable Distributions",
        expectedValue: 100,
        actualValue: compCalled,
        variance: compCalled - 100,
        unit: "PCT",
        status: "WARNING",
        detail: `Called Capital is ${compCalled.toFixed(2)}% of Commitment without reported Recallable/Recycled Distributions — confirm recycling/fee-outside-commitment terms.`,
        refs: [f.paidInCapital?.ref, f.totalCommitment?.ref].filter((r): r is PeLpCellRef => Boolean(r)),
      });
    }
  }

  // Over-Commitment Ratio (%)
  let effOverCommitPct = f.overCommitmentRatioPct?.value;
  if (effCommitment !== undefined && f.targetAllocation !== undefined && f.targetAllocation.value > 0) {
    const compOver = (effCommitment / f.targetAllocation.value) * 100;
    if (f.overCommitmentRatioPct !== undefined) {
      const diff = f.overCommitmentRatioPct.value - compOver;
      const pass = Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "LP_COMMITMENT_LIQUIDITY",
        sheetName: f.overCommitmentRatioPct.ref.sheet,
        category: "Over-Commitment & Liquidity",
        title: "Over-Commitment Ratio (%) Proof (Total Commitment / Target Allocation)",
        expectedValue: compOver,
        actualValue: f.overCommitmentRatioPct.value,
        variance: diff,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Over-Commitment Ratio ${f.overCommitmentRatioPct.value.toFixed(2)}% matches Commitment / Target Allocation (${compOver.toFixed(2)}%).`
          : `Reported Over-Commitment Ratio ${f.overCommitmentRatioPct.value.toFixed(2)}% disagrees with Commitment / Target Allocation (${compOver.toFixed(2)}%).`,
        refs: [f.totalCommitment?.ref, f.targetAllocation.ref, f.overCommitmentRatioPct.ref].filter((r): r is PeLpCellRef => Boolean(r)),
      });
    } else {
      effOverCommitPct = compOver;
    }
  }
  if (effOverCommitPct !== undefined) {
    const high = effOverCommitPct > maxOvercommitPct + 1e-6;
    pushCheck({
      kind: "LP_COMMITMENT_LIQUIDITY",
      sheetName: f.overCommitmentRatioPct?.ref.sheet ?? f.targetAllocation?.ref.sheet ?? primarySheetName,
      category: "Over-Commitment & Liquidity",
      title: `Over-Commitment Pacing Limit (<= ${maxOvercommitPct.toFixed(1)}%)`,
      expectedValue: maxOvercommitPct,
      actualValue: effOverCommitPct,
      variance: effOverCommitPct - maxOvercommitPct,
      unit: "PCT",
      status: high ? "WARNING" : "PASS",
      detail: high
        ? `Over-Commitment Ratio ${effOverCommitPct.toFixed(1)}% exceeds ${maxOvercommitPct.toFixed(1)}% pacing guideline — stress-test liquidity against accelerated capital calls.`
        : `Over-Commitment Ratio ${effOverCommitPct.toFixed(1)}% is within the ${maxOvercommitPct.toFixed(1)}% pacing guideline.`,
      refs: [f.overCommitmentRatioPct?.ref, f.targetAllocation?.ref].filter((r): r is PeLpCellRef => Boolean(r)),
    });
  }

  // Unfunded Liquidity Coverage Ratio (x)
  let effLiqCov = f.liquidityCoverageRatio?.value;
  const totalLiquidity =
    f.liquidReserves !== undefined || f.creditLineAvailable !== undefined
      ? (f.liquidReserves?.value ?? 0) + (f.creditLineAvailable?.value ?? 0)
      : undefined;
  if (totalLiquidity !== undefined && effUnfunded !== undefined && effUnfunded > 0) {
    const compCov = totalLiquidity / effUnfunded;
    if (f.liquidityCoverageRatio !== undefined) {
      const diff = f.liquidityCoverageRatio.value - compCov;
      const pass = Math.abs(diff) <= multTol;
      pushCheck({
        kind: "LP_COMMITMENT_LIQUIDITY",
        sheetName: f.liquidityCoverageRatio.ref.sheet,
        category: "Over-Commitment & Liquidity",
        title: "Unfunded Liquidity Coverage Ratio (×) Reconciliation",
        expectedValue: compCov,
        actualValue: f.liquidityCoverageRatio.value,
        variance: diff,
        unit: "MULT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Liquidity Coverage ${f.liquidityCoverageRatio.value.toFixed(2)}× reconciles to Available Liquidity (${formatPeLpMoney(totalLiquidity, currency)}) / Unfunded (${formatPeLpMoney(effUnfunded, currency)}).`
          : `Reported Liquidity Coverage ${f.liquidityCoverageRatio.value.toFixed(2)}× disagrees with Available Liquidity / Unfunded (${compCov.toFixed(2)}×).`,
        refs: [f.liquidReserves?.ref, f.creditLineAvailable?.ref, f.unfundedCommitment?.ref, f.liquidityCoverageRatio.ref].filter((r): r is PeLpCellRef => Boolean(r)),
      });
    } else {
      effLiqCov = compCov;
    }
  }
  if (totalLiquidity !== undefined && effUnfunded !== undefined && Math.abs(effUnfunded) <= moneyTol) {
    pushCheck({
      kind: "LP_COMMITMENT_LIQUIDITY",
      sheetName: f.unfundedCommitment?.ref.sheet ?? f.liquidReserves?.ref.sheet ?? primarySheetName,
      category: "Over-Commitment & Liquidity",
      title: "Capital-Call Liquidity Coverage (Fully Funded — $0 Unfunded)",
      expectedValue: 0,
      actualValue: 0,
      unit: "MONEY",
      status: "PASS",
      detail: `Portfolio has $0 remaining Unfunded Commitments with ${formatPeLpMoney(totalLiquidity, currency)} in available liquidity reserves (fully funded).`,
      refs: [f.unfundedCommitment?.ref, f.liquidReserves?.ref, f.creditLineAvailable?.ref].filter((r): r is PeLpCellRef => Boolean(r)),
    });
  } else if (effLiqCov !== undefined) {
    const severe = effLiqCov < 0.25 - 1e-6;
    const watch = !severe && effLiqCov < minLiquidityCov - 1e-6;
    if (severe) criticalBreach = true;
    pushCheck({
      kind: "LP_COMMITMENT_LIQUIDITY",
      sheetName: f.liquidityCoverageRatio?.ref.sheet ?? f.liquidReserves?.ref.sheet ?? primarySheetName,
      category: "Over-Commitment & Liquidity",
      title: `Capital-Call Liquidity Coverage Gate (>= ${minLiquidityCov.toFixed(2)}×)`,
      expectedValue: minLiquidityCov,
      actualValue: effLiqCov,
      variance: effLiqCov - minLiquidityCov,
      unit: "MULT",
      status: severe ? "FAIL" : watch ? "WARNING" : "PASS",
      detail: severe
        ? `CAPITAL-CALL DEFAULT RISK: Liquidity Coverage is only ${effLiqCov.toFixed(2)}× (<0.25× critical floor) — immediate liquidity shortfall risk on LP capital calls!`
        : watch
          ? `Low Liquidity Coverage (${effLiqCov.toFixed(2)}× < ${minLiquidityCov.toFixed(2)}× threshold) — verify distribution pacing or credit line capacity.`
          : `Liquidity Coverage ${effLiqCov.toFixed(2)}× clears the ${minLiquidityCov.toFixed(2)}× threshold.`,
      refs: [f.liquidityCoverageRatio?.ref, f.liquidReserves?.ref, f.creditLineAvailable?.ref].filter((r): r is PeLpCellRef => Boolean(r)),
    });
  }

  // ── 3. Core LP Multiples (DPI, RVPI, TVPI === DPI + RVPI) & Fee Drag ────────
  const effTotalValue =
    f.totalValue?.value ?? (effDist !== undefined && effNav !== undefined ? effDist + effNav : undefined);
  if (effDist !== undefined && effNav !== undefined && f.totalValue !== undefined) {
    const expTv = effDist + effNav;
    const diff = f.totalValue.value - expTv;
    const pass = Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "LP_MULTIPLE_IDENTITIES",
      sheetName: f.totalValue.ref.sheet,
      category: "LP Multiple & Value Proofs",
      title: "Total Portfolio Value Footing (Distributions + Residual NAV)",
      expectedValue: expTv,
      actualValue: f.totalValue.value,
      variance: diff,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Total Value ${formatPeLpMoney(f.totalValue.value, currency)} equals Distributions (${formatPeLpMoney(effDist, currency)}) + Residual NAV (${formatPeLpMoney(effNav, currency)}).`
        : `Total Value ${formatPeLpMoney(f.totalValue.value, currency)} disagrees with Distributions + NAV (${formatPeLpMoney(expTv, currency)}) by ${formatPeLpMoney(diff, currency)}.`,
      refs: [f.cumulativeDistributions?.ref, f.residualNav?.ref, f.totalValue.ref].filter((r): r is PeLpCellRef => Boolean(r)),
    });
  }

  const effNetGain =
    f.netGainLoss?.value ?? (effTotalValue !== undefined && effPaidIn !== undefined ? effTotalValue - effPaidIn : undefined);
  if (effTotalValue !== undefined && effPaidIn !== undefined && f.netGainLoss !== undefined) {
    const expGain = effTotalValue - effPaidIn;
    const diff = f.netGainLoss.value - expGain;
    const pass = Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "LP_MULTIPLE_IDENTITIES",
      sheetName: f.netGainLoss.ref.sheet,
      category: "LP Multiple & Value Proofs",
      title: "Net Value Created / Gain Proof (Total Value − Paid-In Capital)",
      expectedValue: expGain,
      actualValue: f.netGainLoss.value,
      variance: diff,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Net Gain ${formatPeLpMoney(f.netGainLoss.value, currency)} reconciles to Total Value − Paid-In Capital.`
        : `Net Gain ${formatPeLpMoney(f.netGainLoss.value, currency)} differs from Total Value − Paid-In (${formatPeLpMoney(expGain, currency)}) by ${formatPeLpMoney(diff, currency)}.`,
      refs: [f.totalValue?.ref, f.paidInCapital?.ref, f.netGainLoss.ref].filter((r): r is PeLpCellRef => Boolean(r)),
    });
  }

  const compDpi = effDist !== undefined && effPaidIn !== undefined && effPaidIn > 0 ? effDist / effPaidIn : undefined;
  const compRvpi = effNav !== undefined && effPaidIn !== undefined && effPaidIn > 0 ? effNav / effPaidIn : undefined;
  const compTvpi = effTotalValue !== undefined && effPaidIn !== undefined && effPaidIn > 0 ? effTotalValue / effPaidIn : undefined;

  if (compDpi !== undefined && f.dpi !== undefined) {
    const diff = f.dpi.value - compDpi;
    const pass = Math.abs(diff) <= multTol;
    pushCheck({
      kind: "LP_MULTIPLE_IDENTITIES",
      sheetName: f.dpi.ref.sheet,
      category: "LP Multiple & Value Proofs",
      title: "Portfolio DPI (×) Proof (Distributions / Paid-In)",
      expectedValue: compDpi,
      actualValue: f.dpi.value,
      variance: diff,
      unit: "MULT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Portfolio DPI ${f.dpi.value.toFixed(2)}× matches Distributions / Paid-In (${compDpi.toFixed(2)}×).`
        : `Portfolio DPI ${f.dpi.value.toFixed(2)}× disagrees with Distributions / Paid-In (${compDpi.toFixed(2)}×) by ${diff.toFixed(2)}×.`,
      refs: [f.cumulativeDistributions?.ref, f.paidInCapital?.ref, f.dpi.ref].filter((r): r is PeLpCellRef => Boolean(r)),
    });
  }
  if (compRvpi !== undefined && f.rvpi !== undefined) {
    const diff = f.rvpi.value - compRvpi;
    const pass = Math.abs(diff) <= multTol;
    pushCheck({
      kind: "LP_MULTIPLE_IDENTITIES",
      sheetName: f.rvpi.ref.sheet,
      category: "LP Multiple & Value Proofs",
      title: "Portfolio RVPI (×) Proof (Residual NAV / Paid-In)",
      expectedValue: compRvpi,
      actualValue: f.rvpi.value,
      variance: diff,
      unit: "MULT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Portfolio RVPI ${f.rvpi.value.toFixed(2)}× matches Residual NAV / Paid-In (${compRvpi.toFixed(2)}×).`
        : `Portfolio RVPI ${f.rvpi.value.toFixed(2)}× disagrees with Residual NAV / Paid-In (${compRvpi.toFixed(2)}×) by ${diff.toFixed(2)}×.`,
      refs: [f.residualNav?.ref, f.paidInCapital?.ref, f.rvpi.ref].filter((r): r is PeLpCellRef => Boolean(r)),
    });
  }
  if (compTvpi !== undefined && f.tvpi !== undefined) {
    const diff = f.tvpi.value - compTvpi;
    const pass = Math.abs(diff) <= multTol;
    pushCheck({
      kind: "LP_MULTIPLE_IDENTITIES",
      sheetName: f.tvpi.ref.sheet,
      category: "LP Multiple & Value Proofs",
      title: "Paid-In-Weighted Portfolio TVPI (×) Proof ((Dist + NAV) / Paid-In)",
      expectedValue: compTvpi,
      actualValue: f.tvpi.value,
      variance: diff,
      unit: "MULT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Portfolio TVPI ${f.tvpi.value.toFixed(2)}× matches paid-in-weighted Total Value / Paid-In (${compTvpi.toFixed(2)}×).`
        : `Portfolio TVPI ${f.tvpi.value.toFixed(2)}× disagrees with paid-in-weighted TVPI (${compTvpi.toFixed(2)}×) — check for simple-average TVPI bias!`,
      refs: [f.cumulativeDistributions?.ref, f.residualNav?.ref, f.paidInCapital?.ref, f.tvpi.ref].filter((r): r is PeLpCellRef => Boolean(r)),
    });
  }

  const effDpi = f.dpi?.value ?? compDpi;
  const effRvpi = f.rvpi?.value ?? compRvpi;
  const effTvpi = f.tvpi?.value ?? compTvpi;

  if (f.dpi !== undefined && f.rvpi !== undefined && f.tvpi !== undefined) {
    const expTvpi = f.dpi.value + f.rvpi.value;
    const diff = f.tvpi.value - expTvpi;
    const pass = Math.abs(diff) <= multTol;
    pushCheck({
      kind: "LP_MULTIPLE_IDENTITIES",
      sheetName: f.tvpi.ref.sheet,
      category: "LP Multiple & Value Proofs",
      title: "Fundamental LP Multiple Identity (TVPI === DPI + RVPI)",
      expectedValue: expTvpi,
      actualValue: f.tvpi.value,
      variance: diff,
      unit: "MULT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `TVPI ${f.tvpi.value.toFixed(2)}× equals DPI (${f.dpi.value.toFixed(2)}×) + RVPI (${f.rvpi.value.toFixed(2)}×).`
        : `TVPI ${f.tvpi.value.toFixed(2)}× breaks DPI + RVPI (${expTvpi.toFixed(2)}×) by ${diff.toFixed(2)}×.`,
      refs: [f.dpi.ref, f.rvpi.ref, f.tvpi.ref],
    });
  }

  // Gross-to-Net Fee & Carry Drag Proofs
  let effFeeDragBps = f.feeDragBps?.value;
  if (f.grossIrrPct !== undefined && f.netIrrPct !== undefined) {
    const compDragBps = (f.grossIrrPct.value - f.netIrrPct.value) * 100;
    const inverted = compDragBps < -1;
    if (f.feeDragBps !== undefined) {
      const diff = f.feeDragBps.value - compDragBps;
      const pass = !inverted && Math.abs(diff) <= 5;
      pushCheck({
        kind: "LP_MULTIPLE_IDENTITIES",
        sheetName: f.feeDragBps.ref.sheet,
        category: "Gross-to-Net Fee & Carry Drag",
        title: "Gross-to-Net IRR Fee Drag (bps) Reconciliation",
        expectedValue: compDragBps,
        actualValue: f.feeDragBps.value,
        variance: diff,
        unit: "BPS",
        status: pass ? "PASS" : "FAIL",
        detail: inverted
          ? `IMPOSSIBLE GROSS/NET INVERSION: Net IRR (${f.netIrrPct.value.toFixed(2)}%) exceeds Gross IRR (${f.grossIrrPct.value.toFixed(2)}%)!`
          : pass
            ? `Fee & Carry Drag ${f.feeDragBps.value.toFixed(0)} bps reconciles to Gross IRR − Net IRR (${compDragBps.toFixed(0)} bps).`
            : `Reported Fee Drag ${f.feeDragBps.value.toFixed(0)} bps disagrees with Gross IRR − Net IRR (${compDragBps.toFixed(0)} bps).`,
        refs: [f.grossIrrPct.ref, f.netIrrPct.ref, f.feeDragBps.ref],
      });
    } else {
      effFeeDragBps = compDragBps;
    }
    if (inverted) {
      pushCheck({
        kind: "LP_MULTIPLE_IDENTITIES",
        sheetName: f.netIrrPct.ref.sheet,
        category: "Gross-to-Net Fee & Carry Drag",
        title: "Gross IRR >= Net IRR Monotonicity Guard",
        expectedValue: f.grossIrrPct.value,
        actualValue: f.netIrrPct.value,
        variance: f.netIrrPct.value - f.grossIrrPct.value,
        unit: "PCT",
        status: "FAIL",
        detail: `Net IRR (${f.netIrrPct.value.toFixed(2)}%) exceeds Gross IRR (${f.grossIrrPct.value.toFixed(2)}%) — impossible after management fees and carried interest.`,
        refs: [f.grossIrrPct.ref, f.netIrrPct.ref],
      });
    } else if (compDragBps > maxFeeDragBps) {
      pushCheck({
        kind: "LP_MULTIPLE_IDENTITIES",
        sheetName: f.netIrrPct.ref.sheet,
        category: "Gross-to-Net Fee & Carry Drag",
        title: `Double-Layer FoF Fee Drag Watch (<= ${maxFeeDragBps} bps)`,
        expectedValue: maxFeeDragBps,
        actualValue: compDragBps,
        variance: compDragBps - maxFeeDragBps,
        unit: "BPS",
        status: "WARNING",
        detail: `Gross-to-Net IRR drag is ${compDragBps.toFixed(0)} bps (> ${maxFeeDragBps} bps threshold) — review double-layer FoF management fees, carry, and subscription-line expense.`,
        refs: [f.grossIrrPct.ref, f.netIrrPct.ref],
      });
    } else {
      pushCheck({
        kind: "LP_MULTIPLE_IDENTITIES",
        sheetName: f.netIrrPct.ref.sheet,
        category: "Gross-to-Net Fee & Carry Drag",
        title: `Gross-to-Net IRR Fee Drag Discipline (<= ${maxFeeDragBps} bps)`,
        expectedValue: maxFeeDragBps,
        actualValue: compDragBps,
        variance: compDragBps - maxFeeDragBps,
        unit: "BPS",
        status: "PASS",
        detail: `Gross-to-Net IRR drag of ${compDragBps.toFixed(0)} bps is within the ${maxFeeDragBps} bps institutional benchmark.`,
        refs: [f.grossIrrPct.ref, f.netIrrPct.ref],
      });
    }
  }
  if (f.grossMoic !== undefined && effTvpi !== undefined) {
    const inverted = effTvpi > f.grossMoic.value + multTol;
    pushCheck({
      kind: "LP_MULTIPLE_IDENTITIES",
      sheetName: f.grossMoic.ref.sheet,
      category: "Gross-to-Net Fee & Carry Drag",
      title: "Gross MOIC >= Net TVPI Monotonicity Guard",
      expectedValue: f.grossMoic.value,
      actualValue: effTvpi,
      variance: effTvpi - f.grossMoic.value,
      unit: "MULT",
      status: inverted ? "FAIL" : "PASS",
      detail: inverted
        ? `Net TVPI (${effTvpi.toFixed(2)}×) exceeds Gross MOIC (${f.grossMoic.value.toFixed(2)}×) — mathematically impossible after fees & carry.`
        : `Gross MOIC (${f.grossMoic.value.toFixed(2)}×) >= Net TVPI (${effTvpi.toFixed(2)}×) ordering verified.`,
      refs: [f.grossMoic.ref, ...(f.tvpi ? [f.tvpi.ref] : [])],
    });
  }

  // ── 4. Secondary Purchase Pricing, Day-1 Uplift & PME Consistency ───────────
  const effRefNav = f.referenceNav?.value;
  let effPctOfNav = f.purchasePricePctOfNav?.value;
  let effDiscountPct = f.secondaryDiscountPct?.value;
  let effPurchasePrice = f.purchasePrice?.value;

  if (f.purchasePricePctOfNav !== undefined && f.secondaryDiscountPct !== undefined) {
    const expDisc = 100 - f.purchasePricePctOfNav.value;
    const diff = f.secondaryDiscountPct.value - expDisc;
    const pass = Math.abs(diff) <= pctTol;
    pushCheck({
      kind: "LP_SECONDARY_PME",
      sheetName: f.secondaryDiscountPct.ref.sheet,
      category: "Secondary Pricing & Day-1 Uplift",
      title: "Secondary Discount to NAV Proof (100% − % of NAV)",
      expectedValue: expDisc,
      actualValue: f.secondaryDiscountPct.value,
      variance: diff,
      unit: "PCT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Secondary Discount ${f.secondaryDiscountPct.value.toFixed(2)}% reconciles to 100% − ${f.purchasePricePctOfNav.value.toFixed(2)}% of NAV.`
        : `Reported Secondary Discount ${f.secondaryDiscountPct.value.toFixed(2)}% disagrees with 100% − ${f.purchasePricePctOfNav.value.toFixed(2)}% (${expDisc.toFixed(2)}%).`,
      refs: [f.purchasePricePctOfNav.ref, f.secondaryDiscountPct.ref],
    });
  } else if (effPctOfNav !== undefined) {
    effDiscountPct = 100 - effPctOfNav;
  } else if (effDiscountPct !== undefined) {
    effPctOfNav = 100 - effDiscountPct;
  }

  if (effRefNav !== undefined && effPctOfNav !== undefined && effPurchasePrice !== undefined) {
    const expPrice = effRefNav * (effPctOfNav / 100);
    const diff = effPurchasePrice - expPrice;
    const pass = Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "LP_SECONDARY_PME",
      sheetName: f.purchasePrice!.ref.sheet,
      category: "Secondary Pricing & Day-1 Uplift",
      title: "Secondary Purchase Price Bridge (Reference NAV × % of NAV)",
      expectedValue: expPrice,
      actualValue: effPurchasePrice,
      variance: diff,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Purchase Price ${formatPeLpMoney(effPurchasePrice, currency)} equals Reference NAV (${formatPeLpMoney(effRefNav, currency)}) × ${effPctOfNav.toFixed(2)}%.`
        : `Purchase Price ${formatPeLpMoney(effPurchasePrice, currency)} disagrees with Reference NAV × ${effPctOfNav.toFixed(2)}% (${formatPeLpMoney(expPrice, currency)}) by ${formatPeLpMoney(diff, currency)}.`,
      refs: [f.referenceNav!.ref, f.purchasePricePctOfNav?.ref, f.secondaryDiscountPct?.ref, f.purchasePrice!.ref].filter((r): r is PeLpCellRef => Boolean(r)),
    });
  } else if (effRefNav !== undefined && effPctOfNav !== undefined) {
    effPurchasePrice = effRefNav * (effPctOfNav / 100);
  }

  // Day-1 Implied NAV Uplift ($ and %)
  let effUpliftDollars = f.day1UpliftDollars?.value;
  let effUpliftPct = f.day1UpliftPct?.value;
  if (effRefNav !== undefined && effPurchasePrice !== undefined && effPurchasePrice > 0) {
    const compUpliftD = effRefNav - effPurchasePrice;
    const compUpliftP = (effRefNav / effPurchasePrice - 1) * 100;
    if (f.day1UpliftDollars !== undefined) {
      const diff = f.day1UpliftDollars.value - compUpliftD;
      const pass = Math.abs(diff) <= moneyTol;
      pushCheck({
        kind: "LP_SECONDARY_PME",
        sheetName: f.day1UpliftDollars.ref.sheet,
        category: "Secondary Pricing & Day-1 Uplift",
        title: "Day-1 Implied NAV Uplift ($) Proof (Reference NAV − Purchase Price)",
        expectedValue: compUpliftD,
        actualValue: f.day1UpliftDollars.value,
        variance: diff,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Day-1 NAV Uplift ${formatPeLpMoney(f.day1UpliftDollars.value, currency)} equals Reference NAV − Purchase Price.`
          : `Reported Day-1 Uplift ${formatPeLpMoney(f.day1UpliftDollars.value, currency)} disagrees with Reference NAV − Purchase Price (${formatPeLpMoney(compUpliftD, currency)}).`,
        refs: [f.referenceNav!.ref, f.purchasePrice?.ref, f.day1UpliftDollars.ref].filter((r): r is PeLpCellRef => Boolean(r)),
      });
    } else {
      effUpliftDollars = compUpliftD;
    }
    if (f.day1UpliftPct !== undefined) {
      const diff = f.day1UpliftPct.value - compUpliftP;
      const pass = Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "LP_SECONDARY_PME",
        sheetName: f.day1UpliftPct.ref.sheet,
        category: "Secondary Pricing & Day-1 Uplift",
        title: "Day-1 Implied NAV Uplift (%) Proof ((Ref NAV / Purchase Price) − 1)",
        expectedValue: compUpliftP,
        actualValue: f.day1UpliftPct.value,
        variance: diff,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Day-1 Uplift ${f.day1UpliftPct.value.toFixed(2)}% reconciles to (${formatPeLpMoney(effRefNav, currency)} / ${formatPeLpMoney(effPurchasePrice, currency)} − 1).`
          : `Reported Day-1 Uplift ${f.day1UpliftPct.value.toFixed(2)}% disagrees with computed ${compUpliftP.toFixed(2)}% (common trap: confusing discount % with uplift %!).`,
        refs: [f.referenceNav!.ref, f.purchasePrice?.ref, f.day1UpliftPct.ref].filter((r): r is PeLpCellRef => Boolean(r)),
      });
    } else {
      effUpliftPct = compUpliftP;
    }
  }

  // Deferred Payment & Upfront Equity Funded + Total Secondary Exposure (RT134-10: Deferred Payment <= Purchase Price guard!)
  let effUpfront = f.upfrontEquityFunded?.value;
  if (effPurchasePrice !== undefined && f.deferredPayment !== undefined) {
    if (f.deferredPayment.value > effPurchasePrice + moneyTol) {
      pushCheck({
        kind: "LP_SECONDARY_PME",
        sheetName: f.deferredPayment.ref.sheet,
        category: "Secondary Pricing & Day-1 Uplift",
        title: "Deferred Payment Upper-Bound Guard (Deferred <= Purchase Price)",
        expectedValue: effPurchasePrice,
        actualValue: f.deferredPayment.value,
        variance: f.deferredPayment.value - effPurchasePrice,
        unit: "MONEY",
        status: "FAIL",
        detail: `Deferred Payment (${formatPeLpMoney(f.deferredPayment.value, currency)}) exceeds Secondary Purchase Price (${formatPeLpMoney(effPurchasePrice, currency)}), implying negative upfront equity funded.`,
        refs: [f.purchasePrice?.ref, f.deferredPayment.ref].filter((r): r is PeLpCellRef => Boolean(r)),
      });
    }
    const expUpfront = effPurchasePrice - f.deferredPayment.value;
    if (f.upfrontEquityFunded !== undefined) {
      const diff = f.upfrontEquityFunded.value - expUpfront;
      const pass = Math.abs(diff) <= moneyTol;
      pushCheck({
        kind: "LP_SECONDARY_PME",
        sheetName: f.upfrontEquityFunded.ref.sheet,
        category: "Secondary Pricing & Day-1 Uplift",
        title: "Upfront Closing Payment Proof (Purchase Price − Deferred Payment)",
        expectedValue: expUpfront,
        actualValue: f.upfrontEquityFunded.value,
        variance: diff,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Upfront Payment ${formatPeLpMoney(f.upfrontEquityFunded.value, currency)} reconciles to Purchase Price − Deferred Payment.`
          : `Upfront Payment ${formatPeLpMoney(f.upfrontEquityFunded.value, currency)} disagrees with Purchase Price − Deferred Payment (${formatPeLpMoney(expUpfront, currency)}).`,
        refs: [f.purchasePrice?.ref, f.deferredPayment.ref, f.upfrontEquityFunded.ref].filter((r): r is PeLpCellRef => Boolean(r)),
      });
    } else {
      effUpfront = expUpfront;
    }
  }

  let effTotalSecExp = f.totalSecondaryExposure?.value;
  const assumedUnf = f.assumedUnfunded?.value;
  if (effPurchasePrice !== undefined && assumedUnf !== undefined) {
    const expSecExp = effPurchasePrice + assumedUnf;
    if (f.totalSecondaryExposure !== undefined) {
      const diff = f.totalSecondaryExposure.value - expSecExp;
      const pass = Math.abs(diff) <= moneyTol;
      pushCheck({
        kind: "LP_SECONDARY_PME",
        sheetName: f.totalSecondaryExposure.ref.sheet,
        category: "Secondary Pricing & Day-1 Uplift",
        title: "Total Secondary Exposure Proof (Purchase Price + Assumed Unfunded)",
        expectedValue: expSecExp,
        actualValue: f.totalSecondaryExposure.value,
        variance: diff,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Total Secondary Exposure ${formatPeLpMoney(f.totalSecondaryExposure.value, currency)} equals Purchase Price + Assumed Unfunded.`
          : `Total Secondary Exposure ${formatPeLpMoney(f.totalSecondaryExposure.value, currency)} disagrees with Purchase Price + Assumed Unfunded (${formatPeLpMoney(expSecExp, currency)}).`,
        refs: [f.purchasePrice?.ref, f.assumedUnfunded!.ref, f.totalSecondaryExposure.ref].filter((r): r is PeLpCellRef => Boolean(r)),
      });
    } else {
      effTotalSecExp = expSecExp;
    }
  }

  // Public Market Equivalent (KS-PME & Direct Alpha Sign-Consistency Gate — RT134-09 hardened!)
  if (f.ksPme !== undefined) {
    const pme = f.ksPme.value;
    const invalid = pme <= 0;
    if (invalid) criticalBreach = true;
    const under = !invalid && pme < minPme - 1e-6;
    pushCheck({
      kind: "LP_SECONDARY_PME",
      sheetName: f.ksPme.ref.sheet,
      category: "Public Market Equivalent (PME)",
      title: `Kaplan-Schoar PME Benchmark Gate (>= ${minPme.toFixed(2)}×)`,
      expectedValue: minPme,
      actualValue: pme,
      variance: pme - minPme,
      unit: "MULT",
      status: invalid ? "FAIL" : under ? "WARNING" : "PASS",
      detail: invalid
        ? `KS-PME (${pme.toFixed(2)}×) must be strictly positive.`
        : under
          ? `KS-PME ${pme.toFixed(2)}× trails the ${minPme.toFixed(2)}× public benchmark (private portfolio underperformed liquid public equities).`
          : `KS-PME ${pme.toFixed(2)}× outperforms the ${minPme.toFixed(2)}× public benchmark (+${((pme - 1) * 100).toFixed(1)}% cumulative excess wealth).`,
      refs: [f.ksPme.ref],
    });
  }

  if (f.ksPme !== undefined && f.directAlphaBps !== undefined && f.ksPme.value > 0) {
    const pme = f.ksPme.value;
    const alpha = f.directAlphaBps.value;
    const contradicts =
      (pme >= 1.02 && alpha < -25) ||
      (pme <= 0.98 && alpha > 25) ||
      (Math.abs(pme - 1.0) <= 0.02 && Math.abs(alpha) > 150) ||
      (pme >= 1.05 && alpha <= 0) ||
      (pme <= 0.95 && alpha >= 0);
    if (contradicts) criticalBreach = true;
    pushCheck({
      kind: "LP_SECONDARY_PME",
      sheetName: f.directAlphaBps.ref.sheet,
      category: "Public Market Equivalent (PME)",
      title: "KS-PME vs Direct Alpha Sign-Consistency Gate",
      actualValue: alpha,
      unit: "BPS",
      status: contradicts ? "FAIL" : "PASS",
      detail: contradicts
        ? `PME SIGN CONTRADICTION: KS-PME is ${pme.toFixed(2)}× while Direct Alpha is ${alpha.toFixed(0)} bps! Mathematically, KS-PME > 1.00× requires positive Direct Alpha, KS-PME = 1.00× requires ~0 bps Direct Alpha, and KS-PME < 1.00× requires negative Direct Alpha.`
        : `KS-PME (${pme.toFixed(2)}×) and Direct Alpha (${alpha >= 0 ? "+" : ""}${alpha.toFixed(0)} bps) are sign-consistent.`,
      refs: [f.ksPme.ref, f.directAlphaBps.ref],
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
      metrics: { currency, lpScore: 0, lpGrade: "F" },
      fundSchedule,
      checks: [],
      warnings: [...warnings, "LP / Secondary fields detected, but insufficient paired data to execute deterministic proofs."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: PeLpAuditReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let lpScore = Math.max(0, Math.min(100, Math.round(100 - failCount * 16 - warningCount * 5)));
  if (criticalBreach) lpScore = Math.min(lpScore, 40);
  const lpGrade = clampGrade(lpScore);

  const metrics: PeLpMetrics = {
    currency,
    totalCommitment: effCommitment,
    paidInCapital: effPaidIn,
    recallableDistributions: f.recallableDistributions?.value,
    unfundedCommitment: effUnfunded,
    calledPct: effCalledPct,
    targetAllocation: f.targetAllocation?.value,
    overCommitmentRatioPct: effOverCommitPct,
    liquidReserves: f.liquidReserves?.value,
    creditLineAvailable: f.creditLineAvailable?.value,
    liquidityCoverageRatio: effLiqCov,
    cumulativeDistributions: effDist,
    residualNav: effNav,
    totalValue: effTotalValue,
    netGainLoss: effNetGain,
    dpi: effDpi,
    rvpi: effRvpi,
    tvpi: effTvpi,
    grossMoic: f.grossMoic?.value,
    grossIrrPct: f.grossIrrPct?.value,
    netIrrPct: f.netIrrPct?.value,
    feeDragBps: effFeeDragBps,
    referenceNav: effRefNav,
    purchasePricePctOfNav: effPctOfNav,
    secondaryDiscountPct: effDiscountPct,
    purchasePrice: effPurchasePrice,
    deferredPayment: f.deferredPayment?.value,
    upfrontEquityFunded: effUpfront,
    assumedUnfunded: assumedUnf,
    totalSecondaryExposure: effTotalSecExp,
    day1UpliftDollars: effUpliftDollars,
    day1UpliftPct: effUpliftPct,
    ksPme: f.ksPme?.value,
    directAlphaBps: f.directAlphaBps?.value,
    lpScore,
    lpGrade,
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
    fundSchedule,
    checks,
    warnings,
  };
}

export function renderPeSecondaryLpMarkdown(
  report: PeLpAuditReport,
  engagement?: EngagementMetadata,
): string {
  const esc = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\r\n\u2028\u2029]+/g, " ")
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/[`*_~<>[\]]/g, "\\$&");

  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fmtM = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? formatPeLpMoney(v, ccy) : "—");
  const fmtP = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fmtX = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}×` : "—");
  const fmtCheckVal = (v: number | undefined, unit: PeLpAuditCheck["unit"], c: string) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "MULT") return `${v.toFixed(2)}×`;
    if (unit === "BPS") return `${v.toFixed(0)} bps`;
    return formatPeLpMoney(v, c);
  };

  const lines: string[] = [
    `# Crossfoot Institutional PE/VC Fund-of-Funds & Secondary LP Audit Memo`,
    ``,
    `- **Engine Version:** v${esc(report.version)}`,
    `- **Source:** ${esc(report.sourceName)}`,
    ...(engagement?.clientName ? [`- **LP / Fund-of-Funds:** ${esc(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Valuation / As-Of Date:** ${esc(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${esc(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${esc(engagement.reviewer)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** — LP Portfolio Integrity Score **${m.lpScore}/100 (${m.lpGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    ``,
    `## Key Portfolio, Liquidity, Secondary Pricing & PME Metrics (${esc(ccy)})`,
    ``,
    `| Metric | Value |`,
    `| --- | --- |`,
    `| Total Commitment / Paid-In / Unfunded | ${fmtM(m.totalCommitment)} / ${fmtM(m.paidInCapital)} (${fmtP(m.calledPct)}) / ${fmtM(m.unfundedCommitment)} |`,
    `| Distributions / Residual NAV / Total Value | ${fmtM(m.cumulativeDistributions)} / ${fmtM(m.residualNav)} / ${fmtM(m.totalValue)} |`,
    `| DPI / RVPI / TVPI | ${fmtX(m.dpi)} / ${fmtX(m.rvpi)} / ${fmtX(m.tvpi)} |`,
    `| Gross IRR / Net IRR / Fee Drag | ${fmtP(m.grossIrrPct)} / ${fmtP(m.netIrrPct)} / ${m.feeDragBps !== undefined && Number.isFinite(m.feeDragBps) ? `${m.feeDragBps.toFixed(0)} bps` : "—"} |`,
    `| Over-Commitment Ratio / Liquidity Coverage | ${fmtP(m.overCommitmentRatioPct)} / ${fmtX(m.liquidityCoverageRatio)} |`,
    `| Secondary Pricing (% of NAV / Discount / Day-1 Uplift) | ${fmtP(m.purchasePricePctOfNav)} / ${fmtP(m.secondaryDiscountPct)} / ${fmtM(m.day1UpliftDollars)} (${fmtP(m.day1UpliftPct)}) |`,
    `| KS-PME / Direct Alpha | ${fmtX(m.ksPme)} / ${m.directAlphaBps !== undefined && Number.isFinite(m.directAlphaBps) ? `${m.directAlphaBps >= 0 ? "+" : ""}${m.directAlphaBps.toFixed(0)} bps` : "—"} |`,
    ``,
  ];

  if (report.fundSchedule.length > 0) {
    lines.push(
      `## Underlying Fund Portfolio Schedule (${report.fundSchedule.length} Funds)`,
      ``,
      `| Fund | Vintage | Commitment | Paid-In | Unfunded | Distributions | NAV | DPI | RVPI | TVPI | Net IRR | KS-PME |`,
      `| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |`,
    );
    for (const fr of report.fundSchedule) {
      lines.push(
        `| ${esc(fr.fundName)} | ${fr.vintageYear ?? "—"} | ${fmtM(fr.commitment)} | ${fmtM(fr.paidIn)} | ${fmtM(fr.unfunded)} | ${fmtM(fr.distributions)} | ${fmtM(fr.residualNav)} | ${fmtX(fr.dpi)} | ${fmtX(fr.rvpi)} | ${fmtX(fr.tvpi)} | ${fmtP(fr.netIrrPct)} | ${fmtX(fr.ksPme)} |`,
      );
    }
    lines.push(``);
  }

  lines.push(
    `## Deterministic Audit Proofs (${report.checks.length} Checks)`,
    ``,
    `| ID | Category | Proof | Expected | Actual | Status | Cells |`,
    `| --- | --- | --- | --- | --- | --- | --- |`,
  );
  for (const c of report.checks) {
    const refs =
      Array.from(new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`)))).join(", ") || "—";
    lines.push(
      `| ${esc(c.id)} | ${esc(c.category)} | ${esc(c.title)} | ${esc(fmtCheckVal(c.expectedValue, c.unit, c.currency))} | ${esc(fmtCheckVal(c.actualValue, c.unit, c.currency))} | **${c.status}** | ${esc(refs)} |`,
    );
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings & Scope Notes`, ``);
    for (const w of report.warnings) {
      lines.push(`- ${esc(w)}`);
    }
  }

  return lines.join("\n") + "\n";
}
