/**
 * Crossfoot v14.2.0 — Enterprise Platform Super-Engine #20 (HISTORIC 20th SUPER-ENGINE & 1,550 FNS!):
 * Institutional Real Estate Development Waterfall, LP/GP Promote IRR Hurdles,
 * Preferred Return, GP Catch-Up & Clawback Audit Engine
 *
 * Deterministic, zero-upload verification of Institutional PERE / REPE JV Development & Acquisition Waterfalls:
 *  1. Development Capital Stack & Co-Invest Integrity:
 *     Total Dev Cost = Land + Hard Costs + Soft Costs & Carry + Contingency;
 *     Total Sources = Senior Debt (+ Mezz) + Total Equity === Total Dev Cost;
 *     LTC (%) = Total Debt / Total Dev Cost;
 *     LP Equity + GP Co-Invest === Total Equity; LP Share (%) + GP Co-Invest (%) === 100%
 *  2. Stabilized Development Yield, Exit Valuation & Net Distributable Proceeds:
 *     Yield on Cost (%) = Stabilized NOI / Total Dev Cost;
 *     Gross Exit Value = Stabilized NOI / Exit Cap Rate;
 *     Dev Spread (bps) = (Yield on Cost − Exit Cap Rate) × 100;
 *     Net Distributable Proceeds = Gross Exit Value − Selling Costs − Debt Payoff (+ Interim Operating CF);
 *     Project Profit = Net Proceeds − Total Equity; Project Equity Multiple (EM) = Net Proceeds / Total Equity
 *  3. Institutional 4-Tier LP/GP Waterfall, Promote, Catch-Up & Clawback Verification:
 *     Per-Tier Footing (LP Tier Dist + GP Tier Dist === Tier Total Dist) & Sum of All Tiers === Net Proceeds;
 *     Total LP Distributions + Total GP Distributions === Net Distributable Proceeds (ZERO Leakage!);
 *     LP EM = Total LP Dist / LP Equity; GP EM = Total GP Dist / GP Equity;
 *     GP Promote ($) = Total GP Dist − (Net Proceeds × GP Co-Invest %);
 *     Effective GP Profit Share (%) = (GP Dist − GP Equity) / (Net Proceeds − Total Equity);
 *     Partner IRR Ordering (GP IRR >= Project IRR >= LP IRR when Promote > 0 & Profitable);
 *     GP CLAWBACK BREACH Gate (FAIL if GP Promote > 0 while LP fails Preferred Return or Return of Capital!)
 *  4. Fail-Closed Formula Error Gate, Multi-Currency Isolation, Multi-Page PDF Parity & Warnings Surfacing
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

export interface ReWaterfallCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type ReWaterfallCheckKind =
  | "RE_EVAL_ERROR"
  | "RE_CAPITAL_STACK"
  | "RE_DEV_YIELD_EXIT"
  | "RE_WATERFALL_PROMOTE";

export interface ReWaterfallAuditCheck {
  id: string;
  kind: ReWaterfallCheckKind;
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
  refs: ReWaterfallCellRef[];
}

export interface ReWaterfallTierRow {
  tierLabel: string;
  row: number;
  hurdleIrrPct?: number;
  lpSplitPct?: number;
  gpSplitPct?: number;
  tierTotalDist?: number;
  lpDist?: number;
  gpDist?: number;
  refs?: Partial<Record<"tierTotalDist" | "lpDist" | "gpDist" | "lpSplitPct" | "gpSplitPct", ReWaterfallCellRef>>;
}

export interface ReWaterfallMetrics {
  currency: string;
  // Capital Stack
  landCost?: number;
  hardCosts?: number;
  softCosts?: number;
  contingencyCost?: number;
  totalDevCost?: number;
  seniorDebt?: number;
  mezzDebt?: number;
  totalDebt?: number;
  ltcPct?: number;
  lpEquity?: number;
  gpEquity?: number;
  totalEquity?: number;
  lpSharePct?: number;
  gpSharePct?: number;
  // Development Yield & Exit
  stabilizedNoi?: number;
  yieldOnCostPct?: number;
  exitCapRatePct?: number;
  devSpreadBps?: number;
  grossExitValue?: number;
  sellingCosts?: number;
  debtPayoff?: number;
  interimCashFlow?: number;
  netDistributableProceeds?: number;
  projectProfit?: number;
  projectEm?: number;
  projectIrrPct?: number;
  // Waterfall & Promote
  prefReturnPct?: number;
  accruedPrefRequired?: number;
  gpCatchUpPaid?: number;
  totalLpDist?: number;
  totalGpDist?: number;
  lpEm?: number;
  gpEm?: number;
  lpIrrPct?: number;
  gpIrrPct?: number;
  gpPromoteDollars?: number;
  gpEffectiveProfitSharePct?: number;
  gpClawbackLiability?: number;
  // Score
  reScore: number;
  reGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface ReWaterfallAuditReport {
  version: string;
  evaluatedAtIso: string;
  sourceName: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: ReWaterfallMetrics;
  waterfallTiers: ReWaterfallTierRow[];
  checks: ReWaterfallAuditCheck[];
  warnings: string[];
}

export interface ReWaterfallAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface ReWaterfallAuditOptions {
  /** Maximum Loan-to-Cost (%) before Watch (default 75.0%) */
  maxLtcPct?: number;
  /** Minimum Development Yield-on-Cost Spread over Exit Cap Rate in bps before Watch (default 100 bps) */
  minDevSpreadBps?: number;
  /** Minimum GP Co-Invest share (%) before skin-in-the-game Watch (default 5.0%) */
  minGpCoinvestPct?: number;
  /** Materiality tolerance in currency units */
  materiality?: number;
  /** Optional explicit ISO-4217 currency override */
  currency?: string;
}

interface ExtractedItem {
  value: number;
  rawValue: number;
  isPctFormat: boolean;
  ref: ReWaterfallCellRef;
  label: string;
  col: number;
  row: number;
  scale: number;
  currency?: string;
}

interface ReFieldMap {
  landCost?: ExtractedItem;
  hardCosts?: ExtractedItem;
  softCosts?: ExtractedItem;
  contingencyCost?: ExtractedItem;
  totalDevCost?: ExtractedItem;
  seniorDebt?: ExtractedItem;
  mezzDebt?: ExtractedItem;
  totalDebt?: ExtractedItem;
  ltcPct?: ExtractedItem;
  lpEquity?: ExtractedItem;
  gpEquity?: ExtractedItem;
  totalEquity?: ExtractedItem;
  lpSharePct?: ExtractedItem;
  gpSharePct?: ExtractedItem;

  stabilizedNoi?: ExtractedItem;
  yieldOnCostPct?: ExtractedItem;
  exitCapRatePct?: ExtractedItem;
  devSpreadBps?: ExtractedItem;
  grossExitValue?: ExtractedItem;
  sellingCosts?: ExtractedItem;
  debtPayoff?: ExtractedItem;
  interimCashFlow?: ExtractedItem;
  netDistributableProceeds?: ExtractedItem;
  projectProfit?: ExtractedItem;
  projectEm?: ExtractedItem;
  projectIrrPct?: ExtractedItem;

  prefReturnPct?: ExtractedItem;
  accruedPrefRequired?: ExtractedItem;
  gpCatchUpPaid?: ExtractedItem;
  totalLpDist?: ExtractedItem;
  totalGpDist?: ExtractedItem;
  lpEm?: ExtractedItem;
  gpEm?: ExtractedItem;
  lpIrrPct?: ExtractedItem;
  gpIrrPct?: ExtractedItem;
  gpPromoteDollars?: ExtractedItem;
  gpEffectiveProfitSharePct?: ExtractedItem;
  gpClawbackLiability?: ExtractedItem;
}

const EXCEL_ERR_RE = /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|FIELD!|UNKNOWN!|GETTING_DATA)$/i;

const RE_PCT_KEYS = new Set<keyof ReFieldMap>([
  "ltcPct",
  "lpSharePct",
  "gpSharePct",
  "yieldOnCostPct",
  "exitCapRatePct",
  "projectIrrPct",
  "prefReturnPct",
  "lpIrrPct",
  "gpIrrPct",
  "gpEffectiveProfitSharePct",
]);

const RE_MULT_KEYS = new Set<keyof ReFieldMap>([
  "projectEm",
  "lpEm",
  "gpEm",
]);

const RE_BPS_KEYS = new Set<keyof ReFieldMap>([
  "devSpreadBps",
]);

const RE_ANCHOR_KEYS = new Set<keyof ReFieldMap>([
  "lpEquity",
  "gpEquity",
  "lpSharePct",
  "gpSharePct",
  "totalLpDist",
  "totalGpDist",
  "lpEm",
  "gpEm",
  "lpIrrPct",
  "gpIrrPct",
  "gpPromoteDollars",
  "gpCatchUpPaid",
  "gpClawbackLiability",
  "yieldOnCostPct",
  "exitCapRatePct",
  "devSpreadBps",
  "landCost",
  "hardCosts",
  "ltcPct",
  "netDistributableProceeds",
]);

const RE_SPECIFIC_ANCHOR_KEYS = new Set<keyof ReFieldMap>([
  "lpEquity",
  "gpEquity",
  "lpSharePct",
  "gpSharePct",
  "totalLpDist",
  "totalGpDist",
  "lpEm",
  "gpEm",
  "lpIrrPct",
  "gpIrrPct",
  "gpPromoteDollars",
  "gpCatchUpPaid",
  "gpClawbackLiability",
  "yieldOnCostPct",
  "exitCapRatePct",
  "devSpreadBps",
  "landCost",
  "hardCosts",
  "ltcPct",
]);

function sanitizeIsoCurrency(raw?: string): string | undefined {
  if (!raw) return undefined;
  const cleaned = raw.trim().toUpperCase().replace(/[^A-Z]/g, "");
  return /^[A-Z]{3}$/.test(cleaned) ? cleaned : undefined;
}

function detectCurrencyFromText(text: string): string | undefined {
  const s = text.trim();
  if (!s) return undefined;
  if (/\bEUR\b|€/.test(s)) return "EUR";
  if (/\bGBP\b|£/.test(s)) return "GBP";
  if (/\bJPY\b|¥|JP¥/.test(s)) return "JPY";
  if (/\bCHF\b/.test(s)) return "CHF";
  if (/\bCAD\b|C\$|CA\$/.test(s)) return "CAD";
  if (/\bAUD\b|A\$|AU\$/.test(s)) return "AUD";
  if (/\bHKD\b|HK\$/.test(s)) return "HKD";
  if (/\bNZD\b|NZ\$/.test(s)) return "NZD";
  if (/\bUSD\b|US\$/.test(s)) return "USD";
  if (/\bSGD\b|(?<![A-Za-z])S\$/.test(s)) return "SGD";
  if (/\bINR\b|₹/.test(s)) return "INR";
  if (/\bKRW\b|₩/.test(s)) return "KRW";
  if (/(?<![A-Za-z])\$/.test(s)) return "USD";
  return undefined;
}

function isPercentNumFmt(numFmt?: string): boolean {
  if (!numFmt) return false;
  const stripped = numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return stripped.includes("%");
}

function detectCurrencyFromNumFmt(numFmt?: string): string | undefined {
  if (!numFmt) return undefined;
  const clean = numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  if (/\[\$€|EUR/i.test(clean)) return "EUR";
  if (/\[\$£|GBP/i.test(clean)) return "GBP";
  if (/\[\$¥|JPY/i.test(clean)) return "JPY";
  if (/\[\$C\$|CAD/i.test(clean)) return "CAD";
  if (/\[\$A\$|AUD/i.test(clean)) return "AUD";
  if (/\[\$HK\$|HKD/i.test(clean)) return "HKD";
  if (/\[\$NZ\$|NZD/i.test(clean)) return "NZD";
  if (/\[\$MX\$|MXN/i.test(clean)) return "MXN";
  if (/\[\$NT\$|TWD/i.test(clean)) return "TWD";
  if (/\[\$R\$|BRL/i.test(clean)) return "BRL";
  if (/\[\$S\$|SGD/i.test(clean)) return "SGD";
  if (/\[\$CHF|CHF/i.test(clean)) return "CHF";
  if (/\[\$\$|\[\$-409\]|\bUSD\b|(?<![A-Za-z\[])\$/i.test(clean)) return "USD";
  return undefined;
}

function getNumericCellValue(cell: XlsxCellModel | undefined): {
  val: number;
  isPctFmt: boolean;
  isBpsText: boolean;
  isError: boolean;
  errCode?: string;
} | null {
  if (!cell) return null;
  if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") {
    const code =
      typeof cell.evaluatedValue === "string" && EXCEL_ERR_RE.test(cell.evaluatedValue.trim())
        ? cell.evaluatedValue.trim()
        : typeof cell.cachedValue === "string" && EXCEL_ERR_RE.test(cell.cachedValue.trim())
          ? cell.cachedValue.trim()
          : "#ERROR!";
    return { val: Number.NaN, isPctFmt: false, isBpsText: false, isError: true, errCode: code };
  }
  if (typeof cell.evaluatedValue === "string" && EXCEL_ERR_RE.test(cell.evaluatedValue.trim())) {
    return { val: Number.NaN, isPctFmt: false, isBpsText: false, isError: true, errCode: cell.evaluatedValue.trim() };
  }
  if (typeof cell.cachedValue === "string" && EXCEL_ERR_RE.test(cell.cachedValue.trim())) {
    return { val: Number.NaN, isPctFmt: false, isBpsText: false, isError: true, errCode: cell.cachedValue.trim() };
  }
  const hasFormula = Boolean(cell.formula);
  const ev = cell.evaluatedValue;
  const cv = cell.cachedValue;
  let chosen: unknown;
  if (hasFormula && ev !== undefined) {
    if (typeof ev === "number" && !Number.isFinite(ev)) {
      return { val: Number.NaN, isPctFmt: false, isBpsText: false, isError: true, errCode: "#NUM!" };
    }
    chosen = ev;
  } else if (ev !== undefined && ev !== null && ev !== "") {
    chosen = ev;
  } else {
    chosen = cv;
  }
  const fmtPct = isPercentNumFmt(cell.numFmt);
  if (typeof chosen === "number") {
    if (!Number.isFinite(chosen)) return { val: Number.NaN, isPctFmt: false, isBpsText: false, isError: true, errCode: "#NUM!" };
    return { val: chosen, isPctFmt: fmtPct, isBpsText: false, isError: false };
  }
  if (typeof chosen === "string") {
    const s = chosen.trim();
    if (!s || /^[—–-]+$/.test(s)) return null;
    if (EXCEL_ERR_RE.test(s)) return { val: Number.NaN, isPctFmt: false, isBpsText: false, isError: true, errCode: s };
    const bpsM = s.match(/^([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*bps$/i);
    if (bpsM) {
      const n = Number(bpsM[1]!.replace(/,/g, ""));
      if (Number.isFinite(n)) return { val: n, isPctFmt: false, isBpsText: true, isError: false };
    }
    const pctM = s.match(/^([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*%$/);
    if (pctM) {
      const n = Number(pctM[1]!.replace(/,/g, ""));
      if (Number.isFinite(n)) return { val: n / 100, isPctFmt: true, isBpsText: false, isError: false };
    }
    const multM = s.match(/^([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*[x×]$/i);
    if (multM) {
      const n = Number(multM[1]!.replace(/,/g, ""));
      if (Number.isFinite(n)) return { val: n, isPctFmt: false, isBpsText: false, isError: false };
    }
    const parsed = parseFinancialNumber(s, { allowYearLikeNumber: false });
    if (parsed) {
      const n = Number(parsed.valueMicro) / 1_000_000;
      if (Number.isFinite(n)) {
        // RT132-12: Propagate parsed.isBps (e.g. "(125 bps)")!
        if (parsed.isBps) return { val: n, isPctFmt: false, isBpsText: true, isError: false };
        const literalPct = s.includes("%");
        return { val: literalPct ? n / 100 : n, isPctFmt: literalPct || fmtPct, isBpsText: false, isError: false };
      }
    }
  }
  return null;
}

function classifyReWaterfallLabel(rawLabel: string): keyof ReFieldMap | undefined {
  const s = rawLabel.replace(/\s+/g, " ").trim();
  if (!s || s.length > 120) return undefined;
  const low = s.toLowerCase();

  if (/^(?:notes?|assumptions?|summary|comments?|description|line\s+item|waterfall\s+tiers?|capital\s+stack)$/.test(low)) {
    return undefined;
  }

  // ── 1. Capital Stack & Co-Invest (RT132-04: match contingency BEFORE hardCosts/softCosts; isolate Senior Debt (65% LTC) from ltcPct!) ──
  if (/\b(?:construction\s+|development\s+|hard\s+cost\s+|soft\s+cost\s+)?contingency(?:\s+reserve|\s+cost)?\b/.test(low) && !/%|\bpct\b/.test(low)) {
    return "contingencyCost";
  }
  if (/\bland\s*(?:acquisition|purchase|cost|basis)\b/.test(low) && !/%|\bpct\b/.test(low)) {
    return "landCost";
  }
  if (/\bhard\s*(?:construction\s*)?costs?\b|\bconstruction\s*hard\s*costs?\b/.test(low) && !/%|\bpct\b/.test(low)) {
    return "hardCosts";
  }
  if (/\bsoft\s*(?:costs?|&\s*carry|and\s*carry|development\s*costs?)\b/.test(low) && !/%|\bpct\b/.test(low)) {
    return "softCosts";
  }
  if (/\btotal\s*(?:development|project)\s*cost(?:s)?\b|\btotal\s*project\s*basis\b|\btotal\s*uses\b/.test(low) && !/%|\bpct\b|\bper\s+sf\b/.test(low)) {
    return "totalDevCost";
  }
  if (/\b(?:senior\s*(?:construction\s*)?(?:debt|loan)|construction\s*loan)\b/.test(low) && !/\b(?:rate|payoff)\b/.test(low) && !/\bltc\s*(?:%|pct|ratio|rate)\b/.test(low)) {
    return "seniorDebt";
  }
  if (/\bmezz(?:anine)?\s*(?:debt|loan|financing)\b/.test(low) && !/\b(?:rate|payoff)\b/.test(low) && !/\bltc\s*(?:%|pct|ratio|rate)\b/.test(low)) {
    return "mezzDebt";
  }
  if (/\b(?:loan[\s-]*to[\s-]*cost|ltc)\s*(?:\(%\)|%|\b(?:pct|ratio|rate)\b)?/.test(low) && !/\b(?:dollar|amount|debt|loan|facility|commitment|balance|sizing|borrowing|drawn|cap)\b|\$/.test(low)) {
    return "ltcPct";
  }
  if (/\btotal\s*(?:construction\s*|project\s*)?debt(?:\s+financing)?\b/.test(low) && !/%|\bpct\b|\bpayoff\b|\bservice\b/.test(low)) {
    return "totalDebt";
  }
  if (/\blp\s*(?:equity\s*)?(?:ownership|share|co[\s-]*invest\s*share|contribution\s*%)\s*(?:\(%\)|%|\b(?:pct|percent)\b)?|\blp\s*(?:equity\s*)?(?:\(%\)|%)/.test(low) && !/\b(?:split|promote|tier|hurdle|dist|irr|profit)\b/.test(low)) {
    return "lpSharePct";
  }
  if (/\b(?:gp|sponsor)\s*(?:co[\s-]*invest(?:ment)?|equity)\s*(?:ownership|share|%|pct|\(%\))|\b(?:gp|sponsor)\s*(?:co[\s-]*invest\s*)?(?:\(%\)|%)/.test(low) && !/\b(?:split|promote|tier|hurdle|dist|irr|profit|catch[\s-]*up)\b/.test(low)) {
    return "gpSharePct";
  }
  if (/\blp\s*(?:capital\s*contribution|equity(?:\s*contribution|\s*invested)?|committed\s*capital)\b/.test(low) && !/%|\bpct\b|\bshare\b|\bdist\b|\bmultiple\b|\bem\b|\birr\b/.test(low)) {
    return "lpEquity";
  }
  if (/\b(?:gp|sponsor)\s*(?:co[\s-]*invest(?:ment)?|capital\s*contribution|equity(?:\s*contribution|\s*invested)?)\b/.test(low) && !/%|\bpct\b|\bshare\b|\bdist\b|\bmultiple\b|\bem\b|\birr\b|\bpromote\b|\bcatch\b|\bclawback\b/.test(low)) {
    return "gpEquity";
  }
  if (/\btotal\s*(?:jv\s*|project\s*|required\s*)?equity(?:\s*(?:contribution|invested|required))?\b/.test(low) && !/%|\bpct\b|\bmultiple\b|\bem\b/.test(low)) {
    return "totalEquity";
  }

  // ── 2. Development Yield, Exit Valuation & Net Proceeds ──
  if (/\b(?:stabilized|untrended|trended|exit)\s*noi\b|\bstabilized\s*net\s+operating\s+income\b/.test(low) && !/%|\bpct\b|\bmargin\b/.test(low)) {
    return "stabilizedNoi";
  }
  if (/\b(?:development\s*|dev\s*)?(?:yield[\s-]*on[\s-]*cost|yoc|development\s*yield|return\s+on\s+cost)\b/.test(low) && !/\bspread\b/.test(low)) {
    return "yieldOnCostPct";
  }
  if (/\b(?:exit|terminal|reversion)\s*cap(?:italization)?\s*rate\b/.test(low)) {
    return "exitCapRatePct";
  }
  if (/\b(?:development|dev|yoc)\s*spread\b/.test(low)) {
    return "devSpreadBps";
  }
  if (/\b(?:gross\s*(?:exit|sale|terminal|reversion)\s*(?:value|valuation|proceeds)|stabilized\s*(?:exit\s*)?valuation)\b/.test(low) && !/%|\bpct\b|\bper\s+sf\b/.test(low)) {
    return "grossExitValue";
  }
  if (/\b(?:selling|disposition|sale|closing)\s*(?:costs?|expenses?|fees?)\b/.test(low) && !/%|\bpct\b/.test(low)) {
    return "sellingCosts";
  }
  if (/\b(?:debt\s*payoff|loan\s*payoff|repayment\s+of\s+debt|construction\s*loan\s*payoff)\b/.test(low) && !/%|\bpct\b/.test(low)) {
    return "debtPayoff";
  }
  // RT132-04: Match LP/GP partner distributions BEFORE generic "operating distributions" -> interimCashFlow!
  if (/\b(?:total\s*)?lp\s*(?:total\s*|operating\s*|net\s*)?distributions?\b|\blp\s*net\s*proceeds\b/.test(low) && !/%|\bpct\b|\bmultiple\b|\bem\b|\birr\b/.test(low)) {
    return "totalLpDist";
  }
  if (/\b(?:total\s*)?(?:gp|sponsor)\s*(?:total\s*|operating\s*|net\s*)?distributions?\b|\b(?:gp|sponsor)\s*net\s*proceeds\b/.test(low) && !/%|\bpct\b|\bmultiple\b|\bem\b|\birr\b/.test(low)) {
    return "totalGpDist";
  }
  if (/\b(?:interim\s*(?:operating\s*)?cash\s*flow|cumulative\s*operating\s*cash\s*flow|operating\s*distributions?)\b/.test(low) && !/%|\bpct\b/.test(low)) {
    return "interimCashFlow";
  }
  if (/\b(?:net\s*(?:distributable|sale|exit|waterfall)\s*proceeds|total\s*distributable\s*(?:cash|proceeds)|total\s*waterfall\s*distributions?)\b/.test(low) && !/%|\bpct\b/.test(low)) {
    return "netDistributableProceeds";
  }
  if (/\b(?:total\s*)?(?:project|jv|deal)\s*(?:net\s*)?profit\b/.test(low) && !/%|\bpct\b|\bshare\b/.test(low)) {
    return "projectProfit";
  }
  if (/\b(?:project|deal|jv|total)\s*(?:equity\s*multiple|moic|em)\b/.test(low)) {
    return "projectEm";
  }
  if (/\b(?:project|deal|jv|levered|unpromoted)\s*(?:net\s*)?irr\b/.test(low)) {
    return "projectIrrPct";
  }

  // ── 3. Waterfall, Preferred Return, Catch-Up, Promote & Clawback ──
  if (/\b(?:preferred\s*return|pref(?:erred)?\s*(?:hurdle|rate))\s*(?:\(%\)|%|\b(?:pct|rate|hurdle)\b)?/.test(low) && !/\b(?:accrued|dollar|amount|paid|required|distribution)\b|\$/.test(low)) {
    return "prefReturnPct";
  }
  if (/\b(?:accrued|required|total)\s*pref(?:erred)?\s*(?:return)?\b/.test(low) && !/%|\bpct\b|\brate\b/.test(low)) {
    return "accruedPrefRequired";
  }
  if (/\b(?:gp|sponsor)\s*catch[\s-]*up(?:\s*(?:paid|distribution|amount))?\b/.test(low) && !/%|\bpct\b|\bsplit\b/.test(low)) {
    return "gpCatchUpPaid";
  }
  if (/\blp\s*(?:net\s*)?(?:equity\s*multiple|moic|em)\b/.test(low)) {
    return "lpEm";
  }
  if (/\b(?:gp|sponsor)\s*(?:net\s*)?(?:equity\s*multiple|moic|em)\b/.test(low)) {
    return "gpEm";
  }
  if (/\blp\s*(?:net\s*)?irr\b/.test(low)) {
    return "lpIrrPct";
  }
  if (/\b(?:gp|sponsor)\s*(?:net\s*)?irr\b/.test(low)) {
    return "gpIrrPct";
  }
  if (/\b(?:effective\s*)?(?:gp|sponsor)\s*(?:share\s+of\s+profit|profit\s*share|promote\s*load)\s*(?:\(%\)|%|\b(?:pct|rate)\b)?/.test(low)) {
    return "gpEffectiveProfitSharePct";
  }
  if (/\b(?:gp|sponsor)\s*(?:promote|carried\s*interest|carry)(?:\s*(?:dollars?|earned|paid|amount|\(\$\)))?\b|\btotal\s*(?:gp\s*)?promote\b/.test(low) && !/%|\bpct\b|\bsplit\b|\bhurdle\b/.test(low)) {
    return "gpPromoteDollars";
  }
  if (/\b(?:gp|sponsor)\s*clawback(?:\s*(?:liability|obligation|amount|due))?\b/.test(low) && !/%|\bpct\b/.test(low)) {
    return "gpClawbackLiability";
  }

  return undefined;
}

function normalizePctItem(item: ExtractedItem | undefined, impliedPct?: number): number | undefined {
  if (!item || !Number.isFinite(item.rawValue)) return undefined;
  if (item.isPctFormat) return item.rawValue * 100;
  if (item.rawValue === 0) return 0;
  if (Math.abs(item.rawValue) < 1.0) {
    if (impliedPct !== undefined && Number.isFinite(impliedPct)) {
      const asPct = item.rawValue;
      const asDec = item.rawValue * 100;
      return Math.abs(asPct - impliedPct) < Math.abs(asDec - impliedPct) ? asPct : asDec;
    }
    return item.rawValue * 100;
  }
  return item.rawValue;
}

function isTierRowLabel(label: string): boolean {
  const low = label.trim().toLowerCase();
  return /^(?:tier\s*[1-6]|hurdle\s*[1-6]|tranche\s*[1-6]|return\s+of\s+capital|preferred\s+return\s+tier|gp\s+catch[\s-]*up\s+tier|residual\s+promote)/i.test(
    low,
  );
}

interface SheetExtractionResult {
  sheetName: string;
  fields: ReFieldMap;
  waterfallTiers: ReWaterfallTierRow[];
  evalErrors: Array<{ ref: ReWaterfallCellRef; errCode: string; label?: string }>;
  currency?: string;
  mixedCurrencyWarnings: string[];
  scale: number;
  anchorCount: number;
  specificAnchorCount: number;
  fieldCount: number;
}

function classifyTierHeaderCol(raw: string): "hurdleIrrPct" | "lpSplitPct" | "gpSplitPct" | "tierTotalDist" | "lpDist" | "gpDist" | undefined {
  const txt = raw.trim().toLowerCase();
  if (!txt) return undefined;
  // RT132-07: Support "LP %" / "GP %" (no trailing \b after %) AND exclude dollar columns ("GP Promote ($)") from gpSplitPct!
  if (/\bhurdle\b|\birr\s*(?:cap|hurdle|threshold)\b/.test(txt)) return "hurdleIrrPct";
  if (/\blp\s*(?:split|share|pct|percent|\(%\)|%)(?:\b|(?=\s|$|\)))/.test(txt) && !/\$|\bdist|\bamount\b|\bdollars?\b/.test(txt)) return "lpSplitPct";
  if (/\b(?:gp|sponsor)\s*(?:split|share|promote\s*(?:%|pct|percent|\(%\))|pct|percent|\(%\)|%)(?:\b|(?=\s|$|\)))/.test(txt) && !/\$|\bdist|\bamount\b|\bdollars?\b/.test(txt)) return "gpSplitPct";
  if (/\b(?:tier\s*total|total\s*(?:tier\s*)?dist(?:ribution)?|cash\s*available|total\s*cash)\b/.test(txt)) return "tierTotalDist";
  if (/\blp\s*(?:dist(?:ribution)?|cash|proceeds)\b/.test(txt)) return "lpDist";
  if (/\b(?:gp|sponsor)\s*(?:dist(?:ribution)?|cash|proceeds)\b/.test(txt)) return "gpDist";
  return undefined;
}

function extractReWaterfallFromSheet(sheet: XlsxSheetModel): SheetExtractionResult {
  const fields: ReFieldMap = {};
  const waterfallTiers: ReWaterfallTierRow[] = [];
  const evalErrors: Array<{ ref: ReWaterfallCellRef; errCode: string; label?: string }> = [];
  const mixedCurrencyWarnings: string[] = [];
  let bannerScale = 1n;
  let sheetCurrency = detectCurrencyFromText(sheet.name);

  const byRow = new Map<number, XlsxCellModel[]>();
  for (const cell of sheet.cells.values()) {
    const arr = byRow.get(cell.row);
    if (arr) arr.push(cell);
    else byRow.set(cell.row, [cell]);
  }
  const sortedRows = Array.from(byRow.keys()).sort((a, b) => a - b);

  for (const r of sortedRows) {
    if (r > 8) break;
    for (const c of byRow.get(r)!) {
      const txt = typeof c.cachedValue === "string" ? c.cachedValue : typeof c.evaluatedValue === "string" ? c.evaluatedValue : "";
      if (!txt) continue;
      if (bannerScale === 1n) {
        const sc = detectScaleBanner(txt);
        if (sc > 1n) bannerScale = sc;
      }
      if (!sheetCurrency) {
        const cc = detectCurrencyFromText(txt);
        if (cc) sheetCurrency = cc;
      }
    }
  }

  // Detect Waterfall Tier table header columns (LP Split, GP Split, Tier Total, LP Dist, GP Dist, Hurdle IRR)
  let tierHeaderRow = -1;
  const tierCols: Partial<Record<"hurdleIrrPct" | "lpSplitPct" | "gpSplitPct" | "tierTotalDist" | "lpDist" | "gpDist", number>> = {};
  for (const r of sortedRows) {
    const cells = byRow.get(r)!.slice().sort((a, b) => a.col - b.col);
    const localCols: typeof tierCols = {};
    for (const c of cells) {
      const txt = (typeof c.evaluatedValue === "string" ? c.evaluatedValue : typeof c.cachedValue === "string" ? c.cachedValue : "").trim();
      const k = classifyTierHeaderCol(txt);
      if (k && localCols[k] === undefined) localCols[k] = c.col;
    }
    if (localCols.lpDist !== undefined && localCols.gpDist !== undefined) {
      tierHeaderRow = r;
      Object.assign(tierCols, localCols);
      break;
    }
  }

  const scaleNum = Number(bannerScale);

  for (const r of sortedRows) {
    const cells = byRow.get(r)!.slice().sort((a, b) => a.col - b.col);

    // Find label cell skipping short Col-A index markers like "(a)", "1.", "I."
    let labelCell: XlsxCellModel | undefined;
    let labelText = "";
    let fallbackCell: XlsxCellModel | undefined;
    let fallbackText = "";
    for (const c of cells) {
      if (c.col > 4) break;
      const v = typeof c.evaluatedValue === "string" ? c.evaluatedValue : typeof c.cachedValue === "string" ? c.cachedValue : "";
      const t = v.trim();
      if (!t || EXCEL_ERR_RE.test(t) || /^[+-]?[$€£¥₹₩]?\s*\d[\d,.]*\s*[%x×]?$/i.test(t)) continue;
      if (/^(?:\(?[a-z0-9]{1,3}\)?\.?|[ivxlcdm]+\.?|ref|note|#)$/i.test(t)) continue;
      if (!fallbackCell) {
        fallbackCell = c;
        fallbackText = t;
      }
      if (classifyReWaterfallLabel(t) || isTierRowLabel(t)) {
        labelCell = c;
        labelText = t;
        break;
      }
    }
    if (!labelCell && fallbackCell) {
      labelCell = fallbackCell;
      labelText = fallbackText;
    }

    for (const c of cells) {
      const nv = getNumericCellValue(c);
      if (nv?.isError) {
        evalErrors.push({
          ref: { sheet: sheet.name, address: c.address, label: labelText || undefined, sourceKind: "xlsx" },
          errCode: nv.errCode || "#ERROR!",
          label: labelText || undefined,
        });
      }
    }

    if (!labelCell || !labelText) continue;

    // Parse Waterfall Tier table rows below tierHeaderRow
    if (tierHeaderRow > 0 && r > tierHeaderRow && isTierRowLabel(labelText)) {
      const byCol = new Map<number, XlsxCellModel>();
      for (const c of cells) byCol.set(c.col, c);
      const tRow: ReWaterfallTierRow = { tierLabel: labelText, row: r, refs: {} };
      const readTierPct = (col: number | undefined) => {
        if (col === undefined) return undefined;
        const c = byCol.get(col);
        const nv = getNumericCellValue(c);
        if (!nv || nv.isError || !Number.isFinite(nv.val)) return undefined;
        return {
          val: nv.isPctFmt || Math.abs(nv.val) < 1.0 ? nv.val * 100 : nv.val,
          raw: nv.val,
          isPctFmt: nv.isPctFmt,
          ref: { sheet: sheet.name, address: c!.address, label: labelText, sourceKind: "xlsx" as const },
        };
      };
      const readTierMoney = (col: number | undefined) => {
        if (col === undefined) return undefined;
        const c = byCol.get(col);
        const nv = getNumericCellValue(c);
        if (!nv || nv.isError || !Number.isFinite(nv.val)) return undefined;
        return { val: nv.val * scaleNum, ref: { sheet: sheet.name, address: c!.address, label: labelText, sourceKind: "xlsx" as const } };
      };
      const h = readTierPct(tierCols.hurdleIrrPct);
      const lps = readTierPct(tierCols.lpSplitPct);
      const gps = readTierPct(tierCols.gpSplitPct);
      // RT132-08: Unformatted 1 (100%) paired with 0 (0%) in tier LP/GP split!
      if (lps && gps && !lps.isPctFmt && !gps.isPctFmt && lps.raw >= 0 && gps.raw >= 0 && Math.abs(lps.raw + gps.raw - 1) <= 1e-4) {
        lps.val = lps.raw * 100;
        gps.val = gps.raw * 100;
      }
      const tot = readTierMoney(tierCols.tierTotalDist);
      const lpd = readTierMoney(tierCols.lpDist);
      const gpd = readTierMoney(tierCols.gpDist);
      if (h) tRow.hurdleIrrPct = h.val;
      if (lps) { tRow.lpSplitPct = lps.val; tRow.refs!.lpSplitPct = lps.ref; }
      if (gps) { tRow.gpSplitPct = gps.val; tRow.refs!.gpSplitPct = gps.ref; }
      if (tot) { tRow.tierTotalDist = tot.val; tRow.refs!.tierTotalDist = tot.ref; }
      if (lpd) { tRow.lpDist = lpd.val; tRow.refs!.lpDist = lpd.ref; }
      if (gpd) { tRow.gpDist = gpd.val; tRow.refs!.gpDist = gpd.ref; }
      if (tRow.lpDist !== undefined || tRow.gpDist !== undefined || tRow.tierTotalDist !== undefined) {
        waterfallTiers.push(tRow);
      }
      continue;
    }

    const key = classifyReWaterfallLabel(labelText);
    if (!key) continue;

    const labelCcy = detectCurrencyFromText(labelText);
    if (!sheetCurrency && labelCcy) sheetCurrency = labelCcy;

    const isPctKey = RE_PCT_KEYS.has(key);
    const isMultKey = RE_MULT_KEYS.has(key);
    const isBpsKey = RE_BPS_KEYS.has(key);
    const inlineScale = detectScaleBanner(labelText);
    const effScale = isPctKey || isMultKey || isBpsKey ? 1 : inlineScale > 1n ? Number(inlineScale) : scaleNum;

    let firstNum: { cell: XlsxCellModel; val: number; isPctFmt: boolean; isBpsText: boolean } | undefined;
    for (const c of cells) {
      if (c.col <= labelCell.col) continue;
      const nv = getNumericCellValue(c);
      if (nv && !nv.isError && Number.isFinite(nv.val)) {
        const fmtCcy = detectCurrencyFromNumFmt(c.numFmt);
        if (!sheetCurrency && fmtCcy) sheetCurrency = fmtCcy;
        firstNum = { cell: c, val: nv.val, isPctFmt: nv.isPctFmt, isBpsText: nv.isBpsText };
        break;
      }
    }
    if (!firstNum) continue;

    // RT132-13: Detect same-sheet mixed currency conflicts (e.g. USD Dev Cost + EUR NOI on same sheet)!
    const rowCcy = labelCcy || detectCurrencyFromNumFmt(firstNum.cell.numFmt);
    if (rowCcy && sheetCurrency && rowCcy !== sheetCurrency && !isPctKey && !isMultKey && !isBpsKey) {
      mixedCurrencyWarnings.push(
        `Same-sheet currency conflict on "${sheet.name}" at ${firstNum.cell.address} ("${labelText}" is ${rowCcy} vs. sheet currency ${sheetCurrency}); skipped conflicting row.`,
      );
      continue;
    }

    if (!fields[key]) {
      // RT132-12: Restrict decimal->bps heuristic strictly to (0, 0.25] so 0.45 bps doesn't jump to 4500 bps!
      let finalVal = firstNum.val * effScale;
      if (isBpsKey) {
        if (firstNum.isPctFmt) finalVal = firstNum.val * 10_000;
        else if (!firstNum.isBpsText && Math.abs(firstNum.val) <= 0.25 && firstNum.val !== 0) finalVal = firstNum.val * 10_000;
      } else if (isPctKey && firstNum.isBpsText) {
        firstNum = { ...firstNum, val: firstNum.val / 10_000, isPctFmt: true };
        finalVal = firstNum.val;
      }
      fields[key] = {
        value: finalVal,
        rawValue: firstNum.val,
        isPctFormat: firstNum.isPctFmt,
        ref: { sheet: sheet.name, address: firstNum.cell.address, label: labelText, sourceKind: "xlsx" },
        label: labelText,
        col: firstNum.cell.col,
        row: firstNum.cell.row,
        scale: effScale,
        currency: rowCcy || sheetCurrency,
      };
    }
  }

  const keys = Object.keys(fields) as Array<keyof ReFieldMap>;
  const anchorCount = keys.filter((k) => RE_ANCHOR_KEYS.has(k)).length + (waterfallTiers.length > 0 ? 2 : 0);
  const specificAnchorCount = keys.filter((k) => RE_SPECIFIC_ANCHOR_KEYS.has(k)).length + (waterfallTiers.length > 0 ? 1 : 0);

  return {
    sheetName: sheet.name,
    fields,
    waterfallTiers,
    evalErrors,
    currency: sheetCurrency,
    mixedCurrencyWarnings,
    scale: scaleNum,
    anchorCount,
    specificAnchorCount,
    fieldCount: keys.length,
  };
}

function extractReWaterfallFromPdf(pdfDoc: PdfExtractionResult): SheetExtractionResult {
  const fields: ReFieldMap = {};
  const waterfallTiers: ReWaterfallTierRow[] = [];
  const mixedCurrencyWarnings: string[] = [];
  let pdfCurrency: string | undefined;
  let lastScaleNum = 1;

  for (const table of pdfDoc.tables) {
    const pageTag = `PDF p.${table.page}`;
    let tableScale = table.bannerScale && table.bannerScale > 1n ? table.bannerScale : 1n;
    let tableCurrency: string | undefined;
    if (table.title) {
      const cc = detectCurrencyFromText(table.title);
      if (cc) tableCurrency = cc;
      if (tableScale === 1n) {
        const sc = detectScaleBanner(table.title);
        if (sc > 1n) tableScale = sc;
      }
    }
    const headerCells = table.headers ?? [];
    // RT132-09: Detect PDF waterfall tier columns (headerCells[0] is row label, cell index vi maps to headerCells[vi + 1] or headerCells[vi])!
    const pdfTierCols: Partial<Record<"hurdleIrrPct" | "lpSplitPct" | "gpSplitPct" | "tierTotalDist" | "lpDist" | "gpDist", number>> = {};
    const headerOffset = headerCells.length > 0 && !classifyTierHeaderCol(headerCells[0] ?? "") ? 1 : 0;
    for (let hi = 0; hi < headerCells.length; hi++) {
      const h = (headerCells[hi] ?? "").trim();
      if (tableScale === 1n) {
        const sc = detectScaleBanner(h);
        if (sc > 1n) tableScale = sc;
      }
      if (!tableCurrency) {
        const cc = detectCurrencyFromText(h);
        if (cc) tableCurrency = cc;
      }
      const tk = classifyTierHeaderCol(h);
      if (tk && pdfTierCols[tk] === undefined && hi >= headerOffset) {
        pdfTierCols[tk] = hi - headerOffset;
      }
    }
    const hasPdfTierTable = pdfTierCols.lpDist !== undefined && pdfTierCols.gpDist !== undefined;

    // RT132-13: Multi-table PDF currency isolation!
    if (pdfCurrency && tableCurrency && tableCurrency !== pdfCurrency) {
      mixedCurrencyWarnings.push(
        `Skipped PDF table "${table.title || pageTag}" (${tableCurrency}) to avoid mixing currencies with primary ${pdfCurrency} PDF table.`,
      );
      continue;
    }
    if (!pdfCurrency && tableCurrency) pdfCurrency = tableCurrency;
    const scaleNum = Number(tableScale);
    lastScaleNum = scaleNum;

    const parsePdfCell = (c: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number] | undefined) => {
      if (!c) return undefined;
      const raw = (c.rawText ?? "").trim();
      if (!raw || /^[—–-]+$/.test(raw)) return undefined;
      const cellCcy = detectCurrencyFromText(raw);
      const bpsM = raw.match(/^([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*bps$/i);
      const pctM = raw.match(/^([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*%$/);
      const multM = raw.match(/^([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*[x×]$/i);
      if (bpsM) {
        return { val: Number(bpsM[1]!.replace(/,/g, "")), isPctFmt: false, isBpsText: true, alreadyScaled: true, cellCcy };
      }
      if (pctM) {
        return { val: Number(pctM[1]!.replace(/,/g, "")) / 100, isPctFmt: true, isBpsText: false, alreadyScaled: true, cellCcy };
      }
      if (multM) {
        return { val: Number(multM[1]!.replace(/,/g, "")), isPctFmt: false, isBpsText: false, alreadyScaled: true, cellCcy };
      }
      if (c.parsed) {
        const n = Number(c.parsed.valueMicro) / 1_000_000;
        if (Number.isFinite(n)) {
          if (c.parsed.isBps) return { val: n, isPctFmt: false, isBpsText: true, alreadyScaled: true, cellCcy };
          const hasPct = raw.includes("%");
          return {
            val: hasPct ? n / 100 : n,
            isPctFmt: hasPct,
            isBpsText: false,
            alreadyScaled: c.appliedScale > 1n || c.parsed.scaleMultiplier > 1n,
            cellCcy,
          };
        }
      }
      const pf = parseFinancialNumber(raw, { allowYearLikeNumber: false });
      if (pf) {
        const n = Number(pf.valueMicro) / 1_000_000;
        if (Number.isFinite(n)) {
          if (pf.isBps) return { val: n, isPctFmt: false, isBpsText: true, alreadyScaled: true, cellCcy };
          const hasPct = raw.includes("%");
          return { val: hasPct ? n / 100 : n, isPctFmt: hasPct, isBpsText: false, alreadyScaled: pf.scaleMultiplier > 1n, cellCcy };
        }
      }
      return undefined;
    };

    for (let ri = 0; ri < table.rows.length; ri++) {
      const row = table.rows[ri]!;
      const label = (row.label ?? "").trim();
      if (!label) continue;

      // RT132-09: Extract multi-tier waterfall rows directly from PDF tables!
      if (hasPdfTierTable && isTierRowLabel(label)) {
        const tRow: ReWaterfallTierRow = { tierLabel: label, row: ri + 1, refs: {} };
        const readPdfTierPct = (idx: number | undefined) => {
          if (idx === undefined) return undefined;
          const p = parsePdfCell(row.cells[idx]);
          if (!p || !Number.isFinite(p.val)) return undefined;
          return {
            val: p.isPctFmt || Math.abs(p.val) < 1.0 ? p.val * 100 : p.val,
            raw: p.val,
            isPctFmt: p.isPctFmt,
            ref: { sheet: pageTag, address: `R${ri + 1}C${idx + 1}`, label, sourceKind: "pdf" as const },
          };
        };
        const readPdfTierMoney = (idx: number | undefined) => {
          if (idx === undefined) return undefined;
          const p = parsePdfCell(row.cells[idx]);
          if (!p || !Number.isFinite(p.val)) return undefined;
          return {
            val: p.alreadyScaled ? p.val : p.val * scaleNum,
            ref: { sheet: pageTag, address: `R${ri + 1}C${idx + 1}`, label, sourceKind: "pdf" as const },
          };
        };
        const h = readPdfTierPct(pdfTierCols.hurdleIrrPct);
        const lps = readPdfTierPct(pdfTierCols.lpSplitPct);
        const gps = readPdfTierPct(pdfTierCols.gpSplitPct);
        if (lps && gps && !lps.isPctFmt && !gps.isPctFmt && lps.raw >= 0 && gps.raw >= 0 && Math.abs(lps.raw + gps.raw - 1) <= 1e-4) {
          lps.val = lps.raw * 100;
          gps.val = gps.raw * 100;
        }
        const tot = readPdfTierMoney(pdfTierCols.tierTotalDist);
        const lpd = readPdfTierMoney(pdfTierCols.lpDist);
        const gpd = readPdfTierMoney(pdfTierCols.gpDist);
        if (h) tRow.hurdleIrrPct = h.val;
        if (lps) { tRow.lpSplitPct = lps.val; tRow.refs!.lpSplitPct = lps.ref; }
        if (gps) { tRow.gpSplitPct = gps.val; tRow.refs!.gpSplitPct = gps.ref; }
        if (tot) { tRow.tierTotalDist = tot.val; tRow.refs!.tierTotalDist = tot.ref; }
        if (lpd) { tRow.lpDist = lpd.val; tRow.refs!.lpDist = lpd.ref; }
        if (gpd) { tRow.gpDist = gpd.val; tRow.refs!.gpDist = gpd.ref; }
        if (tRow.lpDist !== undefined || tRow.gpDist !== undefined || tRow.tierTotalDist !== undefined) {
          waterfallTiers.push(tRow);
        }
        continue;
      }

      const key = classifyReWaterfallLabel(label);
      if (!key) continue;

      const labelCcy = detectCurrencyFromText(label);
      const isPctKey = RE_PCT_KEYS.has(key);
      const isMultKey = RE_MULT_KEYS.has(key);
      const isBpsKey = RE_BPS_KEYS.has(key);
      if (labelCcy && (tableCurrency || pdfCurrency) && labelCcy !== (tableCurrency || pdfCurrency) && !isPctKey && !isMultKey && !isBpsKey) {
        mixedCurrencyWarnings.push(`Currency conflict in ${pageTag} row "${label}" (${labelCcy} vs. ${tableCurrency || pdfCurrency}); skipped row.`);
        continue;
      }
      if (!tableCurrency && labelCcy) tableCurrency = labelCcy;
      if (!pdfCurrency && labelCcy) pdfCurrency = labelCcy;

      const inlineScale = detectScaleBanner(label);
      const effScale = isPctKey || isMultKey || isBpsKey ? 1 : inlineScale > 1n ? Number(inlineScale) : scaleNum;

      for (let vi = 0; vi < row.cells.length; vi++) {
        const parsed = parsePdfCell(row.cells[vi]);
        if (!parsed || !Number.isFinite(parsed.val)) continue;
        if (parsed.cellCcy && (tableCurrency || pdfCurrency) && parsed.cellCcy !== (tableCurrency || pdfCurrency) && !isPctKey && !isMultKey && !isBpsKey) {
          mixedCurrencyWarnings.push(`Currency conflict in ${pageTag} row "${label}" (${parsed.cellCcy} vs. ${tableCurrency || pdfCurrency}); skipped row.`);
          break;
        }
        if (!tableCurrency && parsed.cellCcy) tableCurrency = parsed.cellCcy;
        if (!pdfCurrency && tableCurrency) pdfCurrency = tableCurrency;

        let val = parsed.val;
        let isPctFmt = parsed.isPctFmt;
        if (!fields[key]) {
          const finalMult = isPctKey || isMultKey || isBpsKey || parsed.alreadyScaled ? 1 : effScale;
          let finalVal = val * finalMult;
          if (isBpsKey) {
            if (isPctFmt) finalVal = val * 10_000;
            else if (!parsed.isBpsText && Math.abs(val) <= 0.25 && val !== 0) finalVal = val * 10_000;
          } else if (isPctKey && parsed.isBpsText) {
            val = val / 10_000;
            isPctFmt = true;
            finalVal = val;
          }
          fields[key] = {
            value: finalVal,
            rawValue: val,
            isPctFormat: isPctFmt,
            ref: { sheet: pageTag, address: `R${ri + 1}C${vi + 1}`, label, sourceKind: "pdf" },
            label,
            col: vi + 1,
            row: ri + 1,
            scale: finalMult,
            currency: labelCcy || parsed.cellCcy || tableCurrency || pdfCurrency,
          };
        }
        break;
      }
    }
  }

  const keys = Object.keys(fields) as Array<keyof ReFieldMap>;
  const anchorCount = keys.filter((k) => RE_ANCHOR_KEYS.has(k)).length + (waterfallTiers.length > 0 ? 2 : 0);
  const specificAnchorCount = keys.filter((k) => RE_SPECIFIC_ANCHOR_KEYS.has(k)).length + (waterfallTiers.length > 0 ? 1 : 0);

  return {
    sheetName: pdfDoc.fileName || "PDF",
    fields,
    waterfallTiers,
    evalErrors: [],
    currency: pdfCurrency,
    mixedCurrencyWarnings,
    scale: lastScaleNum,
    anchorCount,
    specificAnchorCount,
    fieldCount: keys.length,
  };
}

export function formatReWaterfallMoney(val: number, currency = "USD"): string {
  if (!Number.isFinite(val)) return "—";
  const ccy = sanitizeIsoCurrency(currency) || "USD";
  const symMap: Record<string, string> = {
    USD: "$",
    EUR: "€",
    GBP: "£",
    JPY: "¥",
    CAD: "C$",
    AUD: "A$",
    CHF: "CHF ",
    SGD: "S$",
    HKD: "HK$",
    INR: "₹",
    KRW: "₩",
  };
  const sym = symMap[ccy] ?? `${ccy} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

export function runReWaterfallPromoteAudit(
  input: ReWaterfallAuditInput,
  opts?: ReWaterfallAuditOptions,
): ReWaterfallAuditReport {
  const evaluatedAtIso = new Date().toISOString();
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "workbook";
  const maxLtcPct =
    opts?.maxLtcPct !== undefined && Number.isFinite(opts.maxLtcPct) && opts.maxLtcPct > 0
      ? opts.maxLtcPct
      : 75.0;
  const minDevSpreadBps =
    opts?.minDevSpreadBps !== undefined && Number.isFinite(opts.minDevSpreadBps) && opts.minDevSpreadBps >= 0
      ? opts.minDevSpreadBps
      : 100.0;
  const minGpCoinvestPct =
    opts?.minGpCoinvestPct !== undefined && Number.isFinite(opts.minGpCoinvestPct) && opts.minGpCoinvestPct >= 0
      ? opts.minGpCoinvestPct
      : 5.0;
  const explicitCurrency = sanitizeIsoCurrency(opts?.currency);

  const sheetResults: SheetExtractionResult[] = [];
  if (input.xlsxModel) {
    for (const sh of input.xlsxModel.sheets) {
      if (sh.hidden) continue;
      if (/^_crossfoot_/i.test(sh.name)) continue;
      sheetResults.push(extractReWaterfallFromSheet(sh));
    }
  }
  if (input.pdfDoc && input.pdfDoc.tables.length > 0) {
    const pdfRes = extractReWaterfallFromPdf(input.pdfDoc);
    if (pdfRes.fieldCount > 0 || pdfRes.waterfallTiers.length > 0) sheetResults.push(pdfRes);
  }

  // RT132-11: Require >= 1 RE-specific anchor (eliminating generic LBO false positive on "Total Uses" + "Preferred Rate")!
  const candidates = sheetResults
    .filter((s) => s.anchorCount >= 2 && s.specificAnchorCount >= 1)
    .sort((a, b) => b.specificAnchorCount - a.specificAnchorCount || b.anchorCount - a.anchorCount || b.fieldCount - a.fieldCount);

  const warnings: string[] = [];
  if (candidates.length === 0) {
    return {
      version: CROSSFOOT_VERSION,
      evaluatedAtIso,
      sourceName,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        currency: explicitCurrency || "USD",
        reScore: 0,
        reGrade: "F",
      },
      waterfallTiers: [],
      checks: [],
      warnings: [
        "No Institutional Real Estate Development Waterfall, LP/GP Promote, Preferred Return, or Yield-on-Cost model detected.",
      ],
    };
  }

  const primarySheet = candidates[0]!;
  const primaryCcy = explicitCurrency || primarySheet.currency;
  const effectivePrimaryCcy = primaryCcy || "USD";
  const mergedFields: ReFieldMap = { ...primarySheet.fields };
  const mergedEvalErrors = [...primarySheet.evalErrors];
  warnings.push(...primarySheet.mixedCurrencyWarnings);
  let mergedTiers = [...primarySheet.waterfallTiers];

  for (let i = 1; i < candidates.length; i++) {
    const cand = candidates[i]!;
    if (cand.currency && cand.currency !== effectivePrimaryCcy) {
      warnings.push(
        `Skipped secondary sheet "${cand.sheetName}" (${cand.currency}) to avoid mixing currencies with primary sheet "${primarySheet.sheetName}" (${primaryCcy ?? "unlabeled/USD"}).`,
      );
      continue;
    }
    if (primaryCcy && primaryCcy !== "USD" && !cand.currency) {
      warnings.push(
        `Skipped unlabeled sheet "${cand.sheetName}" to avoid mixing implicit currency with primary ${primaryCcy} sheet "${primarySheet.sheetName}".`,
      );
      continue;
    }
    for (const k of Object.keys(cand.fields) as Array<keyof ReFieldMap>) {
      if (!mergedFields[k]) mergedFields[k] = cand.fields[k];
    }
    mergedEvalErrors.push(...cand.evalErrors);
    warnings.push(...cand.mixedCurrencyWarnings);
    if (mergedTiers.length === 0 && cand.waterfallTiers.length > 0) {
      mergedTiers = [...cand.waterfallTiers];
    }
  }

  const currency = explicitCurrency || primarySheet.currency || "USD";
  const checks: ReWaterfallAuditCheck[] = [];
  let seq = 1;
  const pushCheck = (c: Omit<ReWaterfallAuditCheck, "id" | "severity" | "currency">) => {
    const id = `REW-${String(seq++).padStart(2, "0")}`;
    const severity = c.status === "FAIL" ? "RED" : c.status === "WARNING" ? "AMBER" : "GREEN";
    checks.push({ ...c, id, severity, currency });
  };

  const explicitMat = opts?.materiality;
  const maxMoneyMag = Math.max(
    1,
    ...[
      mergedFields.totalDevCost?.value,
      mergedFields.totalEquity?.value,
      mergedFields.grossExitValue?.value,
      mergedFields.netDistributableProceeds?.value,
    ]
      .filter((v): v is number => v !== undefined && Number.isFinite(v))
      .map(Math.abs),
  );
  const moneyTol =
    explicitMat !== undefined && Number.isFinite(explicitMat) && explicitMat >= 0
      ? explicitMat === 0
        ? 1e-4
        : explicitMat
      : Math.max(100, maxMoneyMag * 0.0005);
  const pctTol = explicitMat === 0 ? 1e-4 : 0.05;
  const multTol = explicitMat === 0 ? 1e-4 : 0.01;
  const bpsTol = explicitMat === 0 ? 1e-3 : 2.0;

  // ── 0. Fail-Closed Formula Error Gate (RT132-21: warn when > 10 errors are truncated!) ──
  if (mergedEvalErrors.length > 0) {
    for (const err of mergedEvalErrors.slice(0, 10)) {
      pushCheck({
        kind: "RE_EVAL_ERROR",
        sheetName: err.ref.sheet,
        category: "Formula Integrity",
        title: `Formula Error (${err.errCode}) at ${err.ref.sheet}!${err.ref.address}`,
        unit: "MONEY",
        status: "FAIL",
        detail: `Cell ${err.ref.sheet}!${err.ref.address}${err.label ? ` ("${err.label}")` : ""} evaluated to ${err.errCode}. JV waterfall cannot be certified with live formula errors.`,
        refs: [err.ref],
      });
    }
    if (mergedEvalErrors.length > 10) {
      warnings.push(`Additional ${mergedEvalErrors.length - 10} formula error(s) detected on waterfall sheets beyond the first 10 reported.`);
    }
  }

  // Extract normalized metrics
  const landCost = mergedFields.landCost?.value;
  const hardCosts = mergedFields.hardCosts?.value;
  const softCosts = mergedFields.softCosts?.value;
  const contingencyCost = mergedFields.contingencyCost?.value;
  const totalDevCost = mergedFields.totalDevCost?.value;
  const seniorDebt = mergedFields.seniorDebt?.value;
  const mezzDebt = mergedFields.mezzDebt?.value;
  const totalDebt = mergedFields.totalDebt?.value;
  const ltcPct = normalizePctItem(mergedFields.ltcPct);
  const lpEquity = mergedFields.lpEquity?.value;
  const gpEquity = mergedFields.gpEquity?.value;
  const totalEquity = mergedFields.totalEquity?.value;
  // RT132-08: Unformatted 1 (100%) paired with 0 (0%) on LP/GP ownership share!
  let lpSharePct = normalizePctItem(mergedFields.lpSharePct);
  let gpSharePct = normalizePctItem(mergedFields.gpSharePct);
  if (
    mergedFields.lpSharePct &&
    mergedFields.gpSharePct &&
    !mergedFields.lpSharePct.isPctFormat &&
    !mergedFields.gpSharePct.isPctFormat &&
    mergedFields.lpSharePct.rawValue >= 0 &&
    mergedFields.gpSharePct.rawValue >= 0 &&
    Math.abs(mergedFields.lpSharePct.rawValue + mergedFields.gpSharePct.rawValue - 1) <= 1e-4
  ) {
    lpSharePct = mergedFields.lpSharePct.rawValue * 100;
    gpSharePct = mergedFields.gpSharePct.rawValue * 100;
  }

  const stabilizedNoi = mergedFields.stabilizedNoi?.value;
  const yieldOnCostPct = normalizePctItem(mergedFields.yieldOnCostPct);
  const exitCapRatePct = normalizePctItem(mergedFields.exitCapRatePct);
  const devSpreadBps = mergedFields.devSpreadBps?.value;
  const grossExitValue = mergedFields.grossExitValue?.value;
  const sellingCosts = mergedFields.sellingCosts?.value;
  const debtPayoff = mergedFields.debtPayoff?.value;
  const interimCashFlow = mergedFields.interimCashFlow?.value;
  const netDistributableProceeds = mergedFields.netDistributableProceeds?.value;
  const projectProfit = mergedFields.projectProfit?.value;
  const projectEm = mergedFields.projectEm?.value;
  const projectIrrPct = normalizePctItem(mergedFields.projectIrrPct);

  const prefReturnPct = normalizePctItem(mergedFields.prefReturnPct);
  const accruedPrefRequired = mergedFields.accruedPrefRequired?.value;
  const gpCatchUpPaid = mergedFields.gpCatchUpPaid?.value;
  const totalLpDist = mergedFields.totalLpDist?.value;
  const totalGpDist = mergedFields.totalGpDist?.value;
  const lpEm = mergedFields.lpEm?.value;
  const gpEm = mergedFields.gpEm?.value;
  const lpIrrPct = normalizePctItem(mergedFields.lpIrrPct);
  const gpIrrPct = normalizePctItem(mergedFields.gpIrrPct);
  const gpPromoteDollars = mergedFields.gpPromoteDollars?.value;
  const gpEffectiveProfitSharePct = normalizePctItem(mergedFields.gpEffectiveProfitSharePct);
  const gpClawbackLiability = mergedFields.gpClawbackLiability?.value;

  let hasSevereWaterfallBreach = false;

  // RT132-05: Non-negativity domain guards on direct capital stack, partner distributions & GP Catch-Up!
  if (totalDevCost !== undefined && mergedFields.totalDevCost && totalDevCost <= 0) {
    pushCheck({
      kind: "RE_CAPITAL_STACK",
      sheetName: mergedFields.totalDevCost.ref.sheet,
      category: "Development Capital Stack",
      title: "Total Development Cost Domain Guard (> 0)",
      expectedValue: 0,
      actualValue: totalDevCost,
      variance: totalDevCost,
      unit: "MONEY",
      status: "FAIL",
      detail: `Total Development Cost (${formatReWaterfallMoney(totalDevCost, currency)}) must be strictly positive.`,
      refs: [mergedFields.totalDevCost.ref],
    });
  }
  if (totalDebt !== undefined && mergedFields.totalDebt && totalDebt < -moneyTol) {
    pushCheck({
      kind: "RE_CAPITAL_STACK",
      sheetName: mergedFields.totalDebt.ref.sheet,
      category: "Development Capital Stack",
      title: "Total Construction Debt Domain Guard (>= 0)",
      expectedValue: 0,
      actualValue: totalDebt,
      variance: totalDebt,
      unit: "MONEY",
      status: "FAIL",
      detail: `Total Construction Debt (${formatReWaterfallMoney(totalDebt, currency)}) cannot be negative.`,
      refs: [mergedFields.totalDebt.ref],
    });
  }
  if (totalEquity !== undefined && mergedFields.totalEquity && totalEquity <= 0) {
    pushCheck({
      kind: "RE_CAPITAL_STACK",
      sheetName: mergedFields.totalEquity.ref.sheet,
      category: "Development Capital Stack",
      title: "Total JV Equity Domain Guard (> 0)",
      expectedValue: 0,
      actualValue: totalEquity,
      variance: totalEquity,
      unit: "MONEY",
      status: "FAIL",
      detail: `Total JV Equity (${formatReWaterfallMoney(totalEquity, currency)}) must be strictly positive.`,
      refs: [mergedFields.totalEquity.ref],
    });
  }
  if (totalLpDist !== undefined && mergedFields.totalLpDist && totalLpDist < -moneyTol) {
    hasSevereWaterfallBreach = true;
    pushCheck({
      kind: "RE_WATERFALL_PROMOTE",
      sheetName: mergedFields.totalLpDist.ref.sheet,
      category: "Partner Returns & Promote",
      title: "Total LP Distributions Domain Guard (>= 0)",
      expectedValue: 0,
      actualValue: totalLpDist,
      variance: totalLpDist,
      unit: "MONEY",
      status: "FAIL",
      detail: `Total LP Distributions (${formatReWaterfallMoney(totalLpDist, currency)}) cannot be negative.`,
      refs: [mergedFields.totalLpDist.ref],
    });
  }
  if (totalGpDist !== undefined && mergedFields.totalGpDist && totalGpDist < -moneyTol) {
    hasSevereWaterfallBreach = true;
    pushCheck({
      kind: "RE_WATERFALL_PROMOTE",
      sheetName: mergedFields.totalGpDist.ref.sheet,
      category: "Partner Returns & Promote",
      title: "Total GP Distributions Domain Guard (>= 0)",
      expectedValue: 0,
      actualValue: totalGpDist,
      variance: totalGpDist,
      unit: "MONEY",
      status: "FAIL",
      detail: `Total GP Distributions (${formatReWaterfallMoney(totalGpDist, currency)}) cannot be negative.`,
      refs: [mergedFields.totalGpDist.ref],
    });
  }

  // ── 1. Capital Stack & Co-Invest Checks ──
  const devCostParts = [
    mergedFields.landCost,
    mergedFields.hardCosts,
    mergedFields.softCosts,
    mergedFields.contingencyCost,
  ].filter((x): x is ExtractedItem => x !== undefined);

  if (devCostParts.length >= 2 && totalDevCost !== undefined && mergedFields.totalDevCost) {
    const sumCost = devCostParts.reduce((s, c) => s + c.value, 0);
    const hasNeg = devCostParts.some((c) => c.value < -moneyTol);
    const variance = totalDevCost - sumCost;
    const pass = !hasNeg && Math.abs(variance) <= moneyTol;
    pushCheck({
      kind: "RE_CAPITAL_STACK",
      sheetName: mergedFields.totalDevCost.ref.sheet,
      category: "Development Capital Stack",
      title: "Total Development Cost = Land + Hard + Soft + Contingency",
      expectedValue: sumCost,
      actualValue: totalDevCost,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: hasNeg
        ? "Development cost components contain negative balances."
        : pass
          ? `Granular development costs (${devCostParts.length} lines) foot to Total Dev Cost ${formatReWaterfallMoney(totalDevCost, currency)}.`
          : `Development cost components sum to ${formatReWaterfallMoney(sumCost, currency)} vs. reported ${formatReWaterfallMoney(totalDevCost, currency)} (var ${formatReWaterfallMoney(variance, currency)}).`,
      refs: [...devCostParts.map((c) => c.ref), mergedFields.totalDevCost.ref],
    });
  }

  const effDebt =
    totalDebt !== undefined
      ? totalDebt
      : seniorDebt !== undefined || mezzDebt !== undefined
        ? (seniorDebt ?? 0) + (mezzDebt ?? 0)
        : undefined;

  if (seniorDebt !== undefined && mezzDebt !== undefined && totalDebt !== undefined && mergedFields.totalDebt) {
    const expDebt = seniorDebt + mezzDebt;
    const variance = totalDebt - expDebt;
    const pass = seniorDebt >= -moneyTol && mezzDebt >= -moneyTol && Math.abs(variance) <= moneyTol;
    pushCheck({
      kind: "RE_CAPITAL_STACK",
      sheetName: mergedFields.totalDebt.ref.sheet,
      category: "Development Capital Stack",
      title: "Total Debt = Senior Construction Debt + Mezzanine Debt",
      expectedValue: expDebt,
      actualValue: totalDebt,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Senior (${formatReWaterfallMoney(seniorDebt, currency)}) + Mezz (${formatReWaterfallMoney(mezzDebt, currency)}) = Total Debt ${formatReWaterfallMoney(totalDebt, currency)}.`
        : `Expected Total Debt ${formatReWaterfallMoney(expDebt, currency)} vs. reported ${formatReWaterfallMoney(totalDebt, currency)} (var ${formatReWaterfallMoney(variance, currency)}).`,
      refs: [mergedFields.seniorDebt!.ref, mergedFields.mezzDebt!.ref, mergedFields.totalDebt.ref],
    });
  }

  if (lpEquity !== undefined && gpEquity !== undefined && totalEquity !== undefined && mergedFields.totalEquity) {
    const expEq = lpEquity + gpEquity;
    const variance = totalEquity - expEq;
    const pass = lpEquity >= -moneyTol && gpEquity >= -moneyTol && Math.abs(variance) <= moneyTol;
    pushCheck({
      kind: "RE_CAPITAL_STACK",
      sheetName: mergedFields.totalEquity.ref.sheet,
      category: "Development Capital Stack",
      title: "Total JV Equity = LP Capital Contribution + GP Co-Invest",
      expectedValue: expEq,
      actualValue: totalEquity,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `LP (${formatReWaterfallMoney(lpEquity, currency)}) + GP Co-Invest (${formatReWaterfallMoney(gpEquity, currency)}) = Total Equity ${formatReWaterfallMoney(totalEquity, currency)}.`
        : `Expected Total Equity ${formatReWaterfallMoney(expEq, currency)} vs. reported ${formatReWaterfallMoney(totalEquity, currency)} (var ${formatReWaterfallMoney(variance, currency)}).`,
      refs: [mergedFields.lpEquity!.ref, mergedFields.gpEquity!.ref, mergedFields.totalEquity.ref],
    });
  }

  const effEquity =
    totalEquity !== undefined
      ? totalEquity
      : lpEquity !== undefined && gpEquity !== undefined
        ? lpEquity + gpEquity
        : undefined;

  if (totalDevCost !== undefined && effDebt !== undefined && effEquity !== undefined && mergedFields.totalDevCost) {
    const sumSources = effDebt + effEquity;
    const variance = sumSources - totalDevCost;
    const pass = Math.abs(variance) <= moneyTol;
    const refs: ReWaterfallCellRef[] = [mergedFields.totalDevCost.ref];
    if (mergedFields.totalDebt) refs.push(mergedFields.totalDebt.ref);
    else if (mergedFields.seniorDebt) refs.push(mergedFields.seniorDebt.ref);
    if (mergedFields.totalEquity) refs.push(mergedFields.totalEquity.ref);
    pushCheck({
      kind: "RE_CAPITAL_STACK",
      sheetName: mergedFields.totalDevCost.ref.sheet,
      category: "Development Capital Stack",
      title: "Sources = Uses (Total Debt + Total Equity = Total Dev Cost)",
      expectedValue: totalDevCost,
      actualValue: sumSources,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Debt (${formatReWaterfallMoney(effDebt, currency)}) + Equity (${formatReWaterfallMoney(effEquity, currency)}) = Total Dev Cost ${formatReWaterfallMoney(totalDevCost, currency)}.`
        : `Sources (${formatReWaterfallMoney(sumSources, currency)}) do not balance Total Dev Cost (${formatReWaterfallMoney(totalDevCost, currency)}, var ${formatReWaterfallMoney(variance, currency)}).`,
      refs,
    });
  }

  if (totalDevCost !== undefined && totalDevCost > 0 && effDebt !== undefined) {
    const expLtc = (effDebt / totalDevCost) * 100;
    if (ltcPct !== undefined && mergedFields.ltcPct) {
      const variance = ltcPct - expLtc;
      const pass = Math.abs(variance) <= pctTol;
      pushCheck({
        kind: "RE_CAPITAL_STACK",
        sheetName: mergedFields.ltcPct.ref.sheet,
        category: "Development Capital Stack",
        title: "Loan-to-Cost (LTC %) = Total Debt / Total Development Cost",
        expectedValue: expLtc,
        actualValue: ltcPct,
        variance,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `LTC reconciles at ${ltcPct.toFixed(2)}% (${formatReWaterfallMoney(effDebt, currency)} / ${formatReWaterfallMoney(totalDevCost, currency)}).`
          : `Expected LTC ${expLtc.toFixed(2)}% vs. reported ${ltcPct.toFixed(2)}% (var ${variance.toFixed(2)} pp).`,
        refs: [
          ...(mergedFields.totalDebt ? [mergedFields.totalDebt.ref] : []),
          mergedFields.totalDevCost!.ref,
          mergedFields.ltcPct.ref,
        ],
      });
    }
    const effLtc = ltcPct ?? expLtc;
    if (effLtc > maxLtcPct) {
      pushCheck({
        kind: "RE_CAPITAL_STACK",
        sheetName: mergedFields.ltcPct?.ref.sheet ?? primarySheet.sheetName,
        category: "Development Capital Stack",
        title: `Elevated Construction Leverage (LTC > ${maxLtcPct.toFixed(1)}% Benchmark)`,
        expectedValue: maxLtcPct,
        actualValue: effLtc,
        variance: effLtc - maxLtcPct,
        unit: "PCT",
        status: "WARNING",
        detail: `Loan-to-Cost of ${effLtc.toFixed(2)}% exceeds ${maxLtcPct.toFixed(1)}% institutional construction debt threshold.`,
        refs: mergedFields.ltcPct ? [mergedFields.ltcPct.ref] : [],
      });
    }
  }

  // LP / GP Ownership Share Reconciliation & Skin-in-the-Game Watch
  const computedLpShare = effEquity !== undefined && effEquity > 0 && lpEquity !== undefined ? (lpEquity / effEquity) * 100 : undefined;
  const computedGpShare = effEquity !== undefined && effEquity > 0 && gpEquity !== undefined ? (gpEquity / effEquity) * 100 : undefined;
  if (lpSharePct !== undefined && gpSharePct !== undefined && mergedFields.lpSharePct && mergedFields.gpSharePct) {
    const sumPct = lpSharePct + gpSharePct;
    const variance = sumPct - 100;
    const pass = Math.abs(variance) <= pctTol && lpSharePct >= 0 && gpSharePct >= 0;
    pushCheck({
      kind: "RE_CAPITAL_STACK",
      sheetName: mergedFields.lpSharePct.ref.sheet,
      category: "Development Capital Stack",
      title: "LP Share (%) + GP Co-Invest Share (%) = 100.0%",
      expectedValue: 100,
      actualValue: sumPct,
      variance,
      unit: "PCT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Partner equity shares sum to 100.00% (LP ${lpSharePct.toFixed(2)}% + GP ${gpSharePct.toFixed(2)}%).`
        : `LP (${lpSharePct.toFixed(2)}%) + GP (${gpSharePct.toFixed(2)}%) = ${sumPct.toFixed(2)}% (expected 100.00%).`,
      refs: [mergedFields.lpSharePct.ref, mergedFields.gpSharePct.ref],
    });
  }
  if (computedGpShare !== undefined && gpSharePct !== undefined && mergedFields.gpSharePct) {
    const variance = gpSharePct - computedGpShare;
    const pass = Math.abs(variance) <= pctTol;
    pushCheck({
      kind: "RE_CAPITAL_STACK",
      sheetName: mergedFields.gpSharePct.ref.sheet,
      category: "Development Capital Stack",
      title: "GP Co-Invest Share (%) = GP Equity / Total Equity",
      expectedValue: computedGpShare,
      actualValue: gpSharePct,
      variance,
      unit: "PCT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `GP Co-Invest Share reconciles at ${gpSharePct.toFixed(2)}%.`
        : `Expected GP Co-Invest Share ${computedGpShare.toFixed(2)}% vs. reported ${gpSharePct.toFixed(2)}% (var ${variance.toFixed(2)} pp).`,
      refs: [mergedFields.gpEquity!.ref, ...(mergedFields.totalEquity ? [mergedFields.totalEquity.ref] : []), mergedFields.gpSharePct.ref],
    });
  }
  const effGpSharePct = gpSharePct ?? computedGpShare;
  if (effGpSharePct !== undefined && effGpSharePct < minGpCoinvestPct) {
    pushCheck({
      kind: "RE_CAPITAL_STACK",
      sheetName: mergedFields.gpSharePct?.ref.sheet ?? mergedFields.gpEquity?.ref.sheet ?? primarySheet.sheetName,
      category: "Development Capital Stack",
      title: `Low GP Co-Invest Alignment (< ${minGpCoinvestPct.toFixed(1)}% Skin-in-the-Game)`,
      expectedValue: minGpCoinvestPct,
      actualValue: effGpSharePct,
      variance: effGpSharePct - minGpCoinvestPct,
      unit: "PCT",
      status: "WARNING",
      detail: `GP Co-Invest of ${effGpSharePct.toFixed(2)}% is below the ${minGpCoinvestPct.toFixed(1)}% institutional alignment benchmark.`,
      refs: mergedFields.gpSharePct ? [mergedFields.gpSharePct.ref] : mergedFields.gpEquity ? [mergedFields.gpEquity.ref] : [],
    });
  }

  // ── 2. Development Yield, Exit Valuation & Net Proceeds ──
  const computedYoc = stabilizedNoi !== undefined && totalDevCost !== undefined && totalDevCost > 0 ? (stabilizedNoi / totalDevCost) * 100 : undefined;
  if (computedYoc !== undefined && yieldOnCostPct !== undefined && mergedFields.yieldOnCostPct) {
    const variance = yieldOnCostPct - computedYoc;
    const pass = Math.abs(variance) <= pctTol;
    pushCheck({
      kind: "RE_DEV_YIELD_EXIT",
      sheetName: mergedFields.yieldOnCostPct.ref.sheet,
      category: "Development Yield & Exit",
      title: "Yield on Cost (%) = Stabilized NOI / Total Development Cost",
      expectedValue: computedYoc,
      actualValue: yieldOnCostPct,
      variance,
      unit: "PCT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Development Yield on Cost reconciles at ${yieldOnCostPct.toFixed(2)}% (${formatReWaterfallMoney(stabilizedNoi!, currency)} / ${formatReWaterfallMoney(totalDevCost!, currency)}).`
        : `Expected Yield on Cost ${computedYoc.toFixed(2)}% vs. reported ${yieldOnCostPct.toFixed(2)}% (var ${variance.toFixed(2)} pp).`,
      refs: [mergedFields.stabilizedNoi!.ref, mergedFields.totalDevCost!.ref, mergedFields.yieldOnCostPct.ref],
    });
  }

  if (exitCapRatePct !== undefined && mergedFields.exitCapRatePct && (exitCapRatePct <= 0 || exitCapRatePct > 25)) {
    pushCheck({
      kind: "RE_DEV_YIELD_EXIT",
      sheetName: mergedFields.exitCapRatePct.ref.sheet,
      category: "Development Yield & Exit",
      title: "Exit Cap Rate Domain Guard (0% < Cap Rate <= 25%)",
      expectedValue: 5.5,
      actualValue: exitCapRatePct,
      variance: exitCapRatePct - 5.5,
      unit: "PCT",
      status: "FAIL",
      detail: `Exit Cap Rate (${exitCapRatePct.toFixed(2)}%) is outside valid institutional real estate bounds.`,
      refs: [mergedFields.exitCapRatePct.ref],
    });
  }

  if (stabilizedNoi !== undefined && exitCapRatePct !== undefined && exitCapRatePct > 0 && grossExitValue !== undefined && mergedFields.grossExitValue) {
    const expGrossVal = stabilizedNoi / (exitCapRatePct / 100);
    const variance = grossExitValue - expGrossVal;
    const pass = Math.abs(variance) <= moneyTol;
    pushCheck({
      kind: "RE_DEV_YIELD_EXIT",
      sheetName: mergedFields.grossExitValue.ref.sheet,
      category: "Development Yield & Exit",
      title: "Gross Exit Valuation = Stabilized NOI / Exit Cap Rate",
      expectedValue: expGrossVal,
      actualValue: grossExitValue,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Gross Exit Value reconciles at ${formatReWaterfallMoney(grossExitValue, currency)} (${formatReWaterfallMoney(stabilizedNoi, currency)} / ${exitCapRatePct.toFixed(2)}%).`
        : `Expected Gross Exit Value ${formatReWaterfallMoney(expGrossVal, currency)} vs. reported ${formatReWaterfallMoney(grossExitValue, currency)} (var ${formatReWaterfallMoney(variance, currency)}).`,
      refs: [mergedFields.stabilizedNoi!.ref, mergedFields.exitCapRatePct!.ref, mergedFields.grossExitValue.ref],
    });
  }

  const effYoc = yieldOnCostPct ?? computedYoc;
  // RT132-12: Only compute Dev Spread when exitCapRatePct is within valid domain (0, 25]!
  if (effYoc !== undefined && exitCapRatePct !== undefined && exitCapRatePct > 0 && exitCapRatePct <= 25) {
    const expSpreadBps = (effYoc - exitCapRatePct) * 100;
    if (devSpreadBps !== undefined && mergedFields.devSpreadBps) {
      const variance = devSpreadBps - expSpreadBps;
      const pass = Math.abs(variance) <= bpsTol;
      pushCheck({
        kind: "RE_DEV_YIELD_EXIT",
        sheetName: mergedFields.devSpreadBps.ref.sheet,
        category: "Development Yield & Exit",
        title: "Development Spread (bps) = (Yield on Cost − Exit Cap Rate) × 100",
        expectedValue: expSpreadBps,
        actualValue: devSpreadBps,
        variance,
        unit: "BPS",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Development Spread reconciles at ${devSpreadBps.toFixed(0)} bps (${effYoc.toFixed(2)}% YoC − ${exitCapRatePct.toFixed(2)}% Cap Rate).`
          : `Expected Development Spread ${expSpreadBps.toFixed(0)} bps vs. reported ${devSpreadBps.toFixed(0)} bps.`,
        refs: [
          ...(mergedFields.yieldOnCostPct ? [mergedFields.yieldOnCostPct.ref] : []),
          mergedFields.exitCapRatePct!.ref,
          mergedFields.devSpreadBps.ref,
        ],
      });
    }
    const effSpread = devSpreadBps ?? expSpreadBps;
    if (effSpread < minDevSpreadBps) {
      pushCheck({
        kind: "RE_DEV_YIELD_EXIT",
        sheetName: mergedFields.devSpreadBps?.ref.sheet ?? mergedFields.exitCapRatePct?.ref.sheet ?? primarySheet.sheetName,
        category: "Development Yield & Exit",
        title: `Thin Development Spread (< ${minDevSpreadBps.toFixed(0)} bps Institutional Hurdle)`,
        expectedValue: minDevSpreadBps,
        actualValue: effSpread,
        variance: effSpread - minDevSpreadBps,
        unit: "BPS",
        status: "WARNING",
        detail: `Development Spread of ${effSpread.toFixed(0)} bps is below the ${minDevSpreadBps.toFixed(0)} bps margin of safety over exit cap rate.`,
        refs: mergedFields.devSpreadBps ? [mergedFields.devSpreadBps.ref] : [],
      });
    }
  }

  // Net Distributable Proceeds Bridge
  const payoffVal = debtPayoff !== undefined ? Math.abs(debtPayoff) : effDebt !== undefined ? Math.abs(effDebt) : undefined;
  const sellVal = sellingCosts !== undefined ? Math.abs(sellingCosts) : 0;
  const interimVal = interimCashFlow ?? 0;
  if (grossExitValue !== undefined && payoffVal !== undefined && netDistributableProceeds !== undefined && mergedFields.netDistributableProceeds) {
    const expNet = grossExitValue - sellVal - payoffVal + interimVal;
    const variance = netDistributableProceeds - expNet;
    const pass = Math.abs(variance) <= moneyTol;
    const refs: ReWaterfallCellRef[] = [mergedFields.grossExitValue!.ref];
    if (mergedFields.sellingCosts) refs.push(mergedFields.sellingCosts.ref);
    if (mergedFields.debtPayoff) refs.push(mergedFields.debtPayoff.ref);
    else if (mergedFields.totalDebt) refs.push(mergedFields.totalDebt.ref);
    if (mergedFields.interimCashFlow) refs.push(mergedFields.interimCashFlow.ref);
    refs.push(mergedFields.netDistributableProceeds.ref);
    pushCheck({
      kind: "RE_DEV_YIELD_EXIT",
      sheetName: mergedFields.netDistributableProceeds.ref.sheet,
      category: "Development Yield & Exit",
      title: "Net Distributable Proceeds = Gross Exit − Selling Costs − Debt Payoff" + (interimCashFlow !== undefined ? " + Interim CF" : ""),
      expectedValue: expNet,
      actualValue: netDistributableProceeds,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Net Distributable Proceeds reconcile at ${formatReWaterfallMoney(netDistributableProceeds, currency)}.`
        : `Expected Net Distributable Proceeds ${formatReWaterfallMoney(expNet, currency)} vs. reported ${formatReWaterfallMoney(netDistributableProceeds, currency)} (var ${formatReWaterfallMoney(variance, currency)}).`,
      refs,
    });
  }

  if (netDistributableProceeds !== undefined && effEquity !== undefined && projectProfit !== undefined && mergedFields.projectProfit) {
    const expProf = netDistributableProceeds - effEquity;
    const variance = projectProfit - expProf;
    const pass = Math.abs(variance) <= moneyTol;
    pushCheck({
      kind: "RE_DEV_YIELD_EXIT",
      sheetName: mergedFields.projectProfit.ref.sheet,
      category: "Development Yield & Exit",
      title: "Project Net Profit = Net Distributable Proceeds − Total Equity",
      expectedValue: expProf,
      actualValue: projectProfit,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Project Net Profit reconciles at ${formatReWaterfallMoney(projectProfit, currency)}.`
        : `Expected Project Net Profit ${formatReWaterfallMoney(expProf, currency)} vs. reported ${formatReWaterfallMoney(projectProfit, currency)} (var ${formatReWaterfallMoney(variance, currency)}).`,
      refs: [mergedFields.netDistributableProceeds!.ref, ...(mergedFields.totalEquity ? [mergedFields.totalEquity.ref] : []), mergedFields.projectProfit.ref],
    });
  }

  if (netDistributableProceeds !== undefined && effEquity !== undefined && effEquity > 0 && projectEm !== undefined && mergedFields.projectEm) {
    const expEm = netDistributableProceeds / effEquity;
    const variance = projectEm - expEm;
    const pass = Math.abs(variance) <= multTol;
    pushCheck({
      kind: "RE_DEV_YIELD_EXIT",
      sheetName: mergedFields.projectEm.ref.sheet,
      category: "Development Yield & Exit",
      title: "Project Equity Multiple (EM) = Net Proceeds / Total Equity",
      expectedValue: expEm,
      actualValue: projectEm,
      variance,
      unit: "MULT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Project Equity Multiple reconciles at ${projectEm.toFixed(2)}×.`
        : `Expected Project EM ${expEm.toFixed(2)}× vs. reported ${projectEm.toFixed(2)}×.`,
      refs: [mergedFields.netDistributableProceeds!.ref, ...(mergedFields.totalEquity ? [mergedFields.totalEquity.ref] : []), mergedFields.projectEm.ref],
    });
  }

  // ── 3. LP/GP Waterfall, Tier Footing, Split Ratio Enforcement, Promote & Clawback Checks ──
  if (mergedTiers.length > 0) {
    let tierSumTotal = 0;
    let tierSumLp = 0;
    let tierSumGp = 0;
    let hasAllTierTotals = true;
    let hasAllLp = true;
    let hasAllGp = true;
    const tierTotalRefs: ReWaterfallCellRef[] = [];
    const tierLpRefs: ReWaterfallCellRef[] = [];
    const tierGpRefs: ReWaterfallCellRef[] = [];

    for (const t of mergedTiers) {
      // RT132-05: Reject negative tier distributions!
      if ((t.lpDist !== undefined && t.lpDist < -moneyTol) || (t.gpDist !== undefined && t.gpDist < -moneyTol) || (t.tierTotalDist !== undefined && t.tierTotalDist < -moneyTol)) {
        hasSevereWaterfallBreach = true;
        pushCheck({
          kind: "RE_WATERFALL_PROMOTE",
          sheetName: t.refs?.tierTotalDist?.sheet ?? t.refs?.lpDist?.sheet ?? primarySheet.sheetName,
          category: "Waterfall Tier Splits",
          title: `${t.tierLabel}: Non-Negative Tier Distribution Guard`,
          expectedValue: 0,
          actualValue: Math.min(t.lpDist ?? 0, t.gpDist ?? 0, t.tierTotalDist ?? 0),
          variance: Math.min(t.lpDist ?? 0, t.gpDist ?? 0, t.tierTotalDist ?? 0),
          unit: "MONEY",
          status: "FAIL",
          detail: `${t.tierLabel} contains a negative partner or total distribution amount.`,
          refs: [t.refs?.tierTotalDist, t.refs?.lpDist, t.refs?.gpDist].filter((x): x is ReWaterfallCellRef => x !== undefined),
        });
      }

      if (t.lpSplitPct !== undefined && t.gpSplitPct !== undefined) {
        const splitSum = t.lpSplitPct + t.gpSplitPct;
        const pass = Math.abs(splitSum - 100) <= pctTol && t.lpSplitPct >= 0 && t.gpSplitPct >= 0;
        pushCheck({
          kind: "RE_WATERFALL_PROMOTE",
          sheetName: t.refs?.lpSplitPct?.sheet ?? primarySheet.sheetName,
          category: "Waterfall Tier Splits",
          title: `${t.tierLabel}: LP Split (%) + GP Split (%) = 100.0%`,
          expectedValue: 100,
          actualValue: splitSum,
          variance: splitSum - 100,
          unit: "PCT",
          status: pass ? "PASS" : "FAIL",
          detail: pass
            ? `${t.tierLabel} split sums to 100.0% (LP ${t.lpSplitPct.toFixed(1)}% / GP ${t.gpSplitPct.toFixed(1)}%).`
            : `${t.tierLabel} split sums to ${splitSum.toFixed(1)}% (LP ${t.lpSplitPct.toFixed(1)}% + GP ${t.gpSplitPct.toFixed(1)}% != 100%).`,
          refs: [t.refs?.lpSplitPct, t.refs?.gpSplitPct].filter((x): x is ReWaterfallCellRef => x !== undefined),
        });
      }

      const effTierTotal =
        t.tierTotalDist !== undefined
          ? t.tierTotalDist
          : t.lpDist !== undefined && t.gpDist !== undefined
            ? t.lpDist + t.gpDist
            : undefined;

      if (t.lpDist !== undefined && t.gpDist !== undefined && t.tierTotalDist !== undefined) {
        const sumPartners = t.lpDist + t.gpDist;
        const variance = t.tierTotalDist - sumPartners;
        const pass = Math.abs(variance) <= moneyTol;
        if (!pass) hasSevereWaterfallBreach = true;
        pushCheck({
          kind: "RE_WATERFALL_PROMOTE",
          sheetName: t.refs?.tierTotalDist?.sheet ?? primarySheet.sheetName,
          category: "Waterfall Tier Splits",
          title: `${t.tierLabel}: LP Dist + GP Dist = Tier Total Distribution`,
          expectedValue: sumPartners,
          actualValue: t.tierTotalDist,
          variance,
          unit: "MONEY",
          status: pass ? "PASS" : "FAIL",
          detail: pass
            ? `${t.tierLabel} reconciles: LP (${formatReWaterfallMoney(t.lpDist, currency)}) + GP (${formatReWaterfallMoney(t.gpDist, currency)}) = ${formatReWaterfallMoney(t.tierTotalDist, currency)}.`
            : `${t.tierLabel} break: LP + GP = ${formatReWaterfallMoney(sumPartners, currency)} vs. Tier Total ${formatReWaterfallMoney(t.tierTotalDist, currency)} (var ${formatReWaterfallMoney(variance, currency)}).`,
          refs: [t.refs?.lpDist, t.refs?.gpDist, t.refs?.tierTotalDist].filter((x): x is ReWaterfallCellRef => x !== undefined),
        });
      }

      // RT132-03: Enforce declared LP/GP split % against actual LP/GP dollar distributions!
      if (
        effTierTotal !== undefined &&
        effTierTotal > moneyTol &&
        t.lpSplitPct !== undefined &&
        t.gpSplitPct !== undefined &&
        t.lpDist !== undefined &&
        t.gpDist !== undefined &&
        Math.abs(t.lpSplitPct + t.gpSplitPct - 100) <= pctTol
      ) {
        const expLp = effTierTotal * (t.lpSplitPct / 100);
        const expGp = effTierTotal * (t.gpSplitPct / 100);
        const varLp = t.lpDist - expLp;
        const varGp = t.gpDist - expGp;
        const pass = Math.abs(varLp) <= moneyTol && Math.abs(varGp) <= moneyTol;
        if (!pass) hasSevereWaterfallBreach = true;
        pushCheck({
          kind: "RE_WATERFALL_PROMOTE",
          sheetName: t.refs?.lpDist?.sheet ?? t.refs?.gpDist?.sheet ?? primarySheet.sheetName,
          category: "Waterfall Tier Splits",
          title: `${t.tierLabel}: Partner Distributions Match Declared ${t.lpSplitPct.toFixed(0)}/${t.gpSplitPct.toFixed(0)} Split`,
          expectedValue: expGp,
          actualValue: t.gpDist,
          variance: varGp,
          unit: "MONEY",
          status: pass ? "PASS" : "FAIL",
          detail: pass
            ? `${t.tierLabel} LP (${formatReWaterfallMoney(t.lpDist, currency)}) and GP (${formatReWaterfallMoney(t.gpDist, currency)}) match declared ${t.lpSplitPct.toFixed(1)}% / ${t.gpSplitPct.toFixed(1)}% split.`
            : `${t.tierLabel} SPLIT VIOLATION: declared ${t.lpSplitPct.toFixed(1)}%/${t.gpSplitPct.toFixed(1)}% implies LP ${formatReWaterfallMoney(expLp, currency)} / GP ${formatReWaterfallMoney(expGp, currency)} vs. reported LP ${formatReWaterfallMoney(t.lpDist, currency)} / GP ${formatReWaterfallMoney(t.gpDist, currency)}.`,
          refs: [t.refs?.lpSplitPct, t.refs?.gpSplitPct, t.refs?.lpDist, t.refs?.gpDist, t.refs?.tierTotalDist].filter(
            (x): x is ReWaterfallCellRef => x !== undefined,
          ),
        });
      }

      // RT132-06: Track LP, GP & Tier Total completeness independently so 1 missing Tier Total NEVER skips leakage checks!
      if (effTierTotal !== undefined) {
        tierSumTotal += effTierTotal;
        if (t.refs?.tierTotalDist) tierTotalRefs.push(t.refs.tierTotalDist);
      } else {
        hasAllTierTotals = false;
      }
      if (t.lpDist !== undefined) {
        tierSumLp += t.lpDist;
        if (t.refs?.lpDist) tierLpRefs.push(t.refs.lpDist);
      } else {
        hasAllLp = false;
      }
      if (t.gpDist !== undefined) {
        tierSumGp += t.gpDist;
        if (t.refs?.gpDist) tierGpRefs.push(t.refs.gpDist);
      } else {
        hasAllGp = false;
      }
    }

    if (hasAllTierTotals && netDistributableProceeds !== undefined && mergedFields.netDistributableProceeds) {
      const variance = tierSumTotal - netDistributableProceeds;
      const pass = Math.abs(variance) <= moneyTol;
      if (!pass) hasSevereWaterfallBreach = true;
      pushCheck({
        kind: "RE_WATERFALL_PROMOTE",
        sheetName: mergedFields.netDistributableProceeds.ref.sheet,
        category: "Waterfall Tier Splits",
        title: "Sum of All Waterfall Tiers = Net Distributable Proceeds (Zero Leakage)",
        expectedValue: netDistributableProceeds,
        actualValue: tierSumTotal,
        variance,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `All ${mergedTiers.length} waterfall tiers reconcile exactly to Net Distributable Proceeds ${formatReWaterfallMoney(netDistributableProceeds, currency)}.`
          : `Waterfall tier sum (${formatReWaterfallMoney(tierSumTotal, currency)}) diverges from Net Distributable Proceeds (${formatReWaterfallMoney(netDistributableProceeds, currency)}, var ${formatReWaterfallMoney(variance, currency)}).`,
        refs: [...tierTotalRefs, mergedFields.netDistributableProceeds.ref],
      });
    }

    if (hasAllLp && totalLpDist !== undefined && mergedFields.totalLpDist) {
      const variance = totalLpDist - tierSumLp;
      const pass = Math.abs(variance) <= moneyTol;
      if (!pass) hasSevereWaterfallBreach = true;
      pushCheck({
        kind: "RE_WATERFALL_PROMOTE",
        sheetName: mergedFields.totalLpDist.ref.sheet,
        category: "Waterfall Tier Splits",
        title: "Total LP Distributions = Sum of LP Tier Distributions",
        expectedValue: tierSumLp,
        actualValue: totalLpDist,
        variance,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Total LP Distributions (${formatReWaterfallMoney(totalLpDist, currency)}) match sum of LP tiers.`
          : `Sum of LP tiers (${formatReWaterfallMoney(tierSumLp, currency)}) vs. reported Total LP Distributions (${formatReWaterfallMoney(totalLpDist, currency)}).`,
        refs: [...tierLpRefs, mergedFields.totalLpDist.ref],
      });
    }

    if (hasAllGp && totalGpDist !== undefined && mergedFields.totalGpDist) {
      const variance = totalGpDist - tierSumGp;
      const pass = Math.abs(variance) <= moneyTol;
      if (!pass) hasSevereWaterfallBreach = true;
      pushCheck({
        kind: "RE_WATERFALL_PROMOTE",
        sheetName: mergedFields.totalGpDist.ref.sheet,
        category: "Waterfall Tier Splits",
        title: "Total GP Distributions = Sum of GP Tier Distributions",
        expectedValue: tierSumGp,
        actualValue: totalGpDist,
        variance,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Total GP Distributions (${formatReWaterfallMoney(totalGpDist, currency)}) match sum of GP tiers.`
          : `Sum of GP tiers (${formatReWaterfallMoney(tierSumGp, currency)}) vs. reported Total GP Distributions (${formatReWaterfallMoney(totalGpDist, currency)}).`,
        refs: [...tierGpRefs, mergedFields.totalGpDist.ref],
      });
    }
  }

  // Partner Distributions Footing: Total LP Dist + Total GP Dist === Net Distributable Proceeds
  if (totalLpDist !== undefined && totalGpDist !== undefined && netDistributableProceeds !== undefined && mergedFields.totalLpDist && mergedFields.totalGpDist && mergedFields.netDistributableProceeds) {
    const sumDist = totalLpDist + totalGpDist;
    const variance = sumDist - netDistributableProceeds;
    const pass = Math.abs(variance) <= moneyTol;
    if (!pass) hasSevereWaterfallBreach = true;
    pushCheck({
      kind: "RE_WATERFALL_PROMOTE",
      sheetName: mergedFields.netDistributableProceeds.ref.sheet,
      category: "Partner Returns & Promote",
      title: "Total LP Dist + Total GP Dist = Net Distributable Proceeds",
      expectedValue: netDistributableProceeds,
      actualValue: sumDist,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `LP (${formatReWaterfallMoney(totalLpDist, currency)}) + GP (${formatReWaterfallMoney(totalGpDist, currency)}) = Net Proceeds ${formatReWaterfallMoney(netDistributableProceeds, currency)}.`
        : `WATERFALL CASH LEAKAGE: LP + GP (${formatReWaterfallMoney(sumDist, currency)}) != Net Proceeds (${formatReWaterfallMoney(netDistributableProceeds, currency)}, var ${formatReWaterfallMoney(variance, currency)}).`,
      refs: [mergedFields.totalLpDist.ref, mergedFields.totalGpDist.ref, mergedFields.netDistributableProceeds.ref],
    });
  }

  // LP & GP Equity Multiples
  if (totalLpDist !== undefined && lpEquity !== undefined && lpEquity > 0 && lpEm !== undefined && mergedFields.lpEm) {
    const expLpEm = totalLpDist / lpEquity;
    const variance = lpEm - expLpEm;
    const pass = Math.abs(variance) <= multTol;
    pushCheck({
      kind: "RE_WATERFALL_PROMOTE",
      sheetName: mergedFields.lpEm.ref.sheet,
      category: "Partner Returns & Promote",
      title: "LP Equity Multiple (EM) = Total LP Distributions / LP Equity",
      expectedValue: expLpEm,
      actualValue: lpEm,
      variance,
      unit: "MULT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `LP Equity Multiple reconciles at ${lpEm.toFixed(2)}×.`
        : `Expected LP EM ${expLpEm.toFixed(2)}× vs. reported ${lpEm.toFixed(2)}×.`,
      refs: [mergedFields.totalLpDist!.ref, mergedFields.lpEquity!.ref, mergedFields.lpEm.ref],
    });
  }

  if (totalGpDist !== undefined && gpEquity !== undefined && gpEquity > 0 && gpEm !== undefined && mergedFields.gpEm) {
    const expGpEm = totalGpDist / gpEquity;
    const variance = gpEm - expGpEm;
    const pass = Math.abs(variance) <= multTol;
    pushCheck({
      kind: "RE_WATERFALL_PROMOTE",
      sheetName: mergedFields.gpEm.ref.sheet,
      category: "Partner Returns & Promote",
      title: "GP Equity Multiple (EM) = Total GP Distributions / GP Co-Invest",
      expectedValue: expGpEm,
      actualValue: gpEm,
      variance,
      unit: "MULT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `GP Equity Multiple reconciles at ${gpEm.toFixed(2)}×.`
        : `Expected GP EM ${expGpEm.toFixed(2)}× vs. reported ${gpEm.toFixed(2)}×.`,
      refs: [mergedFields.totalGpDist!.ref, mergedFields.gpEquity!.ref, mergedFields.gpEm.ref],
    });
  }

  // GP Promote Dollars = Total GP Dist - (Net Distributable Proceeds × GP Co-Invest %)
  // RT132-14: Prefer exact computedGpShare (gpEquity / totalEquity) over potentially stale reported gpSharePct!
  const gpShareForPromote = computedGpShare ?? gpSharePct;
  const computedGpPromote =
    totalGpDist !== undefined && netDistributableProceeds !== undefined && gpShareForPromote !== undefined
      ? totalGpDist - netDistributableProceeds * (gpShareForPromote / 100)
      : undefined;

  if (computedGpPromote !== undefined && gpPromoteDollars !== undefined && mergedFields.gpPromoteDollars) {
    const variance = gpPromoteDollars - computedGpPromote;
    const pass = Math.abs(variance) <= moneyTol;
    pushCheck({
      kind: "RE_WATERFALL_PROMOTE",
      sheetName: mergedFields.gpPromoteDollars.ref.sheet,
      category: "Partner Returns & Promote",
      title: "GP Promote ($) = Total GP Dist − Pari-Passu GP Share of Proceeds",
      expectedValue: computedGpPromote,
      actualValue: gpPromoteDollars,
      variance,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `GP Promote reconciles at ${formatReWaterfallMoney(gpPromoteDollars, currency)} above ${gpShareForPromote!.toFixed(1)}% pari-passu co-invest share.`
        : `Expected GP Promote ${formatReWaterfallMoney(computedGpPromote, currency)} vs. reported ${formatReWaterfallMoney(gpPromoteDollars, currency)} (var ${formatReWaterfallMoney(variance, currency)}).`,
      refs: [
        mergedFields.totalGpDist!.ref,
        mergedFields.netDistributableProceeds!.ref,
        mergedFields.gpPromoteDollars.ref,
      ],
    });
  }

  // RT132-05: Audit GP Catch-Up Paid bounds (0 <= Catch-Up <= Total GP Dist & <= max(0, Project Profit))!
  const totalProfitForShare =
    projectProfit ?? (netDistributableProceeds !== undefined && effEquity !== undefined ? netDistributableProceeds - effEquity : undefined);
  if (gpCatchUpPaid !== undefined && mergedFields.gpCatchUpPaid) {
    const maxAllowedCatchUp = Math.min(
      totalGpDist !== undefined ? Math.max(0, totalGpDist) : Infinity,
      totalProfitForShare !== undefined ? Math.max(0, totalProfitForShare) : Infinity,
    );
    const catchUpBad = gpCatchUpPaid < -moneyTol || (Number.isFinite(maxAllowedCatchUp) && gpCatchUpPaid > maxAllowedCatchUp + moneyTol);
    pushCheck({
      kind: "RE_WATERFALL_PROMOTE",
      sheetName: mergedFields.gpCatchUpPaid.ref.sheet,
      category: "Partner Returns & Promote",
      title: "GP Catch-Up Paid Bounds (0 <= Catch-Up <= GP Dist & Project Profit)",
      expectedValue: Number.isFinite(maxAllowedCatchUp) ? maxAllowedCatchUp : 0,
      actualValue: gpCatchUpPaid,
      variance: Number.isFinite(maxAllowedCatchUp) ? gpCatchUpPaid - maxAllowedCatchUp : gpCatchUpPaid,
      unit: "MONEY",
      status: catchUpBad ? "FAIL" : "PASS",
      detail: catchUpBad
        ? `GP Catch-Up (${formatReWaterfallMoney(gpCatchUpPaid, currency)}) violates valid bounds [0, ${Number.isFinite(maxAllowedCatchUp) ? formatReWaterfallMoney(maxAllowedCatchUp, currency) : "∞"}].`
        : `GP Catch-Up (${formatReWaterfallMoney(gpCatchUpPaid, currency)}) is within Total GP Distributions and Project Profit bounds.`,
      refs: [
        mergedFields.gpCatchUpPaid.ref,
        ...(mergedFields.totalGpDist ? [mergedFields.totalGpDist.ref] : []),
      ],
    });
  }

  // Effective GP Profit Share (%) = (GP Dist - GP Equity) / (Net Proceeds - Total Equity)
  const computedGpProfitShare =
    totalProfitForShare !== undefined && totalProfitForShare > 0 && totalGpDist !== undefined && gpEquity !== undefined
      ? ((totalGpDist - gpEquity) / totalProfitForShare) * 100
      : undefined;

  if (computedGpProfitShare !== undefined && gpEffectiveProfitSharePct !== undefined && mergedFields.gpEffectiveProfitSharePct) {
    const variance = gpEffectiveProfitSharePct - computedGpProfitShare;
    const pass = Math.abs(variance) <= pctTol;
    pushCheck({
      kind: "RE_WATERFALL_PROMOTE",
      sheetName: mergedFields.gpEffectiveProfitSharePct.ref.sheet,
      category: "Partner Returns & Promote",
      title: "Effective GP Profit Share (%) = GP Net Profit / Total Project Profit",
      expectedValue: computedGpProfitShare,
      actualValue: gpEffectiveProfitSharePct,
      variance,
      unit: "PCT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Effective GP Profit Share reconciles at ${gpEffectiveProfitSharePct.toFixed(2)}%.`
        : `Expected Effective GP Profit Share ${computedGpProfitShare.toFixed(2)}% vs. reported ${gpEffectiveProfitSharePct.toFixed(2)}% (var ${variance.toFixed(2)} pp).`,
      refs: [mergedFields.totalGpDist!.ref, mergedFields.gpEquity!.ref, mergedFields.gpEffectiveProfitSharePct.ref],
    });
  }

  const effGpProfitShare = gpEffectiveProfitSharePct ?? computedGpProfitShare;
  if (effGpProfitShare !== undefined && effGpProfitShare > 40) {
    pushCheck({
      kind: "RE_WATERFALL_PROMOTE",
      sheetName: mergedFields.gpEffectiveProfitSharePct?.ref.sheet ?? primarySheet.sheetName,
      category: "Partner Returns & Promote",
      title: "Heavy GP Promote Load (> 40% of Total Project Profit)",
      expectedValue: 40,
      actualValue: effGpProfitShare,
      variance: effGpProfitShare - 40,
      unit: "PCT",
      status: "WARNING",
      detail: `GP captures ${effGpProfitShare.toFixed(2)}% of total project profit (above typical 20%–40% institutional PERE promote ceiling).`,
      refs: mergedFields.gpEffectiveProfitSharePct ? [mergedFields.gpEffectiveProfitSharePct.ref] : [],
    });
  }

  // Partner IRR Monotonicity Check (GP IRR >= Project IRR >= LP IRR with Promote; RT132-14: pari-passu IRR parity when Promote ≈ 0!)
  const effPromote = gpPromoteDollars ?? computedGpPromote;
  if (lpIrrPct !== undefined && gpIrrPct !== undefined && effPromote !== undefined) {
    if (effPromote > moneyTol) {
      const irrOrdered = gpIrrPct >= lpIrrPct - pctTol && (projectIrrPct === undefined || (gpIrrPct >= projectIrrPct - pctTol && projectIrrPct >= lpIrrPct - pctTol));
      pushCheck({
        kind: "RE_WATERFALL_PROMOTE",
        sheetName: mergedFields.gpIrrPct?.ref.sheet ?? primarySheet.sheetName,
        category: "Partner Returns & Promote",
        title: "Partner IRR Monotonicity (GP IRR >= Project IRR >= LP IRR with Promote)",
        expectedValue: lpIrrPct,
        actualValue: gpIrrPct,
        variance: gpIrrPct - lpIrrPct,
        unit: "PCT",
        status: irrOrdered ? "PASS" : "FAIL",
        detail: irrOrdered
          ? `Partner IRRs are properly ordered (GP ${gpIrrPct.toFixed(2)}% >= ${projectIrrPct !== undefined ? `Project ${projectIrrPct.toFixed(2)}% >= ` : ""}LP ${lpIrrPct.toFixed(2)}%).`
          : `Inverted IRR ordering: GP IRR (${gpIrrPct.toFixed(2)}%) vs. ${projectIrrPct !== undefined ? `Project IRR (${projectIrrPct.toFixed(2)}%) vs. ` : ""}LP IRR (${lpIrrPct.toFixed(2)}%) despite positive GP promote (${formatReWaterfallMoney(effPromote, currency)}).`,
        refs: [
          ...(mergedFields.gpIrrPct ? [mergedFields.gpIrrPct.ref] : []),
          ...(mergedFields.projectIrrPct ? [mergedFields.projectIrrPct.ref] : []),
          ...(mergedFields.lpIrrPct ? [mergedFields.lpIrrPct.ref] : []),
        ],
      });
    } else if (Math.abs(effPromote) <= moneyTol && Math.abs(gpIrrPct - lpIrrPct) > Math.max(pctTol, 0.25)) {
      pushCheck({
        kind: "RE_WATERFALL_PROMOTE",
        sheetName: mergedFields.gpIrrPct?.ref.sheet ?? primarySheet.sheetName,
        category: "Partner Returns & Promote",
        title: "Pari-Passu Partner IRR Divergence (Zero Promote Expected Equal IRR)",
        expectedValue: lpIrrPct,
        actualValue: gpIrrPct,
        variance: gpIrrPct - lpIrrPct,
        unit: "PCT",
        status: "WARNING",
        detail: `GP IRR (${gpIrrPct.toFixed(2)}%) diverges from LP IRR (${lpIrrPct.toFixed(2)}%) despite zero net GP promote; verify fee drags or unequal capital timing.`,
        refs: [
          ...(mergedFields.gpIrrPct ? [mergedFields.gpIrrPct.ref] : []),
          ...(mergedFields.lpIrrPct ? [mergedFields.lpIrrPct.ref] : []),
        ],
      });
    }
  }

  // GP CLAWBACK BREACH Gate: GP took Promote > 0 while LP failed Preferred Return or Return of Capital!
  const lpFailedRoc = totalLpDist !== undefined && lpEquity !== undefined && totalLpDist < lpEquity - moneyTol;
  const lpFailedPrefIrr = lpIrrPct !== undefined && prefReturnPct !== undefined && lpIrrPct < prefReturnPct - pctTol;
  const lpFailedAccruedPref =
    totalLpDist !== undefined && lpEquity !== undefined && accruedPrefRequired !== undefined && totalLpDist < lpEquity + accruedPrefRequired - moneyTol;

  if (effPromote !== undefined && effPromote > moneyTol && (lpFailedRoc || lpFailedPrefIrr || lpFailedAccruedPref)) {
    const reportedClawback = gpClawbackLiability ?? 0;
    const clawbackCovers = reportedClawback >= effPromote - moneyTol;
    // RT132-10: Only mark severe breach (40/F cap) when clawback is UNCOVERED!
    if (!clawbackCovers) hasSevereWaterfallBreach = true;
    pushCheck({
      kind: "RE_WATERFALL_PROMOTE",
      sheetName: mergedFields.gpPromoteDollars?.ref.sheet ?? mergedFields.totalGpDist?.ref.sheet ?? primarySheet.sheetName,
      category: "Partner Returns & Promote",
      title: clawbackCovers
        ? "GP Clawback Provision Triggered (Covered by Accrual)"
        : "GP CLAWBACK BREACH (Promote Paid While LP Short of Preferred Return / ROC)",
      expectedValue: effPromote,
      actualValue: reportedClawback,
      variance: reportedClawback - effPromote,
      unit: "MONEY",
      status: clawbackCovers ? "WARNING" : "FAIL",
      detail: clawbackCovers
        ? `GP received ${formatReWaterfallMoney(effPromote, currency)} promote while LP fell short of preferred return/ROC; GP Clawback Liability (${formatReWaterfallMoney(reportedClawback, currency)}) offsets the over-distribution.`
        : `GP captured ${formatReWaterfallMoney(effPromote, currency)} promote despite LP shortfall (${lpFailedRoc ? "below Return of Capital" : "below Preferred Return"}); unreserved GP Clawback due!`,
      refs: [
        ...(mergedFields.gpPromoteDollars ? [mergedFields.gpPromoteDollars.ref] : []),
        ...(mergedFields.lpIrrPct ? [mergedFields.lpIrrPct.ref] : []),
        ...(mergedFields.totalLpDist ? [mergedFields.totalLpDist.ref] : []),
        ...(mergedFields.gpClawbackLiability ? [mergedFields.gpClawbackLiability.ref] : []),
      ],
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
      metrics: {
        currency,
        totalDevCost,
        totalEquity: effEquity,
        netDistributableProceeds,
        reScore: 0,
        reGrade: "F",
      },
      waterfallTiers: mergedTiers,
      checks: [],
      warnings: [
        "Detected isolated real estate waterfall labels without sufficient reconcilable capital stack, exit, or LP/GP distribution pairs.",
      ],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: ReWaterfallAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let rawScore = Math.max(0, Math.min(100, Math.round(100 - failCount * 18 - warningCount * 6)));
  if (hasSevereWaterfallBreach) rawScore = Math.min(rawScore, 40);
  const reGrade: ReWaterfallMetrics["reGrade"] =
    failCount === 0 && rawScore >= 97
      ? "A+"
      : rawScore >= 90
        ? "A"
        : rawScore >= 80
          ? "B"
          : rawScore >= 70
            ? "C"
            : rawScore >= 60
              ? "D"
              : "F";

  return {
    version: CROSSFOOT_VERSION,
    evaluatedAtIso,
    sourceName,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency,
      landCost,
      hardCosts,
      softCosts,
      contingencyCost,
      totalDevCost,
      seniorDebt,
      mezzDebt,
      totalDebt: effDebt,
      ltcPct: ltcPct ?? (totalDevCost !== undefined && totalDevCost > 0 && effDebt !== undefined ? (effDebt / totalDevCost) * 100 : undefined),
      lpEquity,
      gpEquity,
      totalEquity: effEquity,
      lpSharePct: lpSharePct ?? computedLpShare,
      gpSharePct: effGpSharePct,
      stabilizedNoi,
      yieldOnCostPct: effYoc,
      exitCapRatePct,
      devSpreadBps:
        devSpreadBps ??
        (effYoc !== undefined && exitCapRatePct !== undefined && exitCapRatePct > 0 && exitCapRatePct <= 25
          ? (effYoc - exitCapRatePct) * 100
          : undefined),
      grossExitValue,
      sellingCosts,
      debtPayoff: payoffVal,
      interimCashFlow,
      netDistributableProceeds,
      projectProfit: totalProfitForShare,
      projectEm: projectEm ?? (netDistributableProceeds !== undefined && effEquity !== undefined && effEquity > 0 ? netDistributableProceeds / effEquity : undefined),
      projectIrrPct,
      prefReturnPct,
      accruedPrefRequired,
      gpCatchUpPaid,
      totalLpDist,
      totalGpDist,
      lpEm: lpEm ?? (totalLpDist !== undefined && lpEquity !== undefined && lpEquity > 0 ? totalLpDist / lpEquity : undefined),
      gpEm: gpEm ?? (totalGpDist !== undefined && gpEquity !== undefined && gpEquity > 0 ? totalGpDist / gpEquity : undefined),
      lpIrrPct,
      gpIrrPct,
      gpPromoteDollars: effPromote,
      gpEffectiveProfitSharePct: effGpProfitShare,
      gpClawbackLiability,
      reScore: rawScore,
      reGrade,
    },
    waterfallTiers: mergedTiers,
    checks,
    warnings,
  };
}

export function renderReWaterfallMarkdown(
  report: ReWaterfallAuditReport,
  engagement?: EngagementMetadata,
): string {
  // RT132-17: Strip \r, \u2028-\u2029, and escape backslashes BEFORE pipe/bracket escaping!
  const escMd = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0d\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/[<>`]/g, (ch) => (ch === "<" ? "&lt;" : ch === ">" ? "&gt;" : "\\`"))
      .replace(/\[/g, "\\[")
      .replace(/\]/g, "\\]")
      .replace(/\n/g, " ")
      .trim();

  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fmtM = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? formatReWaterfallMoney(v, ccy) : "—");
  const fmtP = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fmtX = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}×` : "—");
  const fmtB = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(0)} bps` : "—");

  const lines: string[] = [
    `# Crossfoot Institutional Real Estate Development Waterfall & Promote Audit Memo`,
    ``,
    `- **Engine Version:** Crossfoot v${escMd(report.version)}`,
    `- **Source Model:** ${escMd(report.sourceName)}`,
    ...(engagement?.clientName ? [`- **Sponsor / JV:** ${escMd(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Projection Horizon:** ${escMd(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${escMd(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${escMd(engagement.reviewer)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** — Score **${m.reScore}/100 (${m.reGrade})** (${report.passCount} PASS · ${report.warningCount} WATCH · ${report.failCount} FAIL)`,
    `- **Currency:** ${escMd(ccy)}`,
    ``,
    `## Key Development Economics & LP/GP Waterfall Metrics`,
    `| Metric | Value |`,
    `|---|---|`,
    `| Total Dev Cost / Debt (LTC) / Total Equity | ${fmtM(m.totalDevCost)} / ${fmtM(m.totalDebt)} (${fmtP(m.ltcPct)}) / ${fmtM(m.totalEquity)} |`,
    `| LP Equity / GP Co-Invest | ${fmtM(m.lpEquity)} (${fmtP(m.lpSharePct)}) / ${fmtM(m.gpEquity)} (${fmtP(m.gpSharePct)}) |`,
    `| Stabilized NOI / Yield on Cost / Exit Cap / Spread | ${fmtM(m.stabilizedNoi)} / ${fmtP(m.yieldOnCostPct)} / ${fmtP(m.exitCapRatePct)} / ${fmtB(m.devSpreadBps)} |`,
    `| Gross Exit Value / Net Distributable Proceeds | ${fmtM(m.grossExitValue)} / ${fmtM(m.netDistributableProceeds)} |`,
    `| Project Profit / EM / IRR | ${fmtM(m.projectProfit)} / ${fmtX(m.projectEm)} / ${fmtP(m.projectIrrPct)} |`,
    `| LP Distributions / LP EM / LP IRR | ${fmtM(m.totalLpDist)} / ${fmtX(m.lpEm)} / ${fmtP(m.lpIrrPct)} |`,
    `| GP Distributions / GP EM / GP IRR | ${fmtM(m.totalGpDist)} / ${fmtX(m.gpEm)} / ${fmtP(m.gpIrrPct)} |`,
    `| GP Promote ($) / Effective GP Profit Share (%) | ${fmtM(m.gpPromoteDollars)} / ${fmtP(m.gpEffectiveProfitSharePct)} |`,
    ...(m.gpCatchUpPaid !== undefined ? [`| GP Catch-Up Paid | ${fmtM(m.gpCatchUpPaid)} |`] : []),
    ``,
    `## Audit Verification Schedule`,
    `| ID | Category | Proof | Expected | Actual | Status | Detail |`,
    `|---|---|---|---|---|---|---|`,
  ];

  const fmtCell = (v: number | undefined, unit: ReWaterfallAuditCheck["unit"]) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "MULT") return `${v.toFixed(2)}×`;
    if (unit === "BPS") return `${v.toFixed(0)} bps`;
    return formatReWaterfallMoney(v, ccy);
  };

  for (const c of report.checks) {
    lines.push(
      `| ${escMd(c.id)} | ${escMd(c.category)} | ${escMd(c.title)} | ${fmtCell(c.expectedValue, c.unit)} | ${fmtCell(c.actualValue, c.unit)} | ${c.status} | ${escMd(c.detail)} |`,
    );
  }

  if (report.waterfallTiers.length > 0) {
    lines.push(``, `## Multi-Tier LP/GP Waterfall Distribution Schedule`, `| Tier | Hurdle IRR | LP Split | GP Split | Tier Total | LP Dist | GP Dist |`, `|---|---|---|---|---|---|---|`);
    for (const t of report.waterfallTiers) {
      lines.push(
        `| ${escMd(t.tierLabel)} | ${fmtP(t.hurdleIrrPct)} | ${fmtP(t.lpSplitPct)} | ${fmtP(t.gpSplitPct)} | ${fmtM(t.tierTotalDist)} | ${fmtM(t.lpDist)} | ${fmtM(t.gpDist)} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings / Scope Notes`);
    for (const w of report.warnings) {
      lines.push(`- ${escMd(w)}`);
    }
  }

  return lines.join("\n");
}
