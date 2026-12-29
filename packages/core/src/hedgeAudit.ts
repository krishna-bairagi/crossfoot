/**
 * Crossfoot v4.4.0 — Institutional ASC 815 / IFRS 9 Derivatives, Hedge Accounting Effectiveness
 * (80%-125% Dollar-Offset Bright-Line Corridor & Cumulative/Period Option), Cash Flow Hedge AOCI
 * Rollforward, Fair Value Hedge Basis Adjustment & ASC 210-20 / ASC 820 Netting & CVA/DVA Audit Engine!
 *
 * Hardened against Round 34 Staff Red-Team Audit (RT34-01 .. RT34-18):
 *  - RT34-01: Pre-Tax vs Net-of-Tax AOCI opening carryforward basis tracking (no false FAIL on Pre-Tax rollforward!)
 *  - RT34-02: Same-sign ΔDeriv/ΔHedgedItem & zero ΔHedgedItem enforce 0 OCI deferral & emit FAIL under ASC 815-30-35-3!
 *  - RT34-03: Workbook-level fallback `wbScale` populated + `($000s)` / `(in $000s)` / `(€000)` scale regex!
 *  - RT34-04: Row/series-level percent vs decimal inference (eliminates hard 2.5 cliff for >250% ratios!)
 *  - RT34-06: Strict ASC 210-20 asset & liability netting bounds (reject negative Gross Assets or Over-Netting) + signed ASC 820 CVA/DVA validation!
 *  - RT34-07: Strict hedge/derivative context gating (zero false positives on AFS AOCI or Credit Facility Interest Coverage sheets!)
 *  - RT34-08: Anchored pure-period parser + chronological sort + same-granularity consecutive carryforward (handles reverse-chrono 10-K, Q/FY mix, multi-swap!)
 *  - RT34-09: Pure IFRS 9 distinguishes economic relationship warning outside 80%-125% from ASC 815 / IAS 39 bright-line FAIL + cumulative dollar-offset option!
 *  - RT34-13: Full Excel error regex including `#N/A` & `#GETTING_DATA`, preserving exact error codes!
 *  - RT34-14: Caller-supplied `materiality` respected on "in billions" sheets!
 *  - RT34-15: Exclude ratio/% from INEFFECTIVE_PORTION_PL, recognize combined CVA/DVA, fix sectionHint & `Less` deduction without colon!
 *  - RT34-16: Per-snapshot currency & dominant-first `primaryCurrency` with mixed-currency warning!
 *  - RT34-18: Optional Unamortized Debt Issuance Costs / Discount / Premium in Fair Value Hedge carrying tie-out!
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

export type HedgeCheckKind =
  | "HEDGE_EFFECTIVENESS_PROOF"
  | "HEDGE_CASH_FLOW_SPLIT_PROOF"
  | "HEDGE_AOCI_ROLLFORWARD_PROOF"
  | "HEDGE_FAIR_VALUE_BASIS_PROOF"
  | "HEDGE_BALANCE_SHEET_CVA_PROOF"
  | "HEDGE_NOTIONAL_COVERAGE_PROOF"
  | "HEDGE_EVAL_ERROR";

export interface HedgeCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface HedgeAuditCheck {
  id: string;
  kind: HedgeCheckKind;
  sheet: string;
  period?: string;
  title: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: HedgeCellRef[];
}

export interface HedgePeriodSnapshot {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  derivNotional?: number;
  hedgedExposure?: number;
  hedgeRatioPct?: number;
  derivFvChange?: number;
  hedgedItemFvChange?: number;
  effectivenessRatioPct?: number;
  effectivePortionOci?: number;
  ineffectivePortionPl?: number;
  begAoci?: number;
  reclassToEarnings?: number;
  aociTaxEffect?: number;
  endAociPreTax?: number;
  endAoci?: number;
  fvHedgeDerivPl?: number;
  fvHedgeItemAdj?: number;
  fvHedgeNetPl?: number;
  hedgedItemPar?: number;
  unamortizedDebtCosts?: number;
  cumBasisAdj?: number;
  hedgedItemCarrying?: number;
  grossDerivAssets?: number;
  grossDerivLiabilities?: number;
  masterNettingOffset?: number;
  cashCollateralHeld?: number;
  cashCollateralPosted?: number;
  netDerivAssets?: number;
  netDerivLiabilities?: number;
  netDerivFv?: number;
  preCvaMtm?: number;
  cvaAdj?: number;
  dvaAdj?: number;
  cvaDvaCombined?: number;
  postCvaFv?: number;
  refs: HedgeCellRef[];
}

export interface HedgeAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestDerivNotional?: number;
  latestHedgeRatioPct?: number;
  latestEffectivenessRatioPct?: number;
  latestEffectivePortionOci?: number;
  latestIneffectivePortionPl?: number;
  latestEndAoci?: number;
  latestNetDerivFv?: number;
}

export interface HedgeAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: HedgeAuditMetrics;
  schedule: HedgePeriodSnapshot[];
  checks: HedgeAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface HedgeAuditOptions {
  materiality?: number;
  /** RT34-09: Choose period-by-period or cumulative dollar-offset effectiveness test (auto-detects cumulative from banner if omitted). */
  effectivenessMethod?: "period" | "cumulative";
}

type HedgeSeriesKey =
  | "DERIV_NOTIONAL"
  | "HEDGED_EXPOSURE"
  | "HEDGE_RATIO_PCT"
  | "DERIV_FV_CHANGE"
  | "HEDGED_ITEM_FV_CHANGE"
  | "EFFECTIVENESS_RATIO_PCT"
  | "EFFECTIVE_PORTION_OCI"
  | "INEFFECTIVE_PORTION_PL"
  | "BEG_AOCI"
  | "RECLASS_TO_EARNINGS"
  | "AOCI_TAX_EFFECT"
  | "END_AOCI_PRETAX"
  | "END_AOCI"
  | "FV_HEDGE_DERIV_PL"
  | "FV_HEDGE_ITEM_ADJ"
  | "FV_HEDGE_NET_PL"
  | "HEDGED_ITEM_PAR"
  | "UNAMORTIZED_DEBT_COSTS"
  | "CUM_BASIS_ADJ"
  | "HEDGED_ITEM_CARRYING"
  | "GROSS_DERIV_ASSETS"
  | "GROSS_DERIV_LIABILITIES"
  | "MASTER_NETTING_OFFSET"
  | "CASH_COLLATERAL_HELD"
  | "CASH_COLLATERAL_POSTED"
  | "NET_DERIV_ASSETS"
  | "NET_DERIV_LIABILITIES"
  | "NET_DERIV_FV"
  | "PRE_CVA_MTM"
  | "CVA_ADJ"
  | "DVA_ADJ"
  | "CVA_DVA_COMBINED"
  | "POST_CVA_FV";

type HedgeSectionHint = "EFFECTIVENESS" | "CASH_FLOW" | "FAIR_VALUE" | "BALANCE_SHEET" | "DEFAULT";
type PeriodGranularity = "YEAR" | "HALF" | "QUARTER" | "GENERIC";

interface ParsedTemporalPeriod {
  granularity: PeriodGranularity;
  year: number;
  sub: number; // 1..4 for quarter, 1..2 for half, 0 for year/generic
  seq: number; // monotonic ordering key within granularity
}

const PCT_KEYS = new Set<HedgeSeriesKey>(["HEDGE_RATIO_PCT", "EFFECTIVENESS_RATIO_PCT"]);

// RT34-07: Strictly derivative/hedge-specific anchor keys (generic AOCI & bare notional require hedge/derivative context!)
const STRICT_HEDGE_ANCHOR_KEYS = new Set<HedgeSeriesKey>([
  "DERIV_NOTIONAL",
  "HEDGED_EXPOSURE",
  "HEDGE_RATIO_PCT",
  "DERIV_FV_CHANGE",
  "HEDGED_ITEM_FV_CHANGE",
  "EFFECTIVENESS_RATIO_PCT",
  "EFFECTIVE_PORTION_OCI",
  "INEFFECTIVE_PORTION_PL",
  "FV_HEDGE_DERIV_PL",
  "FV_HEDGE_ITEM_ADJ",
  "FV_HEDGE_NET_PL",
  "CUM_BASIS_ADJ",
  "GROSS_DERIV_ASSETS",
  "GROSS_DERIV_LIABILITIES",
  "MASTER_NETTING_OFFSET",
  "NET_DERIV_ASSETS",
  "NET_DERIV_LIABILITIES",
  "NET_DERIV_FV",
  "PRE_CVA_MTM",
  "CVA_ADJ",
  "DVA_ADJ",
  "CVA_DVA_COMBINED",
  "POST_CVA_FV",
]);

const AOCI_CONTEXT_KEYS = new Set<HedgeSeriesKey>([
  "BEG_AOCI",
  "RECLASS_TO_EARNINGS",
  "AOCI_TAX_EFFECT",
  "END_AOCI_PRETAX",
  "END_AOCI",
]);

interface ExtractedHedgeCell {
  value: number;
  rawNumber: number;
  scale: number;
  isPercentFmt: boolean;
  isBpsLabel: boolean;
  hasExplicitPctLabel: boolean;
  isExplicitDeduction: boolean;
  label: string;
  ref: HedgeCellRef;
}

// RT34-13: Match `#N/A` and `#GETTING_DATA` in addition to `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#NUM!`, etc.
const EXCEL_ERROR_RE = /^(?:#[A-Z0-9/]+[!?]|#N\/A|#GETTING_DATA)$/i;

function getNumericFromCell(cell: XlsxCellModel): number | null {
  if (cell.staleCheckStatus === "EVAL_ERROR" || cell.rawType === "error") return null;
  if (cell.evaluatedValue !== undefined) {
    return typeof cell.evaluatedValue === "number" && Number.isFinite(cell.evaluatedValue) ? cell.evaluatedValue : null;
  }
  if (cell.cachedValue !== undefined) {
    return typeof cell.cachedValue === "number" && Number.isFinite(cell.cachedValue) ? cell.cachedValue : null;
  }
  return null;
}

function getStringFromCell(cell: XlsxCellModel): string {
  const v = cell.evaluatedValue ?? cell.cachedValue;
  return typeof v === "string" ? v.trim() : "";
}

// RT34-13: Preserve exact error code (including `#N/A` on literal or `=NA()` formulas!)
function getCellErrorString(cell: XlsxCellModel): string | null {
  if (typeof cell.evaluatedValue === "string" && EXCEL_ERROR_RE.test(cell.evaluatedValue.trim())) {
    return cell.evaluatedValue.trim().toUpperCase();
  }
  if (typeof cell.cachedValue === "string" && EXCEL_ERROR_RE.test(cell.cachedValue.trim())) {
    return cell.cachedValue.trim().toUpperCase();
  }
  if (cell.staleCheckStatus === "EVAL_ERROR" || cell.rawType === "error") {
    if (cell.formula && /^\s*=?\s*NA\s*\(\s*\)\s*$/i.test(cell.formula)) return "#N/A";
    return "#EVAL!";
  }
  return null;
}

function isPercentFormatCode(fmt?: string): boolean {
  if (!fmt) return false;
  const cleaned = fmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return cleaned.includes("%");
}

function detectCurrency(text: string): string | null {
  if (/\bEUR\b|€/i.test(text)) return "EUR";
  if (/\bGBP\b|£/i.test(text)) return "GBP";
  if (/\bJPY\b|¥/i.test(text)) return "JPY";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bCAD\b|C\$|CA\$/i.test(text)) return "CAD";
  if (/\bAUD\b|A\$|AU\$/i.test(text)) return "AUD";
  if (/\bUSD\b|\$/i.test(text)) return "USD";
  return null;
}

// RT34-03: Recognize `($000s)`, `(in $000s)`, `($000)`, `(€000)`, `(USD 000s)` & `in $000s`!
function detectUnitScaleFromText(text: string): number {
  const l = text.toLowerCase();
  if (/\b(?:in|expressed\s+in|\$|€|£|¥)?\s*billions?\b|\(\s*(?:in\s+)?(?:usd|eur|gbp|cad|aud|chf|jpy|\$|€|£|¥)?\s*bn?\s*\)/i.test(l)) {
    return 1e9;
  }
  if (/\b(?:in|expressed\s+in|\$|€|£|¥)?\s*millions?\b|\(\s*(?:in\s+)?(?:usd|eur|gbp|cad|aud|chf|jpy|\$|€|£|¥)?\s*m(?:m|n)?\s*\)/i.test(l)) {
    return 1e6;
  }
  if (
    /\b(?:in|expressed\s+in|\$|€|£|¥)?\s*thousands?\b|\(\s*(?:in\s+)?(?:usd|eur|gbp|cad|aud|chf|jpy|\$|€|£|¥)?\s*k\s*\)|\(\s*(?:in\s+)?(?:usd|eur|gbp|cad|aud|chf|jpy|\$|€|£|¥)?\s*000s?\s*\)|\bin\s+(?:usd|eur|gbp|cad|aud|chf|jpy|\$|€|£|¥)?\s*000s?\b/i.test(
      l,
    )
  ) {
    return 1e3;
  }
  return 1;
}

function fmtCurrency(val: number, currency: string): string {
  const sym =
    currency === "EUR"
      ? "€"
      : currency === "GBP"
        ? "£"
        : currency === "JPY"
          ? "¥"
          : currency === "CHF"
            ? "CHF "
            : currency === "CAD"
              ? "CA$"
              : currency === "AUD"
                ? "A$"
                : "$";
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}M`;
  if (abs >= 1e3) return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 0, maximumFractionDigits: 2 })}`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function fmtPct(val: number): string {
  return `${(val * 100).toFixed(2)}%`;
}

function escapeMd(s: string): string {
  return s.replace(/[\r\n]+/g, " ").replace(/\|/g, "\\|").replace(/`/g, "'");
}

// RT34-15: Allow section headers like "Fair Value Hedge Basis Adjustment" and "Cash Flow Hedge AOCI Rollforward (Net of Tax)" when row has no numeric data!
function detectSectionHint(label: string): HedgeSectionHint | null {
  const l = label.trim().toLowerCase();
  if (!l) return null;
  if (/(?:effectiveness|dollar[\s-]*offset|hedge\s+test|prospective|retrospective)/i.test(l) && !/ratio|%/i.test(l)) {
    return "EFFECTIVENESS";
  }
  if (/(?:cash\s*flow\s+hedge|aoci\s+(?:hedge|rollforward|reserve)|accumulated\s+other\s+comprehensive)/i.test(l)) {
    return "CASH_FLOW";
  }
  if (/(?:fair\s*value\s+hedge|fv\s+hedge|hedged\s+debt\s+basis)/i.test(l)) {
    return "FAIR_VALUE";
  }
  if (/(?:balance\s*sheet\s+(?:netting|derivative)|master\s+netting|asc\s*210|cva\s*\/\s*dva|credit\s+valuation\s+adjustment)/i.test(l)) {
    return "BALANCE_SHEET";
  }
  return null;
}

function isLikelyPeriodOrEntityHeader(text: string): boolean {
  const t = text.trim();
  if (!t || t.length > 60) return false;
  if (/^(?:line\s*item|description|metric|account|schedule|notes?|ref|unit|basis|standard|category|hedge\s*type)$/i.test(t)) {
    return false;
  }
  if (/^(?:fy\s*\d{2,4}|20\d{2}|19\d{2}|q[1-4][\s'-]*\d{2,4}|h[12][\s'-]*\d{2,4}|y\d+|year\s*\d+|ytd|ltm|period\s*\d+|total|consolidated|combined)$/i.test(t)) {
    return true;
  }
  if (/\b(?:20\d{2}|19\d{2}|fy\d{2,4}|q[1-4]|irs|swap|fx\s*forward|collar|cap|floor|hedge\s*#?\d+|tranche|euro|usd|gbp|jpy)\b/i.test(t)) {
    return true;
  }
  return false;
}

// RT34-08: Strictly anchored pure temporal period parser (rejects multi-swap / entity suffixes & distinguishes YEAR/HALF/QUARTER!)
export function parsePureTemporalPeriod(period: string): ParsedTemporalPeriod | null {
  const t = period.trim();
  if (!t) return null;
  if (/\b(?:total|consolidated|combined|swap|irs|forward|collar|tranche|hedge|actual|budget|forecast|usd|eur|gbp|jpy)\b/i.test(t)) {
    return null;
  }
  let m: RegExpExecArray | null;
  // Pure FY / 4-digit year: "FY 2024", "FY24", "2024", "FY2024A", "FY 2024E"
  if ((m = /^(?:fy\s*)?(\d{4})[ae]?$/i.exec(t))) {
    const y = Number(m[1]);
    if (y >= 1980 && y <= 2099) return { granularity: "YEAR", year: y, sub: 0, seq: y };
  }
  if ((m = /^fy\s*'?(\d{2})[ae]?$/i.exec(t))) {
    const y = 2000 + Number(m[1]);
    return { granularity: "YEAR", year: y, sub: 0, seq: y };
  }
  // Quarter: "Q1 2024", "Q1'24", "Q1-2024", "2024 Q1"
  if ((m = /^q([1-4])[\s'-]*(?:fy\s*)?(\d{2,4})[ae]?$/i.exec(t))) {
    const q = Number(m[1]);
    const yRaw = Number(m[2]);
    const y = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { granularity: "QUARTER", year: y, sub: q, seq: y * 4 + (q - 1) };
  }
  if ((m = /^(?:fy\s*)?(\d{4})[\s'-]*q([1-4])[ae]?$/i.exec(t))) {
    const y = Number(m[1]);
    const q = Number(m[2]);
    return { granularity: "QUARTER", year: y, sub: q, seq: y * 4 + (q - 1) };
  }
  // Half-year: "H1 2024", "2024 H2"
  if ((m = /^h([12])[\s'-]*(?:fy\s*)?(\d{2,4})[ae]?$/i.exec(t))) {
    const h = Number(m[1]);
    const yRaw = Number(m[2]);
    const y = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { granularity: "HALF", year: y, sub: h, seq: y * 2 + (h - 1) };
  }
  if ((m = /^(?:fy\s*)?(\d{4})[\s'-]*h([12])[ae]?$/i.exec(t))) {
    const y = Number(m[1]);
    const h = Number(m[2]);
    return { granularity: "HALF", year: y, sub: h, seq: y * 2 + (h - 1) };
  }
  // Generic sequential: "Year 1", "Y1", "Period 1"
  if ((m = /^(?:year|yr|y|period|p)\s*(\d{1,3})$/i.exec(t))) {
    const n = Number(m[1]);
    return { granularity: "GENERIC", year: n, sub: 0, seq: n };
  }
  return null;
}

function classifyHedgeLabel(rawLabel: string, sectionHint: HedgeSectionHint, hasSheetHedgeContext: boolean): HedgeSeriesKey | null {
  const l = rawLabel.trim().toLowerCase().replace(/\s+/g, " ");
  if (!l || l.length > 140) return null;

  // Exclude unrelated accounting lines (goodwill, pension, lease, inventory, CECL, AFS debt securities)
  if (/\b(?:goodwill|pbo|pension|opeb|rou\s+asset|lease\s+liability|inventory|lifo|fifo|cecl|allowance\s+for\s+credit|available[\s-]*for[\s-]*sale|afs\s+debt|foreign\s+currency\s+translation)\b/i.test(l)) {
    return null;
  }

  // 1. Hedge Effectiveness Ratio
  if (/\b(?:hedge\s+effectiveness|dollar[\s-]*offset|effectiveness\s+ratio|effectiveness\s*\(%?\)|offset\s+ratio)\b/i.test(l)) {
    return "EFFECTIVENESS_RATIO_PCT";
  }

  // 2. Notional & Coverage Ratio (RT34-07: exclude credit facility Interest / Debt Service / Fixed Charge Coverage Ratio!)
  if (
    /\b(?:hedge\s+ratio|notional\s+coverage)\b/i.test(l) ||
    (/\bcoverage\s+ratio\b/i.test(l) &&
      hasSheetHedgeContext &&
      !/\b(?:interest|debt\s+service|fixed\s+charge|ebitda|dividend|reserve|cash|collateral|asset)\s+coverage\s+ratio\b/i.test(l))
  ) {
    return "HEDGE_RATIO_PCT";
  }
  if (
    /\b(?:derivative\s+notional|hedging\s+instrument\s+notional|swap\s+notional|forward\s+notional)\b/i.test(l) ||
    (hasSheetHedgeContext && /\bnotional\s+(?:amount|principal|value)\b/i.test(l))
  ) {
    return "DERIV_NOTIONAL";
  }
  if (
    /\b(?:hedged\s+(?:exposure|item\s+notional|principal|forecasted\s+(?:exposure|cash\s*flows?)))\b/i.test(l) ||
    (hasSheetHedgeContext && /\bunderlying\s+(?:exposure|debt\s+notional)\b/i.test(l))
  ) {
    return "HEDGED_EXPOSURE";
  }

  // 3. Cash Flow Hedge Effective vs Ineffective Split (RT34-15: exclude percentage/ratio labels like "Hedge Ineffectiveness Ratio (%)"!)
  if (
    /\b(?:ineffective\s+portion|hedge\s+ineffectiveness|ineffectiveness\s+(?:gain|loss|recognized|in\s+p&l|to\s+p&l|in\s+earnings))\b/i.test(l) &&
    !/\b(?:ratio|pct|percent)\b|%/i.test(l)
  ) {
    if (sectionHint === "FAIR_VALUE" && /net\s+(?:fv|fair\s+value)/i.test(l)) return "FV_HEDGE_NET_PL";
    return "INEFFECTIVE_PORTION_PL";
  }
  if (
    /\b(?:effective\s+portion|effective\s+hedge\s+(?:gain|loss)|cash\s*flow\s+hedge\s+(?:gain|loss)\s+(?:in\s+)?oci|oci\s+effective\s+(?:gain|loss)|gain\/?\(?loss\)?\s+deferred\s+in\s+oci)\b/i.test(
      l,
    )
  ) {
    return "EFFECTIVE_PORTION_OCI";
  }

  // 4. Cash Flow Hedge AOCI Reserve Rollforward (RT34-07: require hedge/derivative context on generic AOCI lines!)
  const labelHasHedgeCtx = /\b(?:hedge|cash\s*flow\s+hedge|derivative|swap|forward|asc\s*815|ifrs\s*9)\b/i.test(l);
  const aociAllowed = hasSheetHedgeContext || labelHasHedgeCtx || sectionHint === "CASH_FLOW";
  if (aociAllowed) {
    if (/\b(?:beginning|opening)\s+(?:aoci|cash\s*flow\s+hedge\s+(?:aoci|reserve)|hedge\s+reserve)\b/i.test(l)) {
      return "BEG_AOCI";
    }
    if (/\b(?:reclassif(?:ication|ied)|amount\s+reclassified)\b/i.test(l) && /\b(?:earnings|p&l|income|aoci|oci|interest|revenue|cogs|profit)\b/i.test(l)) {
      return "RECLASS_TO_EARNINGS";
    }
    if (/\b(?:tax\s+effect|deferred\s+tax|income\s+tax)\b/i.test(l) && (/\b(?:aoci|oci|hedge|cash\s*flow)\b/i.test(l) || sectionHint === "CASH_FLOW")) {
      return "AOCI_TAX_EFFECT";
    }
    if (/\b(?:ending|closing)\s+(?:aoci|cash\s*flow\s+hedge\s+(?:aoci|reserve)|hedge\s+reserve)\b/i.test(l) && /\b(?:pre[\s-]*tax|gross|before\s+tax)\b/i.test(l)) {
      return "END_AOCI_PRETAX";
    }
    if (/\b(?:pre[\s-]*tax\s+(?:ending\s+)?(?:aoci|cash\s*flow\s+hedge\s+(?:aoci|reserve)))\b/i.test(l)) {
      return "END_AOCI_PRETAX";
    }
    if (/\b(?:ending|closing)\s+(?:aoci|cash\s*flow\s+hedge\s+(?:aoci|reserve)|hedge\s+reserve)\b/i.test(l)) {
      return "END_AOCI";
    }
  }

  // 5. Fair Value Hedge P&L & Basis Adjustment
  if (/\b(?:net\s+(?:fair\s*value|fv)\s+hedge\s+(?:p&l|impact|gain|loss|ineffectiveness)|fair\s*value\s+hedge\s+net\s+(?:p&l|impact))\b/i.test(l)) {
    return "FV_HEDGE_NET_PL";
  }
  if (/\b(?:cumulative\s+(?:fair\s*value|fv)?\s*(?:hedge\s+)?basis\s+adjustment)\b/i.test(l)) {
    return "CUM_BASIS_ADJ";
  }
  if (/\b(?:(?:fair\s*value|fv)\s+hedge\s+derivative\s+(?:gain|loss|mtm|change))\b/i.test(l)) {
    return "FV_HEDGE_DERIV_PL";
  }
  if (/\b(?:hedged\s+item\s+(?:fair\s*value|fv)\s+(?:basis\s+)?(?:adjustment|gain|loss)|(?:fair\s*value|fv)\s+hedge\s+basis\s+adjustment)\b/i.test(l)) {
    return "FV_HEDGE_ITEM_ADJ";
  }
  // RT34-18: Optional Unamortized Debt Issuance Costs / Discount / Premium on Hedged Debt
  if (/\b(?:unamortized\s+(?:debt\s+)?(?:issuance\s+costs?|discount|premium|financing\s+costs?))\b/i.test(l)) {
    return "UNAMORTIZED_DEBT_COSTS";
  }
  if (/\b(?:hedged\s+(?:item|debt)\s+(?:par|principal|carrying\s+amount\s+before|pre[\s-]*hedge\s+carrying)|par\s+value\s+of\s+hedged\s+debt)\b/i.test(l)) {
    return "HEDGED_ITEM_PAR";
  }
  if (/\b(?:(?:ending\s+|adjusted\s+)?hedged\s+(?:item|debt)\s+carrying\s+amount|carrying\s+amount\s+of\s+hedged\s+(?:item|debt))\b/i.test(l)) {
    return "HEDGED_ITEM_CARRYING";
  }

  // 6. Derivative & Hedged Item Fair Value Changes (Dollar-Offset / MTM)
  if (/\b(?:change\s+in\s+(?:fair\s*value|fv)\s+of\s+(?:hedging\s+instrument|derivative)|derivative\s+(?:mtm|fair\s*value|fv)\s+change|total\s+derivative\s+(?:mtm|gain|loss|fair\s*value\s+change)|hedging\s+instrument\s+(?:fv|fair\s*value)\s+change|swap\s+(?:mtm|fair\s*value)\s+change)\b/i.test(l)) {
    if (sectionHint === "FAIR_VALUE") return "FV_HEDGE_DERIV_PL";
    return "DERIV_FV_CHANGE";
  }
  if (/\b(?:change\s+in\s+(?:fair\s*value|fv)\s+of\s+hedged\s+item|hypothetical\s+derivative\s+(?:fv\s+)?change|hedged\s+item\s+(?:mtm|fair\s*value|fv)\s+change)\b/i.test(l)) {
    if (sectionHint === "FAIR_VALUE") return "FV_HEDGE_ITEM_ADJ";
    return "HEDGED_ITEM_FV_CHANGE";
  }

  // 7. ASC 210-20 Balance Sheet Netting (Assets & Liabilities!) & ASC 820 CVA/DVA
  if (/\b(?:gross\s+derivative\s+assets?|derivative\s+assets?\s*\(gross\)|fair\s+value\s+of\s+derivative\s+assets?)\b/i.test(l)) {
    return "GROSS_DERIV_ASSETS";
  }
  if (/\b(?:gross\s+derivative\s+liabilit(?:y|ies)|derivative\s+liabilit(?:y|ies)\s*\(gross\)|fair\s+value\s+of\s+derivative\s+liabilit(?:y|ies))\b/i.test(l)) {
    return "GROSS_DERIV_LIABILITIES";
  }
  if (/\b(?:master\s+netting\s+offset|gross\s+amounts?\s+offset|netting\s+agreement\s+offset)\b/i.test(l)) {
    return "MASTER_NETTING_OFFSET";
  }
  if (/\b(?:cash\s+collateral\s+(?:posted|pledged|paid))\b/i.test(l)) {
    return "CASH_COLLATERAL_POSTED";
  }
  if (/\b(?:cash\s+collateral\s+(?:received|held|offset))\b/i.test(l)) {
    return "CASH_COLLATERAL_HELD";
  }
  if (/\b(?:net\s+derivative\s+assets?|net\s+balance\s*sheet\s+derivative\s+assets?)\b/i.test(l)) {
    return "NET_DERIV_ASSETS";
  }
  if (/\b(?:net\s+derivative\s+liabilit(?:y|ies)|net\s+balance\s*sheet\s+derivative\s+liabilit(?:y|ies))\b/i.test(l)) {
    return "NET_DERIV_LIABILITIES";
  }
  if (/\b(?:net\s+derivative\s+(?:fair\s*value|fv|position|asset\s*\/?\s*\(?liability\)?))\b/i.test(l)) {
    return "NET_DERIV_FV";
  }
  if (/\b(?:pre[\s-]*cva|unadjusted\s+derivative\s+(?:fair\s*value|mtm)|risk[\s-]*free\s+(?:derivative\s+)?mtm)\b/i.test(l)) {
    return "PRE_CVA_MTM";
  }
  // RT34-15: Recognize combined CVA/DVA line before checking individual CVA/DVA
  if (
    (/\bcva\s*\/\s*dva\b|\bdva\s*\/\s*cva\b|\bcredit\s*\/\s*debit\s+valuation\s+adjustment\b|\b(?:cva|credit\s+valuation\s+adjustment)\s+(?:and|&)\s+(?:dva|debit\s+valuation\s+adjustment)\b/i.test(
      l,
    )) &&
    !/post[\s-]*cva|pre[\s-]*cva/i.test(l)
  ) {
    return "CVA_DVA_COMBINED";
  }
  if (/\b(?:credit\s+valuation\s+adjustment|cva)\b/i.test(l) && !/post[\s-]*cva|pre[\s-]*cva|dva/i.test(l)) {
    return "CVA_ADJ";
  }
  if (/\b(?:debit\s+valuation\s+adjustment|dva)\b/i.test(l) && !/post[\s-]*cva|pre[\s-]*cva|cva/i.test(l)) {
    return "DVA_ADJ";
  }
  if (/\b(?:post[\s-]*cva|adjusted\s+derivative\s+(?:fair\s*value|fv)|derivative\s+fair\s*value\s*\(asc\s*820\))\b/i.test(l)) {
    return "POST_CVA_FV";
  }

  return null;
}

// RT34-04: Row/series-level percent normalization (eliminates hard 2.5 cliff for >250% ratios!)
function normalizePercentValue(cell: ExtractedHedgeCell, rowMaxAbsUnformatted: number): number {
  if (cell.isPercentFmt) return cell.rawNumber;
  if (cell.isBpsLabel) return cell.rawNumber / 10_000;
  if (rowMaxAbsUnformatted >= 10) return cell.rawNumber / 100;
  if (cell.hasExplicitPctLabel && Math.abs(cell.rawNumber) >= 5) return cell.rawNumber / 100;
  return cell.rawNumber;
}

function extractSheetHedgeData(
  sheet: XlsxSheetModel,
  wbCurrency: string,
  wbScale: number,
): {
  sheetCurrency: string;
  sheetScale: number;
  standardLabel: string;
  isPureIfrs9: boolean;
  bannerSuggestsCumulative: boolean;
  periods: Array<{ col: number; label: string }>;
  seriesByCol: Map<number, Map<HedgeSeriesKey, ExtractedHedgeCell>>;
  rowMaxAbsUnformattedByKey: Map<HedgeSeriesKey, number>;
  errorCellsByCol: Map<number, Map<HedgeSeriesKey, { errCode: string; label: string; ref: HedgeCellRef }>>;
  hasAnchorSignal: boolean;
  signalCount: number;
} {
  let maxRow = 0;
  let maxCol = 0;
  const grid = new Map<string, XlsxCellModel>();
  let headerBannerText = sheet.name + " ";

  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    grid.set(`${cell.row}:${cell.col}`, cell);
    if (cell.row <= 4) {
      const s = getStringFromCell(cell);
      if (s) headerBannerText += s + " ";
    }
  }

  const sheetCurrency = detectCurrency(headerBannerText) ?? wbCurrency;
  const detectedScale = detectUnitScaleFromText(headerBannerText);
  const sheetScale = detectedScale !== 1 ? detectedScale : wbScale;

  // RT34-09: Distinguish pure IFRS 9 from IAS 39 and ASC 815!
  const mentionsIfrs9 = /\bifrs\s*9\b/i.test(headerBannerText);
  const mentionsIas39 = /\bias\s*39\b/i.test(headerBannerText);
  const mentionsAsc815 = /\basc\s*815\b/i.test(headerBannerText);
  const isPureIfrs9 = mentionsIfrs9 && !mentionsIas39 && !mentionsAsc815;
  const standardLabel = isPureIfrs9
    ? "IFRS 9"
    : mentionsIfrs9 && mentionsIas39
      ? "IFRS 9 / IAS 39"
      : mentionsIas39
        ? "IAS 39"
        : mentionsAsc815
          ? "ASC 815"
          : "ASC 815 / IFRS 9";
  const bannerSuggestsCumulative = /\bcumulative\s+dollar[\s-]*offset\b/i.test(headerBannerText);

  // RT34-07: Detect whether sheet title/banner explicitly indicates derivatives or hedge accounting
  const hasSheetHedgeContext =
    /\b(?:hedge|hedging|derivative|derivatives|swap|swaps|fx\s*forward|asc\s*815|ifrs\s*9|ias\s*39|cash\s*flow\s+hedge|fair\s*value\s+hedge|cva|dva|master\s+netting|asc\s*210)\b/i.test(
      headerBannerText,
    ) && !/\b(?:afs|available[\s-]*for[\s-]*sale|credit\s+facility|covenant\s+compliance)\b/i.test(headerBannerText);

  // Locate header row containing period/hedge columns
  let headerRow = -1;
  let periods: Array<{ col: number; label: string }> = [];
  for (let r = 1; r <= Math.min(maxRow, 15); r++) {
    const rowPeriods: Array<{ col: number; label: string }> = [];
    for (let c = 2; c <= Math.min(maxCol, 40); c++) {
      const cell = grid.get(`${r}:${c}`);
      if (!cell) continue;
      const num = getNumericFromCell(cell);
      const str = getStringFromCell(cell);
      if (num !== null && Number.isInteger(num) && num >= 1990 && num <= 2099 && !str) {
        rowPeriods.push({ col: c, label: `FY ${num}` });
      } else if (str && isLikelyPeriodOrEntityHeader(str)) {
        rowPeriods.push({ col: c, label: str });
      }
    }
    if (rowPeriods.length > periods.length) {
      periods = rowPeriods;
      headerRow = r;
    }
  }

  // Fallback: single-column numeric schedule without explicit period header
  if (periods.length === 0) {
    const colNumericCounts = new Map<number, number>();
    for (let r = 1; r <= Math.min(maxRow, 200); r++) {
      const lblCell = grid.get(`${r}:1`);
      if (!lblCell || !getStringFromCell(lblCell)) continue;
      for (let c = 2; c <= Math.min(maxCol, 20); c++) {
        const cell = grid.get(`${r}:${c}`);
        if (cell && (getNumericFromCell(cell) !== null || getCellErrorString(cell) !== null)) {
          colNumericCounts.set(c, (colNumericCounts.get(c) ?? 0) + 1);
        }
      }
    }
    let bestCol = -1;
    let bestCnt = 0;
    for (const [c, cnt] of colNumericCounts.entries()) {
      if (cnt > bestCnt) {
        bestCnt = cnt;
        bestCol = c;
      }
    }
    if (bestCol >= 2 && bestCnt >= 2) {
      const hCell = grid.get(`1:${bestCol}`) ?? grid.get(`2:${bestCol}`);
      const hStr = hCell ? getStringFromCell(hCell) : "";
      periods = [{ col: bestCol, label: hStr || "Current Period" }];
      headerRow = 1;
    }
  }

  const seriesByCol = new Map<number, Map<HedgeSeriesKey, ExtractedHedgeCell>>();
  const errorCellsByCol = new Map<number, Map<HedgeSeriesKey, { errCode: string; label: string; ref: HedgeCellRef }>>();
  const rowMaxAbsUnformattedByKey = new Map<HedgeSeriesKey, number>();
  const matchedKeys = new Set<HedgeSeriesKey>();
  let sectionHint: HedgeSectionHint = "DEFAULT";
  let hasExplicitHedgeAociContext = hasSheetHedgeContext;

  for (let r = Math.max(1, headerRow + 1); r <= Math.min(maxRow, 400); r++) {
    const c1 = grid.get(`${r}:1`);
    const c2 = grid.get(`${r}:2`);
    let label = c1 ? getStringFromCell(c1) : "";
    if (!label && c2 && !periods.some((p) => p.col === 2)) {
      label = getStringFromCell(c2);
    }
    if (!label) {
      // Blank spacer row preserves sectionHint!
      continue;
    }

    const hint = detectSectionHint(label);
    const hasNumericInRow = periods.some((p) => {
      const cell = grid.get(`${r}:${p.col}`);
      return cell && (getNumericFromCell(cell) !== null || getCellErrorString(cell) !== null);
    });

    if (hint && !hasNumericInRow) {
      sectionHint = hint;
      if (hint === "CASH_FLOW" || hint === "FAIR_VALUE" || hint === "EFFECTIVENESS") {
        hasExplicitHedgeAociContext = true;
      }
      continue;
    }

    const key = classifyHedgeLabel(label, sectionHint, hasExplicitHedgeAociContext);
    if (!key) {
      if (!hasNumericInRow && label.length <= 60) {
        sectionHint = "DEFAULT";
      }
      continue;
    }

    if (/\b(?:hedge|cash\s*flow\s+hedge|derivative|swap|forward)\b/i.test(label)) {
      hasExplicitHedgeAociContext = true;
    }

    const rowScale = detectUnitScaleFromText(label);
    const effScale = rowScale !== 1 ? rowScale : sheetScale;
    const isBpsLabel = /\b(?:bps|basis\s+points?)\b/i.test(label);
    const hasExplicitPctLabel = /\(%\)|\b(?:percent|pct)\b/i.test(label);
    // RT34-15: Match `Less ` without requiring a colon!
    const isExplicitDeduction = /^(?:less\b[:\s-]*|\(\s*less\s*\)|deduct\b[:\s-]*)/i.test(label.trim());

    for (const p of periods) {
      const cell = grid.get(`${r}:${p.col}`);
      if (!cell) continue;
      const errCode = getCellErrorString(cell);
      if (errCode) {
        let colErrs = errorCellsByCol.get(p.col);
        if (!colErrs) {
          colErrs = new Map();
          errorCellsByCol.set(p.col, colErrs);
        }
        colErrs.set(key, {
          errCode,
          label,
          ref: { sheet: sheet.name, address: cell.address, label },
        });
        matchedKeys.add(key);
        continue;
      }
      const num = getNumericFromCell(cell);
      if (num === null) continue;

      const pctFmt = isPercentFormatCode(cell.numFmt);
      const val = PCT_KEYS.has(key) ? num : num * effScale;

      if (PCT_KEYS.has(key) && !pctFmt && !isBpsLabel) {
        const prevMax = rowMaxAbsUnformattedByKey.get(key) ?? 0;
        if (Math.abs(num) > prevMax) rowMaxAbsUnformattedByKey.set(key, Math.abs(num));
      }

      let colMap = seriesByCol.get(p.col);
      if (!colMap) {
        colMap = new Map();
        seriesByCol.set(p.col, colMap);
      }
      if (!colMap.has(key)) {
        colMap.set(key, {
          value: val,
          rawNumber: num,
          scale: PCT_KEYS.has(key) ? 1 : effScale,
          isPercentFmt: pctFmt,
          isBpsLabel,
          hasExplicitPctLabel,
          isExplicitDeduction,
          label,
          ref: { sheet: sheet.name, address: cell.address, label },
        });
        matchedKeys.add(key);
      }
    }
  }

  let hasAnchorSignal = false;
  for (const k of matchedKeys) {
    if (STRICT_HEDGE_ANCHOR_KEYS.has(k)) {
      hasAnchorSignal = true;
      break;
    }
    if (AOCI_CONTEXT_KEYS.has(k) && hasExplicitHedgeAociContext) {
      hasAnchorSignal = true;
      break;
    }
  }

  return {
    sheetCurrency,
    sheetScale,
    standardLabel,
    isPureIfrs9,
    bannerSuggestsCumulative,
    periods,
    seriesByCol,
    rowMaxAbsUnformattedByKey,
    errorCellsByCol,
    hasAnchorSignal,
    signalCount: matchedKeys.size,
  };
}

/**
 * Run institutional ASC 815 / IFRS 9 Derivatives, Hedge Effectiveness, Cash Flow AOCI, Fair Value Basis & CVA Audit.
 */
export function runHedgeAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: HedgeAuditOptions = {},
): HedgeAuditReport {
  const evaluatedAtIso = new Date().toISOString();
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "unknown";
  const hasExplicitMateriality =
    typeof options.materiality === "number" && Number.isFinite(options.materiality) && options.materiality >= 0;
  const materiality = hasExplicitMateriality ? options.materiality! : 1;

  if (!input.xlsxModel || input.xlsxModel.sheets.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      currency: "USD",
      overallStatus: "INCOMPLETE",
      metrics: { standardLabel: "ASC 815 / IFRS 9", periodCount: 0 },
      schedule: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["Load an Excel (.xlsx/.csv) ASC 815 / IFRS 9 derivatives & hedge accounting schedule to run this audit."],
    };
  }

  const wb = input.xlsxModel;
  // RT34-03: Populate BOTH workbook-level fallback currency AND workbook-level unit scale (`wbScale`)!
  let wbCurrency = "USD";
  let wbCurrencyFound = false;
  let wbScale = 1;
  for (const sh of wb.sheets) {
    const sample: string[] = [sh.name];
    for (const c of sh.cells.values()) {
      if (c.row <= 4) {
        const s = getStringFromCell(c);
        if (s) sample.push(s);
      }
    }
    const txt = sample.join(" ");
    if (!wbCurrencyFound) {
      const ccy = detectCurrency(txt);
      if (ccy) {
        wbCurrency = ccy;
        wbCurrencyFound = true;
      }
    }
    if (wbScale === 1) {
      const sc = detectUnitScaleFromText(txt);
      if (sc !== 1) wbScale = sc;
    }
    if (wbCurrencyFound && wbScale !== 1) break;
  }

  const checks: HedgeAuditCheck[] = [];
  const warnings: string[] = [];
  const schedule: HedgePeriodSnapshot[] = [];
  let checkSeq = 0;

  const pushCheck = (c: Omit<HedgeAuditCheck, "id">) => {
    checkSeq += 1;
    checks.push({ id: `HDG-${checkSeq}`, ...c });
  };

  // RT34-16: Keep first/dominant currency instead of overwriting with last sheet, and warn on mixed currencies!
  let primaryCurrency: string | null = null;
  const seenCurrencies = new Set<string>();
  let primaryStandard = "ASC 815 / IFRS 9";
  let anySheetMatched = false;

  for (const sheet of wb.sheets) {
    if (/^_Crossfoot_/i.test(sheet.name)) continue;
    const ext = extractSheetHedgeData(sheet, wbCurrency, wbScale);
    if (!ext.hasAnchorSignal || ext.signalCount < 2) continue;

    anySheetMatched = true;
    if (primaryCurrency === null) primaryCurrency = ext.sheetCurrency;
    seenCurrencies.add(ext.sheetCurrency);
    if (primaryStandard === "ASC 815 / IFRS 9" && ext.standardLabel !== "ASC 815 / IFRS 9") {
      primaryStandard = ext.standardLabel;
    }

    const ccy = ext.sheetCurrency;
    // RT34-14: Respect explicit caller materiality (with tiny FP guard) instead of imposing $10M floor on "in billions"!
    const moneyTol = hasExplicitMateriality
      ? Math.max(materiality, 1e-6 * ext.sheetScale)
      : Math.max(1, ext.sheetScale * 0.01);
    const pctTol = 0.0025; // 25 bps tolerance for reported ratios
    const effMethod = options.effectivenessMethod ?? (ext.bannerSuggestsCumulative ? "cumulative" : "period");

    const effRowMax = ext.rowMaxAbsUnformattedByKey.get("EFFECTIVENESS_RATIO_PCT") ?? 0;
    const hdgRowMax = ext.rowMaxAbsUnformattedByKey.get("HEDGE_RATIO_PCT") ?? 0;

    // RT34-01 & RT34-08: Track parsed pure temporal periods with both Pre-Tax & Net AOCI balances!
    const sheetAociTimeline: Array<{
      period: string;
      parsed: ParsedTemporalPeriod;
      beg?: ExtractedHedgeCell;
      endPreTax?: ExtractedHedgeCell;
      endNet?: ExtractedHedgeCell;
      rollsToPreTax: boolean;
    }> = [];

    // For cumulative effectiveness mode, collect ordered temporal ΔDeriv & ΔHedgedItem
    let cumDerivSum = 0;
    let cumHedgedSum = 0;

    for (let idx = 0; idx < ext.periods.length; idx++) {
      const pInfo = ext.periods[idx]!;
      const col = pInfo.col;
      const period = pInfo.label;
      const m = ext.seriesByCol.get(col) ?? new Map<HedgeSeriesKey, ExtractedHedgeCell>();
      const errs = ext.errorCellsByCol.get(col) ?? new Map<HedgeSeriesKey, { errCode: string; label: string; ref: HedgeCellRef }>();

      if (m.size === 0 && errs.size === 0) continue;

      for (const [, eInfo] of errs.entries()) {
        pushCheck({
          kind: "HEDGE_EVAL_ERROR",
          sheet: sheet.name,
          period,
          title: `Formula Error on ${eInfo.label} (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "Finite numeric value",
          formattedActual: eInfo.errCode,
          detail: `Cell ${sheet.name}!${eInfo.ref.address} ("${eInfo.label}") evaluated to Excel error ${eInfo.errCode}.`,
          refs: [eInfo.ref],
        });
      }

      const hasErr = (...keys: HedgeSeriesKey[]) => keys.some((k) => errs.has(k));

      const snapRefs: HedgeCellRef[] = [];
      for (const v of m.values()) snapRefs.push(v.ref);

      const effRatioRaw = m.get("EFFECTIVENESS_RATIO_PCT");
      const effRatioNorm = effRatioRaw ? normalizePercentValue(effRatioRaw, effRowMax) : undefined;
      const hedgeRatioRaw = m.get("HEDGE_RATIO_PCT");
      const hedgeRatioNorm = hedgeRatioRaw ? normalizePercentValue(hedgeRatioRaw, hdgRowMax) : undefined;

      const snap: HedgePeriodSnapshot = {
        sheet: sheet.name,
        currency: ccy,
        period,
        periodIndex: schedule.length,
        derivNotional: m.get("DERIV_NOTIONAL")?.value,
        hedgedExposure: m.get("HEDGED_EXPOSURE")?.value,
        hedgeRatioPct: hedgeRatioNorm,
        derivFvChange: m.get("DERIV_FV_CHANGE")?.value,
        hedgedItemFvChange: m.get("HEDGED_ITEM_FV_CHANGE")?.value,
        effectivenessRatioPct: effRatioNorm,
        effectivePortionOci: m.get("EFFECTIVE_PORTION_OCI")?.value,
        ineffectivePortionPl: m.get("INEFFECTIVE_PORTION_PL")?.value,
        begAoci: m.get("BEG_AOCI")?.value,
        reclassToEarnings: m.get("RECLASS_TO_EARNINGS")?.value,
        aociTaxEffect: m.get("AOCI_TAX_EFFECT")?.value,
        endAociPreTax: m.get("END_AOCI_PRETAX")?.value,
        endAoci: m.get("END_AOCI")?.value,
        fvHedgeDerivPl: m.get("FV_HEDGE_DERIV_PL")?.value,
        fvHedgeItemAdj: m.get("FV_HEDGE_ITEM_ADJ")?.value,
        fvHedgeNetPl: m.get("FV_HEDGE_NET_PL")?.value,
        hedgedItemPar: m.get("HEDGED_ITEM_PAR")?.value,
        unamortizedDebtCosts: m.get("UNAMORTIZED_DEBT_COSTS")?.value,
        cumBasisAdj: m.get("CUM_BASIS_ADJ")?.value,
        hedgedItemCarrying: m.get("HEDGED_ITEM_CARRYING")?.value,
        grossDerivAssets: m.get("GROSS_DERIV_ASSETS")?.value,
        grossDerivLiabilities: m.get("GROSS_DERIV_LIABILITIES")?.value,
        masterNettingOffset: m.get("MASTER_NETTING_OFFSET")?.value,
        cashCollateralHeld: m.get("CASH_COLLATERAL_HELD")?.value,
        cashCollateralPosted: m.get("CASH_COLLATERAL_POSTED")?.value,
        netDerivAssets: m.get("NET_DERIV_ASSETS")?.value,
        netDerivLiabilities: m.get("NET_DERIV_LIABILITIES")?.value,
        netDerivFv: m.get("NET_DERIV_FV")?.value,
        preCvaMtm: m.get("PRE_CVA_MTM")?.value,
        cvaAdj: m.get("CVA_ADJ")?.value,
        dvaAdj: m.get("DVA_ADJ")?.value,
        cvaDvaCombined: m.get("CVA_DVA_COMBINED")?.value,
        postCvaFv: m.get("POST_CVA_FV")?.value,
        refs: snapRefs,
      };
      schedule.push(snap);

      const parsedPeriod = parsePureTemporalPeriod(period);
      if (parsedPeriod) {
        const endPre = m.get("END_AOCI_PRETAX");
        const endNet = m.get("END_AOCI");
        sheetAociTimeline.push({
          period,
          parsed: parsedPeriod,
          beg: m.get("BEG_AOCI"),
          endPreTax: endPre,
          endNet,
          rollsToPreTax: Boolean(endPre),
        });
      }

      // ── CHECK 1: Hedge Effectiveness Ratio & Corridor (ASC 815-20-25 / IAS 39 / IFRS 9) ──
      const dFv = m.get("DERIV_FV_CHANGE");
      const hFv = m.get("HEDGED_ITEM_FV_CHANGE");
      if (!hasErr("DERIV_FV_CHANGE", "HEDGED_ITEM_FV_CHANGE", "EFFECTIVENESS_RATIO_PCT")) {
        if (dFv && hFv) {
          const effDeriv = effMethod === "cumulative" ? (cumDerivSum += dFv.value) : dFv.value;
          const effHedged = effMethod === "cumulative" ? (cumHedgedSum += hFv.value) : hFv.value;
          const refs = [dFv.ref, hFv.ref, ...(effRatioRaw ? [effRatioRaw.ref] : [])];

          if (Math.abs(effHedged) > 1e-9) {
            const expectedRatio = -effDeriv / effHedged;

            // 1a. Verify reported ratio matches -ΔFV(Deriv)/ΔFV(HedgedItem)
            if (effRatioRaw && effRatioNorm !== undefined) {
              const diff = Math.abs(effRatioNorm - expectedRatio);
              pushCheck({
                kind: "HEDGE_EFFECTIVENESS_PROOF",
                sheet: sheet.name,
                period,
                title:
                  diff <= pctTol
                    ? `Dollar-Offset Effectiveness Ratio Proof (${period})`
                    : `Dollar-Offset Effectiveness Ratio Break (${period})`,
                status: diff <= pctTol ? "PASS" : "FAIL",
                severity: diff <= pctTol ? "GREEN" : "RED",
                expectedValue: expectedRatio,
                actualValue: effRatioNorm,
                formattedExpected: fmtPct(expectedRatio),
                formattedActual: fmtPct(effRatioNorm),
                detail:
                  diff <= pctTol
                    ? `Reported effectiveness ratio ${fmtPct(effRatioNorm)} matches ${effMethod === "cumulative" ? "cumulative " : ""}-ΔFV(Derivative) / ΔFV(Hedged Item) = ${fmtPct(expectedRatio)}.`
                    : `Reported effectiveness ratio ${fmtPct(effRatioNorm)} diverges from ${effMethod === "cumulative" ? "cumulative " : ""}-ΔFV(Derivative) / ΔFV(Hedged Item) = ${fmtPct(expectedRatio)} by ${fmtPct(diff)}.`,
                refs,
              });
            }

            // 1b. Corridor & directional offset check (RT34-09: pure IFRS 9 emits AMBER watch outside 80%-125%, while ASC 815 / IAS 39 enforce bright-line FAIL!)
            if (expectedRatio < 0) {
              pushCheck({
                kind: "HEDGE_EFFECTIVENESS_PROOF",
                sheet: sheet.name,
                period,
                title: `Non-Offsetting Hedge Direction Failure (${period})`,
                status: "FAIL",
                severity: "RED",
                expectedValue: 1.0,
                actualValue: expectedRatio,
                formattedExpected: "Opposite signs (offsetting economic relationship)",
                formattedActual: fmtPct(expectedRatio),
                detail: `Derivative MTM (${fmtCurrency(effDeriv, ccy)}) and Hedged Item FV change (${fmtCurrency(effHedged, ccy)}) moved in the SAME direction (ratio ${fmtPct(expectedRatio)} < 0%). Hedge fails ${ext.isPureIfrs9 ? "IFRS 9.6.4.1(c) economic relationship" : "ASC 815-20-25 offset"} requirement.`,
                refs,
              });
            } else if (expectedRatio < 0.8 - 1e-6 || expectedRatio > 1.25 + 1e-6) {
              if (ext.isPureIfrs9) {
                pushCheck({
                  kind: "HEDGE_EFFECTIVENESS_PROOF",
                  sheet: sheet.name,
                  period,
                  title: `IFRS 9 Hedge Ratio Rebalancing / Economic Relationship Watch (${period})`,
                  status: "WARNING",
                  severity: "AMBER",
                  expectedValue: 1.0,
                  actualValue: expectedRatio,
                  formattedExpected: "80.00% – 125.00% reference band (IFRS 9 has no bright-line cliff)",
                  formattedActual: fmtPct(expectedRatio),
                  detail: `Computed dollar-offset ratio ${fmtPct(expectedRatio)} falls outside 80%–125%; under IFRS 9.6.4.1(c) there is no bright-line discontinuation cliff, but evaluate hedge ratio rebalancing under IFRS 9.6.5.5 and recognize ineffectiveness in P&L.`,
                  refs,
                });
              } else {
                pushCheck({
                  kind: "HEDGE_EFFECTIVENESS_PROOF",
                  sheet: sheet.name,
                  period,
                  title: `ASC 815 80%–125% Bright-Line Effectiveness Failure (${period})`,
                  status: "FAIL",
                  severity: "RED",
                  expectedValue: 1.0,
                  actualValue: expectedRatio,
                  formattedExpected: "80.00% – 125.00%",
                  formattedActual: fmtPct(expectedRatio),
                  detail: `Computed dollar-offset ratio ${fmtPct(expectedRatio)} falls OUTSIDE the ${ext.standardLabel} 80%–125% highly effective corridor; hedge accounting must be discontinued prospectively.`,
                  refs,
                });
              }
            } else if (expectedRatio < 0.85 || expectedRatio > 1.2) {
              pushCheck({
                kind: "HEDGE_EFFECTIVENESS_PROOF",
                sheet: sheet.name,
                period,
                title: `Narrow Hedge Effectiveness Margin Watch (${period})`,
                status: "WARNING",
                severity: "AMBER",
                expectedValue: 1.0,
                actualValue: expectedRatio,
                formattedExpected: "85.00% – 120.00% comfortable band",
                formattedActual: fmtPct(expectedRatio),
                detail: `Dollar-offset ratio ${fmtPct(expectedRatio)} is inside 80%–125% but within 500 bps of the 80%/125% threshold.`,
                refs,
              });
            } else {
              pushCheck({
                kind: "HEDGE_EFFECTIVENESS_PROOF",
                sheet: sheet.name,
                period,
                title: `${ext.isPureIfrs9 ? "IFRS 9 Economic Relationship Offset Check" : "ASC 815 80%–125% Highly Effective Corridor"} (${period})`,
                status: "PASS",
                severity: "GREEN",
                expectedValue: 1.0,
                actualValue: expectedRatio,
                formattedExpected: "80.00% – 125.00%",
                formattedActual: fmtPct(expectedRatio),
                detail: `Dollar-offset ratio ${fmtPct(expectedRatio)} demonstrates strong offsetting effectiveness.`,
                refs,
              });
            }
          } else if (Math.abs(effDeriv) > moneyTol) {
            // RT34-02: Zero hedged-item FV change with material derivative MTM -> unhedged / infinite ratio FAIL!
            pushCheck({
              kind: "HEDGE_EFFECTIVENESS_PROOF",
              sheet: sheet.name,
              period,
              title: `Zero Hedged-Item Offset Failure (${period})`,
              status: "FAIL",
              severity: "RED",
              expectedValue: 0,
              actualValue: effDeriv,
              formattedExpected: "Offsetting ΔFV(Hedged Item) != 0",
              formattedActual: `ΔDeriv ${fmtCurrency(effDeriv, ccy)} vs ΔHedgedItem $0.00`,
              detail: `Hedging instrument moved by ${fmtCurrency(effDeriv, ccy)} while Hedged Item fair value change was 0 (undefined/infinite dollar-offset ratio). Fails ${ext.standardLabel} offset requirement.`,
              refs,
            });
          }
        } else if (effRatioRaw && effRatioNorm !== undefined) {
          const refs = [effRatioRaw.ref];
          if (effRatioNorm < 0) {
            pushCheck({
              kind: "HEDGE_EFFECTIVENESS_PROOF",
              sheet: sheet.name,
              period,
              title: `Non-Offsetting Hedge Direction Failure (${period})`,
              status: "FAIL",
              severity: "RED",
              expectedValue: 1.0,
              actualValue: effRatioNorm,
              formattedExpected: "Positive offsetting ratio",
              formattedActual: fmtPct(effRatioNorm),
              detail: `Reported hedge effectiveness ratio ${fmtPct(effRatioNorm)} is negative (non-offsetting).`,
              refs,
            });
          } else if (effRatioNorm < 0.8 - 1e-6 || effRatioNorm > 1.25 + 1e-6) {
            pushCheck({
              kind: "HEDGE_EFFECTIVENESS_PROOF",
              sheet: sheet.name,
              period,
              title: ext.isPureIfrs9
                ? `IFRS 9 Hedge Ratio Rebalancing / Economic Relationship Watch (${period})`
                : `ASC 815 80%–125% Bright-Line Effectiveness Failure (${period})`,
              status: ext.isPureIfrs9 ? "WARNING" : "FAIL",
              severity: ext.isPureIfrs9 ? "AMBER" : "RED",
              expectedValue: 1.0,
              actualValue: effRatioNorm,
              formattedExpected: "80.00% – 125.00%",
              formattedActual: fmtPct(effRatioNorm),
              detail: ext.isPureIfrs9
                ? `Reported ratio ${fmtPct(effRatioNorm)} is outside 80%–125%; review IFRS 9.6.5.5 hedge ratio rebalancing.`
                : `Reported hedge effectiveness ratio ${fmtPct(effRatioNorm)} breaches the 80%–125% highly effective corridor.`,
              refs,
            });
          } else if (effRatioNorm < 0.85 || effRatioNorm > 1.2) {
            pushCheck({
              kind: "HEDGE_EFFECTIVENESS_PROOF",
              sheet: sheet.name,
              period,
              title: `Narrow Hedge Effectiveness Margin Watch (${period})`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: 1.0,
              actualValue: effRatioNorm,
              formattedExpected: "85.00% – 120.00% comfortable band",
              formattedActual: fmtPct(effRatioNorm),
              detail: `Reported hedge effectiveness ratio ${fmtPct(effRatioNorm)} is close to the 80%–125% boundary.`,
              refs,
            });
          } else {
            pushCheck({
              kind: "HEDGE_EFFECTIVENESS_PROOF",
              sheet: sheet.name,
              period,
              title: `${ext.isPureIfrs9 ? "IFRS 9 Economic Relationship Offset Check" : "ASC 815 80%–125% Highly Effective Corridor"} (${period})`,
              status: "PASS",
              severity: "GREEN",
              expectedValue: 1.0,
              actualValue: effRatioNorm,
              formattedExpected: "80.00% – 125.00%",
              formattedActual: fmtPct(effRatioNorm),
              detail: `Reported hedge effectiveness ratio ${fmtPct(effRatioNorm)} qualifies within 80%–125%.`,
              refs,
            });
          }
        }
      }

      // ── CHECK 2: Cash Flow Hedge Effective/Ineffective Split & Lesser-Of Rule (ASC 815-30-35-3) ──
      const effOci = m.get("EFFECTIVE_PORTION_OCI");
      const ineffPl = m.get("INEFFECTIVE_PORTION_PL");
      if (!hasErr("DERIV_FV_CHANGE", "EFFECTIVE_PORTION_OCI", "INEFFECTIVE_PORTION_PL")) {
        if (dFv && effOci && ineffPl) {
          const sumSplit = effOci.value + ineffPl.value;
          const diff = Math.abs(sumSplit - dFv.value);
          const refs = [dFv.ref, effOci.ref, ineffPl.ref];
          pushCheck({
            kind: "HEDGE_CASH_FLOW_SPLIT_PROOF",
            sheet: sheet.name,
            period,
            title:
              diff <= moneyTol
                ? `Cash Flow Hedge MTM Split (OCI + P&L = ΔDerivative) (${period})`
                : `Cash Flow Hedge MTM Split Plug (${period})`,
            status: diff <= moneyTol ? "PASS" : "FAIL",
            severity: diff <= moneyTol ? "GREEN" : "RED",
            expectedValue: dFv.value,
            actualValue: sumSplit,
            formattedExpected: fmtCurrency(dFv.value, ccy),
            formattedActual: fmtCurrency(sumSplit, ccy),
            detail:
              diff <= moneyTol
                ? `Effective OCI (${fmtCurrency(effOci.value, ccy)}) + Ineffective P&L (${fmtCurrency(ineffPl.value, ccy)}) ties to Total Derivative MTM Change (${fmtCurrency(dFv.value, ccy)}).`
                : `Effective OCI (${fmtCurrency(effOci.value, ccy)}) + Ineffective P&L (${fmtCurrency(ineffPl.value, ccy)}) = ${fmtCurrency(sumSplit, ccy)}, diverging from Total Derivative MTM (${fmtCurrency(dFv.value, ccy)}) by ${fmtCurrency(diff, ccy)}.`,
            refs,
          });
        }
      }

      // RT34-02: Enforce ASC 815-30-35-3 Lesser-Of Rule ALSO when same-sign (non-offsetting) or ΔHedgedItem === 0 (expectedEffective = 0, expectedIneffective = ΔDeriv)!
      if (!hasErr("DERIV_FV_CHANGE", "HEDGED_ITEM_FV_CHANGE", "EFFECTIVE_PORTION_OCI", "INEFFECTIVE_PORTION_PL")) {
        if (dFv && hFv && (effOci || ineffPl)) {
          const isOppositeSign = dFv.value * hFv.value < 0;
          const shouldRunLesserOf = isOppositeSign || Math.abs(dFv.value) > moneyTol;
          if (shouldRunLesserOf) {
            const expectedEffective = isOppositeSign
              ? Math.sign(dFv.value) * Math.min(Math.abs(dFv.value), Math.abs(hFv.value))
              : 0;
            const expectedIneffective = dFv.value - expectedEffective;

            if (effOci) {
              const diffEff = Math.abs(effOci.value - expectedEffective);
              const refs = [dFv.ref, hFv.ref, effOci.ref];
              pushCheck({
                kind: "HEDGE_CASH_FLOW_SPLIT_PROOF",
                sheet: sheet.name,
                period,
                title:
                  diffEff <= moneyTol
                    ? `ASC 815-30-35-3 Lesser-Of Effective OCI Rule (${period})`
                    : `ASC 815-30-35-3 Lesser-Of Effective OCI Violation (${period})`,
                status: diffEff <= moneyTol ? "PASS" : "FAIL",
                severity: diffEff <= moneyTol ? "GREEN" : "RED",
                expectedValue: expectedEffective,
                actualValue: effOci.value,
                formattedExpected: fmtCurrency(expectedEffective, ccy),
                formattedActual: fmtCurrency(effOci.value, ccy),
                detail:
                  diffEff <= moneyTol
                    ? `Effective OCI (${fmtCurrency(effOci.value, ccy)}) equals ASC 815-30-35-3 allowed deferral ${fmtCurrency(expectedEffective, ccy)}.`
                    : isOppositeSign
                      ? `Under ASC 815-30-35-3, OCI deferral is capped at lesser of |ΔDeriv| (${fmtCurrency(Math.abs(dFv.value), ccy)}) and |ΔHedgedItem| (${fmtCurrency(Math.abs(hFv.value), ccy)}) = ${fmtCurrency(expectedEffective, ccy)}, but schedule deferred ${fmtCurrency(effOci.value, ccy)}.`
                      : `Derivative MTM (${fmtCurrency(dFv.value, ccy)}) and Hedged Item FV change (${fmtCurrency(hFv.value, ccy)}) do NOT offset; ASC 815-30-35-3 allows $0.00 OCI deferral, but schedule deferred ${fmtCurrency(effOci.value, ccy)}.`,
                refs,
              });
            }
            if (ineffPl) {
              const diffIneff = Math.abs(ineffPl.value - expectedIneffective);
              const refs = [dFv.ref, hFv.ref, ineffPl.ref];
              pushCheck({
                kind: "HEDGE_CASH_FLOW_SPLIT_PROOF",
                sheet: sheet.name,
                period,
                title:
                  diffIneff <= moneyTol
                    ? `Cash Flow Hedge Ineffectiveness P&L Proof (${period})`
                    : `Cash Flow Hedge Ineffectiveness P&L Mismatch (${period})`,
                status: diffIneff <= moneyTol ? "PASS" : "FAIL",
                severity: diffIneff <= moneyTol ? "GREEN" : "RED",
                expectedValue: expectedIneffective,
                actualValue: ineffPl.value,
                formattedExpected: fmtCurrency(expectedIneffective, ccy),
                formattedActual: fmtCurrency(ineffPl.value, ccy),
                detail:
                  diffIneff <= moneyTol
                    ? `Ineffectiveness recognized in P&L (${fmtCurrency(ineffPl.value, ccy)}) matches ΔDeriv - Effective OCI = ${fmtCurrency(expectedIneffective, ccy)}.`
                    : `Expected P&L ineffectiveness is ${fmtCurrency(expectedIneffective, ccy)}, but schedule recorded ${fmtCurrency(ineffPl.value, ccy)}.`,
                refs,
              });
            }
          }
        }
      }

      // ── CHECK 3: Cash Flow Hedge AOCI Reserve Rollforward & Deferred Tax Proof (ASC 815-30-35) ──
      const begAoci = m.get("BEG_AOCI");
      const reclass = m.get("RECLASS_TO_EARNINGS");
      const aociTax = m.get("AOCI_TAX_EFFECT");
      const endAociPreTax = m.get("END_AOCI_PRETAX");
      const endAoci = m.get("END_AOCI");

      if (!hasErr("BEG_AOCI", "EFFECTIVE_PORTION_OCI", "RECLASS_TO_EARNINGS", "AOCI_TAX_EFFECT", "END_AOCI_PRETAX", "END_AOCI")) {
        const reclassSigned = reclass
          ? reclass.isExplicitDeduction && reclass.value > 0
            ? -reclass.value
            : reclass.value
          : 0;
        // RT34-15: Also honor `Less:` deduction convention on AOCI Tax Effect!
        const taxSigned = aociTax
          ? aociTax.isExplicitDeduction && aociTax.value > 0
            ? -aociTax.value
            : aociTax.value
          : 0;

        if (begAoci && (endAoci || endAociPreTax) && (effOci || reclass)) {
          const effVal = effOci ? effOci.value : 0;

          if (endAociPreTax) {
            const expectedPreTax = begAoci.value + effVal + reclassSigned;
            const diff = Math.abs(endAociPreTax.value - expectedPreTax);
            const refs = [begAoci.ref, ...(effOci ? [effOci.ref] : []), ...(reclass ? [reclass.ref] : []), endAociPreTax.ref];
            pushCheck({
              kind: "HEDGE_AOCI_ROLLFORWARD_PROOF",
              sheet: sheet.name,
              period,
              title: diff <= moneyTol ? `AOCI Cash Flow Hedge Pre-Tax Rollforward (${period})` : `AOCI Cash Flow Hedge Pre-Tax Rollforward Break (${period})`,
              status: diff <= moneyTol ? "PASS" : "FAIL",
              severity: diff <= moneyTol ? "GREEN" : "RED",
              expectedValue: expectedPreTax,
              actualValue: endAociPreTax.value,
              formattedExpected: fmtCurrency(expectedPreTax, ccy),
              formattedActual: fmtCurrency(endAociPreTax.value, ccy),
              detail:
                diff <= moneyTol
                  ? `Beg AOCI (${fmtCurrency(begAoci.value, ccy)}) + Effective OCI (${fmtCurrency(effVal, ccy)}) + Reclass (${fmtCurrency(reclassSigned, ccy)}) = ${fmtCurrency(expectedPreTax, ccy)} ties to Ending Pre-Tax AOCI.`
                  : `Expected Ending Pre-Tax AOCI ${fmtCurrency(expectedPreTax, ccy)}, but schedule reports ${fmtCurrency(endAociPreTax.value, ccy)} (variance ${fmtCurrency(diff, ccy)}).`,
              refs,
            });
          } else if (endAoci) {
            const expectedEnd = begAoci.value + effVal + reclassSigned + taxSigned;
            const diff = Math.abs(endAoci.value - expectedEnd);
            const refs = [
              begAoci.ref,
              ...(effOci ? [effOci.ref] : []),
              ...(reclass ? [reclass.ref] : []),
              ...(aociTax ? [aociTax.ref] : []),
              endAoci.ref,
            ];
            pushCheck({
              kind: "HEDGE_AOCI_ROLLFORWARD_PROOF",
              sheet: sheet.name,
              period,
              title: diff <= moneyTol ? `AOCI Cash Flow Hedge Rollforward (${period})` : `AOCI Cash Flow Hedge Rollforward Break (${period})`,
              status: diff <= moneyTol ? "PASS" : "FAIL",
              severity: diff <= moneyTol ? "GREEN" : "RED",
              expectedValue: expectedEnd,
              actualValue: endAoci.value,
              formattedExpected: fmtCurrency(expectedEnd, ccy),
              formattedActual: fmtCurrency(endAoci.value, ccy),
              detail:
                diff <= moneyTol
                  ? `Beg AOCI (${fmtCurrency(begAoci.value, ccy)}) + Effective OCI (${fmtCurrency(effVal, ccy)}) + Reclass (${fmtCurrency(reclassSigned, ccy)})${aociTax ? ` + Tax (${fmtCurrency(taxSigned, ccy)})` : ""} = ${fmtCurrency(expectedEnd, ccy)} ties to Ending AOCI.`
                  : `Expected Ending AOCI ${fmtCurrency(expectedEnd, ccy)}, but schedule reports ${fmtCurrency(endAoci.value, ccy)} (variance ${fmtCurrency(diff, ccy)}).`,
              refs,
            });
          }
        }

        // Pre-Tax to Net-of-Tax AOCI tie-out & deferred tax sign/rate sanity
        if (endAociPreTax && aociTax && endAoci) {
          const expectedNet = endAociPreTax.value + taxSigned;
          const diffNet = Math.abs(endAoci.value - expectedNet);
          const refs = [endAociPreTax.ref, aociTax.ref, endAoci.ref];
          pushCheck({
            kind: "HEDGE_AOCI_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: diffNet <= moneyTol ? `AOCI Pre-Tax to Net-of-Tax Tie-Out (${period})` : `AOCI Pre-Tax to Net-of-Tax Break (${period})`,
            status: diffNet <= moneyTol ? "PASS" : "FAIL",
            severity: diffNet <= moneyTol ? "GREEN" : "RED",
            expectedValue: expectedNet,
            actualValue: endAoci.value,
            formattedExpected: fmtCurrency(expectedNet, ccy),
            formattedActual: fmtCurrency(endAoci.value, ccy),
            detail:
              diffNet <= moneyTol
                ? `Pre-Tax AOCI (${fmtCurrency(endAociPreTax.value, ccy)}) + Deferred Tax (${fmtCurrency(taxSigned, ccy)}) ties to Net-of-Tax Ending AOCI (${fmtCurrency(endAoci.value, ccy)}).`
                : `Pre-Tax AOCI + Tax = ${fmtCurrency(expectedNet, ccy)}, diverging from Net Ending AOCI (${fmtCurrency(endAoci.value, ccy)}) by ${fmtCurrency(diffNet, ccy)}.`,
            refs,
          });

          if (Math.abs(endAociPreTax.value) > moneyTol && Math.abs(taxSigned) > moneyTol) {
            if (endAociPreTax.value * taxSigned > 0) {
              pushCheck({
                kind: "HEDGE_AOCI_ROLLFORWARD_PROOF",
                sheet: sheet.name,
                period,
                title: `AOCI Deferred Tax Wrong Sign (${period})`,
                status: "FAIL",
                severity: "RED",
                expectedValue: -Math.abs(taxSigned) * Math.sign(endAociPreTax.value),
                actualValue: taxSigned,
                formattedExpected: `Opposite sign to Pre-Tax AOCI (${fmtCurrency(endAociPreTax.value, ccy)})`,
                formattedActual: fmtCurrency(taxSigned, ccy),
                detail: `Deferred tax on AOCI (${fmtCurrency(taxSigned, ccy)}) has the SAME sign as Pre-Tax AOCI (${fmtCurrency(endAociPreTax.value, ccy)}); tax effect must reduce pre-tax AOCI magnitude.`,
                refs: [endAociPreTax.ref, aociTax.ref],
              });
            } else {
              const impliedTaxRate = Math.abs(taxSigned / endAociPreTax.value);
              if (impliedTaxRate > 0.5) {
                pushCheck({
                  kind: "HEDGE_AOCI_ROLLFORWARD_PROOF",
                  sheet: sheet.name,
                  period,
                  title: `Elevated AOCI Implied Deferred Tax Rate (${period})`,
                  status: "WARNING",
                  severity: "AMBER",
                  expectedValue: 0.25,
                  actualValue: impliedTaxRate,
                  formattedExpected: "0.00% – 50.00%",
                  formattedActual: fmtPct(impliedTaxRate),
                  detail: `Implied AOCI deferred tax rate ${fmtPct(impliedTaxRate)} exceeds 50%; verify statutory tax rate or stranded tax effects (ASU 2018-02).`,
                  refs: [endAociPreTax.ref, aociTax.ref],
                });
              }
            }
          }
        }
      }

      // ── CHECK 4: Fair Value Hedge Net P&L Offset & Basis Adjustment Proof (ASC 815-25-35) ──
      const fvDeriv = m.get("FV_HEDGE_DERIV_PL");
      const fvItem = m.get("FV_HEDGE_ITEM_ADJ");
      const fvNet = m.get("FV_HEDGE_NET_PL");
      if (!hasErr("FV_HEDGE_DERIV_PL", "FV_HEDGE_ITEM_ADJ", "FV_HEDGE_NET_PL")) {
        if (fvDeriv && fvItem && fvNet) {
          const expectedNet = fvDeriv.value + fvItem.value;
          const diff = Math.abs(fvNet.value - expectedNet);
          const refs = [fvDeriv.ref, fvItem.ref, fvNet.ref];
          pushCheck({
            kind: "HEDGE_FAIR_VALUE_BASIS_PROOF",
            sheet: sheet.name,
            period,
            title: diff <= moneyTol ? `Fair Value Hedge Net P&L Offset Proof (${period})` : `Fair Value Hedge Net P&L Offset Break (${period})`,
            status: diff <= moneyTol ? "PASS" : "FAIL",
            severity: diff <= moneyTol ? "GREEN" : "RED",
            expectedValue: expectedNet,
            actualValue: fvNet.value,
            formattedExpected: fmtCurrency(expectedNet, ccy),
            formattedActual: fmtCurrency(fvNet.value, ccy),
            detail:
              diff <= moneyTol
                ? `FV Hedge Derivative P&L (${fmtCurrency(fvDeriv.value, ccy)}) + Hedged Item Basis Adjustment (${fmtCurrency(fvItem.value, ccy)}) ties to Net FV Hedge P&L (${fmtCurrency(fvNet.value, ccy)}).`
                : `Expected Net FV Hedge P&L ${fmtCurrency(expectedNet, ccy)}, but schedule reports ${fmtCurrency(fvNet.value, ccy)} (variance ${fmtCurrency(diff, ccy)}).`,
            refs,
          });
        }
        if (fvDeriv && fvItem && Math.abs(fvDeriv.value) > moneyTol && Math.abs(fvItem.value) > moneyTol && fvDeriv.value * fvItem.value > 0) {
          pushCheck({
            kind: "HEDGE_FAIR_VALUE_BASIS_PROOF",
            sheet: sheet.name,
            period,
            title: `Fair Value Hedge Non-Offsetting P&L Sign (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: -fvItem.value,
            actualValue: fvDeriv.value,
            formattedExpected: "Opposite signs",
            formattedActual: `${fmtCurrency(fvDeriv.value, ccy)} & ${fmtCurrency(fvItem.value, ccy)}`,
            detail: `Fair value hedge derivative P&L (${fmtCurrency(fvDeriv.value, ccy)}) and hedged item basis adjustment (${fmtCurrency(fvItem.value, ccy)}) share the same sign instead of offsetting.`,
            refs: [fvDeriv.ref, fvItem.ref],
          });
        }
      }

      const hedgedPar = m.get("HEDGED_ITEM_PAR");
      const unamortCosts = m.get("UNAMORTIZED_DEBT_COSTS");
      const cumBasis = m.get("CUM_BASIS_ADJ");
      const hedgedCarrying = m.get("HEDGED_ITEM_CARRYING");
      if (!hasErr("HEDGED_ITEM_PAR", "UNAMORTIZED_DEBT_COSTS", "CUM_BASIS_ADJ", "HEDGED_ITEM_CARRYING")) {
        if (hedgedPar && cumBasis && hedgedCarrying) {
          // RT34-18: Include optional Unamortized Debt Issuance Costs / Discount / Premium!
          const unamortSigned = unamortCosts
            ? unamortCosts.isExplicitDeduction && unamortCosts.value > 0
              ? -unamortCosts.value
              : unamortCosts.value
            : 0;
          const expectedCarry = hedgedPar.value + unamortSigned + cumBasis.value;
          const diff = Math.abs(hedgedCarrying.value - expectedCarry);
          const refs = [hedgedPar.ref, ...(unamortCosts ? [unamortCosts.ref] : []), cumBasis.ref, hedgedCarrying.ref];
          pushCheck({
            kind: "HEDGE_FAIR_VALUE_BASIS_PROOF",
            sheet: sheet.name,
            period,
            title: diff <= moneyTol ? `Hedged Item Carrying Amount Basis Tie-Out (${period})` : `Hedged Item Carrying Amount Basis Break (${period})`,
            status: diff <= moneyTol ? "PASS" : "FAIL",
            severity: diff <= moneyTol ? "GREEN" : "RED",
            expectedValue: expectedCarry,
            actualValue: hedgedCarrying.value,
            formattedExpected: fmtCurrency(expectedCarry, ccy),
            formattedActual: fmtCurrency(hedgedCarrying.value, ccy),
            detail:
              diff <= moneyTol
                ? `Hedged Item Par (${fmtCurrency(hedgedPar.value, ccy)})${unamortCosts ? ` + Unamortized Costs (${fmtCurrency(unamortSigned, ccy)})` : ""} + Cumulative Basis Adj (${fmtCurrency(cumBasis.value, ccy)}) ties to Carrying Amount (${fmtCurrency(hedgedCarrying.value, ccy)}).`
                : `Expected Hedged Item Carrying Amount ${fmtCurrency(expectedCarry, ccy)}, but schedule reports ${fmtCurrency(hedgedCarrying.value, ccy)} (variance ${fmtCurrency(diff, ccy)}).`,
            refs,
          });
        }
      }

      // ── CHECK 5: ASC 210-20 Balance Sheet Netting (Assets & Liabilities) & ASC 820 CVA/DVA Valuation Proof ──
      const grossA = m.get("GROSS_DERIV_ASSETS");
      const grossL = m.get("GROSS_DERIV_LIABILITIES");
      const netFv = m.get("NET_DERIV_FV");

      // RT34-06: Reject negative Gross Derivative Assets!
      if (!hasErr("GROSS_DERIV_ASSETS") && grossA && grossA.value < -moneyTol) {
        pushCheck({
          kind: "HEDGE_BALANCE_SHEET_CVA_PROOF",
          sheet: sheet.name,
          period,
          title: `Negative Gross Derivative Assets (${period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: 0,
          actualValue: grossA.value,
          formattedExpected: ">= 0",
          formattedActual: fmtCurrency(grossA.value, ccy),
          detail: `Gross Derivative Assets (${fmtCurrency(grossA.value, ccy)}) cannot be negative under ASC 815 / ASC 210-20.`,
          refs: [grossA.ref],
        });
      }

      if (!hasErr("GROSS_DERIV_ASSETS", "GROSS_DERIV_LIABILITIES", "NET_DERIV_FV")) {
        if (grossA && grossL && netFv && grossA.value >= -moneyTol) {
          const expectedNetFv = grossA.value - Math.abs(grossL.value);
          const diff = Math.abs(netFv.value - expectedNetFv);
          const refs = [grossA.ref, grossL.ref, netFv.ref];
          pushCheck({
            kind: "HEDGE_BALANCE_SHEET_CVA_PROOF",
            sheet: sheet.name,
            period,
            title: diff <= moneyTol ? `Net Derivative Fair Value Proof (Assets - Liabilities) (${period})` : `Net Derivative Fair Value Break (${period})`,
            status: diff <= moneyTol ? "PASS" : "FAIL",
            severity: diff <= moneyTol ? "GREEN" : "RED",
            expectedValue: expectedNetFv,
            actualValue: netFv.value,
            formattedExpected: fmtCurrency(expectedNetFv, ccy),
            formattedActual: fmtCurrency(netFv.value, ccy),
            detail:
              diff <= moneyTol
                ? `Gross Derivative Assets (${fmtCurrency(grossA.value, ccy)}) - |Gross Derivative Liabilities| (${fmtCurrency(Math.abs(grossL.value), ccy)}) ties to Net Derivative FV (${fmtCurrency(netFv.value, ccy)}).`
                : `Expected Net Derivative FV ${fmtCurrency(expectedNetFv, ccy)}, but schedule reports ${fmtCurrency(netFv.value, ccy)} (variance ${fmtCurrency(diff, ccy)}).`,
            refs,
          });
        }
      }

      const nettingOff = m.get("MASTER_NETTING_OFFSET");
      const cashCollHeld = m.get("CASH_COLLATERAL_HELD");
      const netAssets = m.get("NET_DERIV_ASSETS");
      if (!hasErr("GROSS_DERIV_ASSETS", "MASTER_NETTING_OFFSET", "CASH_COLLATERAL_HELD", "NET_DERIV_ASSETS")) {
        if (grossA && netAssets && (nettingOff || cashCollHeld)) {
          const offsetMag = nettingOff ? Math.abs(nettingOff.value) : 0;
          const collMag = cashCollHeld ? Math.abs(cashCollHeld.value) : 0;
          const refs = [grossA.ref, ...(nettingOff ? [nettingOff.ref] : []), ...(cashCollHeld ? [cashCollHeld.ref] : []), netAssets.ref];

          // RT34-06: Enforce ASC 210-20 non-negativity & over-netting cap!
          if (offsetMag + collMag > grossA.value + moneyTol || netAssets.value < -moneyTol) {
            pushCheck({
              kind: "HEDGE_BALANCE_SHEET_CVA_PROOF",
              sheet: sheet.name,
              period,
              title: `ASC 210-20 Over-Netting / Negative Net Derivative Assets Violation (${period})`,
              status: "FAIL",
              severity: "RED",
              expectedValue: Math.max(0, grossA.value - offsetMag - collMag),
              actualValue: netAssets.value,
              formattedExpected: `>= $0.00 (offsets <= ${fmtCurrency(grossA.value, ccy)})`,
              formattedActual: fmtCurrency(netAssets.value, ccy),
              detail: `Master netting (${fmtCurrency(offsetMag, ccy)}) + cash collateral held (${fmtCurrency(collMag, ccy)}) = ${fmtCurrency(offsetMag + collMag, ccy)} exceeds Gross Derivative Assets (${fmtCurrency(grossA.value, ccy)}) or yields negative Net Derivative Assets (${fmtCurrency(netAssets.value, ccy)}), violating ASC 210-20.`,
              refs,
            });
          } else {
            const expectedNetAssets = grossA.value - offsetMag - collMag;
            const diff = Math.abs(netAssets.value - expectedNetAssets);
            pushCheck({
              kind: "HEDGE_BALANCE_SHEET_CVA_PROOF",
              sheet: sheet.name,
              period,
              title: diff <= moneyTol ? `ASC 210-20 Master Netting & Collateral Proof (${period})` : `ASC 210-20 Master Netting & Collateral Break (${period})`,
              status: diff <= moneyTol ? "PASS" : "FAIL",
              severity: diff <= moneyTol ? "GREEN" : "RED",
              expectedValue: expectedNetAssets,
              actualValue: netAssets.value,
              formattedExpected: fmtCurrency(expectedNetAssets, ccy),
              formattedActual: fmtCurrency(netAssets.value, ccy),
              detail:
                diff <= moneyTol
                  ? `Gross Derivative Assets (${fmtCurrency(grossA.value, ccy)}) - Netting (${fmtCurrency(offsetMag, ccy)}) - Collateral (${fmtCurrency(collMag, ccy)}) ties to Net Derivative Assets (${fmtCurrency(netAssets.value, ccy)}).`
                  : `Expected Net Balance Sheet Derivative Assets ${fmtCurrency(expectedNetAssets, ccy)}, but schedule reports ${fmtCurrency(netAssets.value, ccy)} (variance ${fmtCurrency(diff, ccy)}).`,
              refs,
            });
          }
        }
      }

      // RT34-06: Liability-side ASC 210-20 Master Netting & Cash Collateral Posted!
      const cashCollPosted = m.get("CASH_COLLATERAL_POSTED");
      const netLiab = m.get("NET_DERIV_LIABILITIES");
      if (!hasErr("GROSS_DERIV_LIABILITIES", "MASTER_NETTING_OFFSET", "CASH_COLLATERAL_POSTED", "NET_DERIV_LIABILITIES")) {
        if (grossL && netLiab && (nettingOff || cashCollPosted)) {
          const grossLMag = Math.abs(grossL.value);
          const offsetMag = nettingOff ? Math.abs(nettingOff.value) : 0;
          const postedMag = cashCollPosted ? Math.abs(cashCollPosted.value) : 0;
          const netLMag = Math.abs(netLiab.value);
          const refs = [grossL.ref, ...(nettingOff ? [nettingOff.ref] : []), ...(cashCollPosted ? [cashCollPosted.ref] : []), netLiab.ref];
          if (offsetMag + postedMag > grossLMag + moneyTol) {
            pushCheck({
              kind: "HEDGE_BALANCE_SHEET_CVA_PROOF",
              sheet: sheet.name,
              period,
              title: `ASC 210-20 Liability Over-Netting Violation (${period})`,
              status: "FAIL",
              severity: "RED",
              expectedValue: 0,
              actualValue: netLiab.value,
              formattedExpected: `Offsets <= ${fmtCurrency(grossLMag, ccy)}`,
              formattedActual: fmtCurrency(offsetMag + postedMag, ccy),
              detail: `Master netting (${fmtCurrency(offsetMag, ccy)}) + cash collateral posted (${fmtCurrency(postedMag, ccy)}) exceeds Gross Derivative Liabilities (${fmtCurrency(grossLMag, ccy)}).`,
              refs,
            });
          } else {
            const expectedNetLMag = grossLMag - offsetMag - postedMag;
            const diff = Math.abs(netLMag - expectedNetLMag);
            pushCheck({
              kind: "HEDGE_BALANCE_SHEET_CVA_PROOF",
              sheet: sheet.name,
              period,
              title:
                diff <= moneyTol
                  ? `ASC 210-20 Derivative Liability Netting Proof (${period})`
                  : `ASC 210-20 Derivative Liability Netting Break (${period})`,
              status: diff <= moneyTol ? "PASS" : "FAIL",
              severity: diff <= moneyTol ? "GREEN" : "RED",
              expectedValue: expectedNetLMag,
              actualValue: netLMag,
              formattedExpected: fmtCurrency(expectedNetLMag, ccy),
              formattedActual: fmtCurrency(netLMag, ccy),
              detail:
                diff <= moneyTol
                  ? `Gross Derivative Liabilities (${fmtCurrency(grossLMag, ccy)}) - Netting (${fmtCurrency(offsetMag, ccy)}) - Collateral Posted (${fmtCurrency(postedMag, ccy)}) ties to Net Derivative Liabilities (${fmtCurrency(netLMag, ccy)}).`
                  : `Expected Net Derivative Liabilities ${fmtCurrency(expectedNetLMag, ccy)}, but schedule reports ${fmtCurrency(netLMag, ccy)}.`,
              refs,
            });
          }
        }
      }

      // RT34-06 & RT34-15: Signed ASC 820 CVA/DVA check (NO Math.abs() masking of flipped signs + support combined CVA/DVA!)
      const preCva = m.get("PRE_CVA_MTM");
      const cva = m.get("CVA_ADJ");
      const dva = m.get("DVA_ADJ");
      const cvaDvaComb = m.get("CVA_DVA_COMBINED");
      const postCva = m.get("POST_CVA_FV");
      if (!hasErr("PRE_CVA_MTM", "CVA_ADJ", "DVA_ADJ", "CVA_DVA_COMBINED", "POST_CVA_FV")) {
        if (cva && !cva.isExplicitDeduction && cva.value > moneyTol) {
          pushCheck({
            kind: "HEDGE_BALANCE_SHEET_CVA_PROOF",
            sheet: sheet.name,
            period,
            title: `ASC 820 CVA Sign Violation (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: -cva.value,
            actualValue: cva.value,
            formattedExpected: "<= $0.00 (or labeled Less: CVA)",
            formattedActual: fmtCurrency(cva.value, ccy),
            detail: `Credit Valuation Adjustment (CVA) is reported as positive ${fmtCurrency(cva.value, ccy)} without a deduction label; counterparty credit risk must reduce derivative fair value (<= 0).`,
            refs: [cva.ref],
          });
        }
        if (dva && dva.value < -moneyTol) {
          pushCheck({
            kind: "HEDGE_BALANCE_SHEET_CVA_PROOF",
            sheet: sheet.name,
            period,
            title: `ASC 820 DVA Sign Violation (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: Math.abs(dva.value),
            actualValue: dva.value,
            formattedExpected: ">= $0.00 (own-credit benefit on net FV)",
            formattedActual: fmtCurrency(dva.value, ccy),
            detail: `Debit Valuation Adjustment (DVA) is reported as negative ${fmtCurrency(dva.value, ccy)}; own-credit adjustment reduces derivative liability / increases net fair value (>= 0).`,
            refs: [dva.ref],
          });
        }
        if (preCva && postCva && (cva || dva || cvaDvaComb)) {
          const cvaSigned = cva ? (cva.isExplicitDeduction && cva.value > 0 ? -cva.value : cva.value) : 0;
          const dvaSigned = dva ? dva.value : 0;
          const combSigned = cvaDvaComb ? (cvaDvaComb.isExplicitDeduction && cvaDvaComb.value > 0 ? -cvaDvaComb.value : cvaDvaComb.value) : 0;
          const expectedPost = preCva.value + cvaSigned + dvaSigned + combSigned;
          const diff = Math.abs(postCva.value - expectedPost);
          const refs = [
            preCva.ref,
            ...(cva ? [cva.ref] : []),
            ...(dva ? [dva.ref] : []),
            ...(cvaDvaComb ? [cvaDvaComb.ref] : []),
            postCva.ref,
          ];
          pushCheck({
            kind: "HEDGE_BALANCE_SHEET_CVA_PROOF",
            sheet: sheet.name,
            period,
            title: diff <= moneyTol ? `ASC 820 CVA/DVA Valuation Adjustment Proof (${period})` : `ASC 820 CVA/DVA Valuation Adjustment Break (${period})`,
            status: diff <= moneyTol ? "PASS" : "FAIL",
            severity: diff <= moneyTol ? "GREEN" : "RED",
            expectedValue: expectedPost,
            actualValue: postCva.value,
            formattedExpected: fmtCurrency(expectedPost, ccy),
            formattedActual: fmtCurrency(postCva.value, ccy),
            detail:
              diff <= moneyTol
                ? `Pre-CVA MTM (${fmtCurrency(preCva.value, ccy)}) + CVA/DVA (${fmtCurrency(cvaSigned + dvaSigned + combSigned, ccy)}) ties to Post-CVA Fair Value (${fmtCurrency(postCva.value, ccy)}).`
                : `Expected Post-CVA/DVA Fair Value ${fmtCurrency(expectedPost, ccy)}, but schedule reports ${fmtCurrency(postCva.value, ccy)} (variance ${fmtCurrency(diff, ccy)}).`,
            refs,
          });
        }
      }

      // ── CHECK 6: Notional Coverage & Over-Hedging Guard ──
      const notional = m.get("DERIV_NOTIONAL");
      const exposure = m.get("HEDGED_EXPOSURE");
      if (!hasErr("DERIV_NOTIONAL", "HEDGED_EXPOSURE", "HEDGE_RATIO_PCT")) {
        if (notional && notional.value < -moneyTol) {
          pushCheck({
            kind: "HEDGE_NOTIONAL_COVERAGE_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative Derivative Notional Principal (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: notional.value,
            formattedExpected: ">= 0",
            formattedActual: fmtCurrency(notional.value, ccy),
            detail: `Derivative notional principal (${fmtCurrency(notional.value, ccy)}) cannot be negative.`,
            refs: [notional.ref],
          });
        }
        if (exposure && exposure.value < -moneyTol) {
          pushCheck({
            kind: "HEDGE_NOTIONAL_COVERAGE_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative Hedged Exposure Principal (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: exposure.value,
            formattedExpected: ">= 0",
            formattedActual: fmtCurrency(exposure.value, ccy),
            detail: `Hedged exposure principal (${fmtCurrency(exposure.value, ccy)}) cannot be negative.`,
            refs: [exposure.ref],
          });
        }
        if (notional && exposure && notional.value >= 0 && exposure.value > 1e-9) {
          const expectedCov = notional.value / exposure.value;
          const refs = [notional.ref, exposure.ref, ...(hedgeRatioRaw ? [hedgeRatioRaw.ref] : [])];
          if (hedgeRatioRaw && hedgeRatioNorm !== undefined) {
            const diffCov = Math.abs(hedgeRatioNorm - expectedCov);
            pushCheck({
              kind: "HEDGE_NOTIONAL_COVERAGE_PROOF",
              sheet: sheet.name,
              period,
              title: diffCov <= pctTol ? `Notional Hedge Coverage Ratio Proof (${period})` : `Notional Hedge Coverage Ratio Break (${period})`,
              status: diffCov <= pctTol ? "PASS" : "FAIL",
              severity: diffCov <= pctTol ? "GREEN" : "RED",
              expectedValue: expectedCov,
              actualValue: hedgeRatioNorm,
              formattedExpected: fmtPct(expectedCov),
              formattedActual: fmtPct(hedgeRatioNorm),
              detail:
                diffCov <= pctTol
                  ? `Reported hedge ratio ${fmtPct(hedgeRatioNorm)} ties to Derivative Notional / Hedged Exposure (${fmtPct(expectedCov)}).`
                  : `Reported hedge ratio ${fmtPct(hedgeRatioNorm)} diverges from Notional / Exposure = ${fmtPct(expectedCov)}.`,
              refs,
            });
          }
          if (expectedCov > 1.0 + 1e-4) {
            pushCheck({
              kind: "HEDGE_NOTIONAL_COVERAGE_PROOF",
              sheet: sheet.name,
              period,
              title: `Over-Hedging Watch: Notional Exceeds Exposure (${period})`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: 1.0,
              actualValue: expectedCov,
              formattedExpected: "<= 100.00%",
              formattedActual: fmtPct(expectedCov),
              detail: `Derivative notional (${fmtCurrency(notional.value, ccy)}) exceeds underlying hedged exposure (${fmtCurrency(exposure.value, ccy)}) at ${fmtPct(expectedCov)} coverage; excess notional creates P&L volatility / ASC 815 ineffectiveness.`,
              refs: [notional.ref, exposure.ref],
            });
          }
        }
      }
    }

    // ── RT34-01 & RT34-08: Chronologically sorted, same-granularity, consecutive, basis-consistent AOCI Opening Carryforward ──
    const byGranularity = new Map<PeriodGranularity, typeof sheetAociTimeline>();
    for (const item of sheetAociTimeline) {
      let arr = byGranularity.get(item.parsed.granularity);
      if (!arr) {
        arr = [];
        byGranularity.set(item.parsed.granularity, arr);
      }
      arr.push(item);
    }

    for (const [, group] of byGranularity.entries()) {
      group.sort((a, b) => a.parsed.seq - b.parsed.seq);
      for (let i = 1; i < group.length; i++) {
        const prev = group[i - 1]!;
        const curr = group[i]!;
        // Only compare strictly consecutive periods (e.g. FY2024->FY2025, Q1->Q2, Q4 Y->Q1 Y+1)
        if (curr.parsed.seq !== prev.parsed.seq + 1) continue;
        if (!curr.beg) continue;

        // RT34-01: Match Pre-Tax Ending AOCI -> Next Beginning AOCI when rollforward is Pre-Tax; Net Ending AOCI when Net-of-Tax!
        const usePreTaxEnd = prev.endPreTax && (curr.rollsToPreTax || prev.rollsToPreTax);
        const prevEndCell = usePreTaxEnd ? prev.endPreTax : prev.endNet;
        if (!prevEndCell) continue;

        const diff = Math.abs(curr.beg.value - prevEndCell.value);
        pushCheck({
          kind: "HEDGE_AOCI_ROLLFORWARD_PROOF",
          sheet: sheet.name,
          period: curr.period,
          title:
            diff <= moneyTol
              ? `AOCI Reserve Opening Carryforward (${prev.period} -> ${curr.period})`
              : `AOCI Reserve Opening Carryforward Break (${prev.period} -> ${curr.period})`,
          status: diff <= moneyTol ? "PASS" : "FAIL",
          severity: diff <= moneyTol ? "GREEN" : "RED",
          expectedValue: prevEndCell.value,
          actualValue: curr.beg.value,
          formattedExpected: fmtCurrency(prevEndCell.value, ccy),
          formattedActual: fmtCurrency(curr.beg.value, ccy),
          detail:
            diff <= moneyTol
              ? `${curr.period} Beginning AOCI (${fmtCurrency(curr.beg.value, ccy)}) equals ${prev.period} Ending ${usePreTaxEnd ? "Pre-Tax " : ""}AOCI (${fmtCurrency(prevEndCell.value, ccy)}).`
              : `${curr.period} Beginning AOCI (${fmtCurrency(curr.beg.value, ccy)}) breaks continuity with ${prev.period} Ending ${usePreTaxEnd ? "Pre-Tax " : ""}AOCI (${fmtCurrency(prevEndCell.value, ccy)}) by ${fmtCurrency(diff, ccy)}.`,
          refs: [prevEndCell.ref, curr.beg.ref],
        });
      }
    }
  }

  const finalCurrency = primaryCurrency ?? wbCurrency;
  if (seenCurrencies.size > 1) {
    warnings.push(
      `Multiple reporting currencies detected across hedge schedules (${[...seenCurrencies].join(", ")}); summary metrics display ${finalCurrency} from the primary schedule.`,
    );
  }

  if (!anySheetMatched || checks.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      currency: finalCurrency,
      overallStatus: "INCOMPLETE",
      metrics: { standardLabel: primaryStandard, periodCount: schedule.length },
      schedule,
      checks,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: [
        "No ASC 815 / IFRS 9 derivatives, hedge effectiveness, cash flow AOCI rollforward, or fair value hedge schedule detected.",
      ],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: HedgeAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  // RT34-16: Prefer latest non-Total snapshot in primaryCurrency so metrics never display EUR value with $ sign!
  const nonTotalSnaps = schedule.filter(
    (s) => !/^(?:total|grand\s+total|consolidated|combined)$/i.test(s.period) && s.currency === finalCurrency,
  );
  const metricSource = nonTotalSnaps.length > 0 ? nonTotalSnaps : schedule;
  const latestOf = <K extends keyof HedgePeriodSnapshot>(key: K): number | undefined => {
    for (let i = metricSource.length - 1; i >= 0; i--) {
      const v = metricSource[i]![key];
      if (typeof v === "number" && Number.isFinite(v)) return v;
    }
    return undefined;
  };

  return {
    sourceName,
    evaluatedAtIso,
    currency: finalCurrency,
    overallStatus,
    metrics: {
      standardLabel: primaryStandard,
      periodCount: schedule.length,
      latestDerivNotional: latestOf("derivNotional"),
      latestHedgeRatioPct: latestOf("hedgeRatioPct"),
      latestEffectivenessRatioPct: latestOf("effectivenessRatioPct"),
      latestEffectivePortionOci: latestOf("effectivePortionOci"),
      latestIneffectivePortionPl: latestOf("ineffectivePortionPl"),
      latestEndAoci: latestOf("endAoci") ?? latestOf("endAociPreTax"),
      latestNetDerivFv: latestOf("netDerivFv") ?? latestOf("postCvaFv"),
    },
    schedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

/** Build an executive Markdown audit memo for the ASC 815 / IFRS 9 Derivatives & Hedge Accounting Engine. */
export function buildHedgeAuditMemoMarkdown(
  report: HedgeAuditReport,
  engagement?: EngagementMetadata,
): string {
  const ccy = report.currency;
  const lines: string[] = [
    `# Crossfoot ASC 815 / IFRS 9 Derivatives & Hedge Accounting Audit Memo`,
    ``,
    `- **Client / Source:** ${escapeMd(engagement?.clientName ?? report.sourceName)}`,
    `- **Standard:** ${escapeMd(report.metrics.standardLabel)}`,
    `- **Currency:** ${escapeMd(ccy)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Periods / Hedges Audited:** ${report.metrics.periodCount}`,
  ];
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${escapeMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escapeMd(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escapeMd(engagement.reviewer)}`);
  lines.push(`- **Evaluated At:** ${report.evaluatedAtIso}`, ``);

  const kpis: string[] = [];
  if (report.metrics.latestDerivNotional !== undefined) {
    kpis.push(`Latest Derivative Notional: **${fmtCurrency(report.metrics.latestDerivNotional, ccy)}**`);
  }
  if (report.metrics.latestEffectivenessRatioPct !== undefined) {
    kpis.push(`Latest Effectiveness Ratio: **${fmtPct(report.metrics.latestEffectivenessRatioPct)}**`);
  }
  if (report.metrics.latestEndAoci !== undefined) {
    kpis.push(`Latest Ending AOCI Reserve: **${fmtCurrency(report.metrics.latestEndAoci, ccy)}**`);
  }
  if (report.metrics.latestIneffectivePortionPl !== undefined) {
    kpis.push(`Latest P&L Ineffectiveness: **${fmtCurrency(report.metrics.latestIneffectivePortionPl, ccy)}**`);
  }
  if (report.metrics.latestNetDerivFv !== undefined) {
    kpis.push(`Latest Net Derivative FV: **${fmtCurrency(report.metrics.latestNetDerivFv, ccy)}**`);
  }
  if (kpis.length > 0) {
    lines.push(`## Key Treasury & Hedge Telemetry`, ...kpis.map((k) => `- ${k}`), ``);
  }

  lines.push(
    `## Verification Checks`,
    `| ID | Period / Hedge | Check | Expected | Actual | Status | Cells |`,
    `| --- | --- | --- | --- | --- | --- | --- |`,
  );
  for (const c of report.checks) {
    const cells = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ");
    lines.push(
      `| ${escapeMd(c.id)} | ${escapeMd(c.period ?? "—")} | ${escapeMd(c.title)} | ${escapeMd(c.formattedExpected ?? "—")} | ${escapeMd(c.formattedActual ?? "—")} | **${c.status}** | ${escapeMd(cells || "—")} |`,
    );
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings`, ...report.warnings.map((w) => `- ${escapeMd(w)}`));
  }

  lines.push(
    ``,
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 815 / IFRS 9 audit)._`,
  );
  return lines.join("\n");
}
