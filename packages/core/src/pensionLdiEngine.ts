/**
 * Crossfoot v15.5.0 — Enterprise Platform Super-Engine #33 (1,680 CANONICAL FUNCTIONS!):
 * Institutional Pension Plan & Endowment Liability-Driven Investing (LDI),
 * Funded Status Bridge (Plan Assets − PBO), ASC 715 PBO & Plan Asset Roll-Forwards,
 * 10% Corridor Amortization, ERISA / PPA Minimum Funding & LDI Glidepath Hedge Ratio Engine
 *
 * Deterministic, zero-upload verification of Corporate Defined-Benefit (DB) Pension LDI Models,
 * Actuarial Valuation Roll-Forwards, Interest-Rate Hedge Coverage & Glidepath Asset Allocation:
 *  1. Funded Status & Solvency Proofs:
 *     Net Funded Status = Fair Value of Plan Assets − Projected Benefit Obligation (PBO);
 *     PBO Funded Ratio (%) = Plan Assets / PBO × 100 (Watch < minFundedPct [90%], FAIL < 80% ERISA At-Risk!);
 *     ABO Funded Ratio (%) = Plan Assets / ABO × 100 (with ABO <= PBO sanity gate!)
 *  2. ASC 715 PBO & Plan Asset Roll-Forward Bridges:
 *     Ending PBO = Beginning PBO + Service Cost + Interest Cost + Actuarial Loss/(Gain) − Benefits Paid;
 *     Interest Cost Sanity ≈ Beginning PBO × Discount Rate (within tolerance);
 *     Ending Plan Assets = Beginning Plan Assets + Actual Return + Employer Contributions − Benefits Paid;
 *     Expected Return on Plan Assets (EROA) ≈ Beginning Plan Assets × EROA Rate
 *  3. ASC 715 10% Corridor Amortization & Net Periodic Benefit Cost (NPBC):
 *     Corridor Threshold = 10% × max(Beginning PBO, Beginning Plan Assets);
 *     Excess Unrecognized Actuarial Gain/Loss = max(0, |Unrecognized AOCI| − Corridor);
 *     Minimum Annual Corridor Amortization = Excess / Average Remaining Service Period (yrs);
 *     Net Periodic Benefit Cost (NPBC) = Service Cost + Interest Cost − Expected Return + Amortization
 *  4. LDI Interest-Rate Hedge Ratio & Liability DV01 Coverage Proofs:
 *     Liability Hedge Ratio (%) = LDI Hedging Portfolio DV01 / PBO Liability DV01 × 100 (Watch < minHedgePct [70%], FAIL < 40%);
 *     Unhedged Net DV01 = LDI Hedging DV01 − PBO Liability DV01;
 *     Glidepath Target Allocation Alignment (LDI Fixed Income % + Return-Seeking % = 100%)
 *  5. LDI Manager / Mandate Allocation Schedule:
 *     Per-Mandate Weight Footing (sum = 100%), Market Value Footing to Total Plan Assets,
 *     Weighted Portfolio Duration & DV01 Footings, Duplicate Mandate Guard & Single-Manager Concentration Gate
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

export interface LdiCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type LdiCheckKind =
  | "LDI_EVAL_ERROR"
  | "LDI_FUNDED_STATUS"
  | "LDI_ROLLFORWARD"
  | "LDI_CORRIDOR_NPBC"
  | "LDI_HEDGE_GLIDEPATH"
  | "LDI_MANDATE_BOOK";

export interface LdiAuditCheck {
  id: string;
  kind: LdiCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "YRS" | "BPS";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: LdiCellRef[];
}

export interface LdiMandateRow {
  mandateName: string;
  row: number;
  tableIdx?: number;
  sleeve?: string; // "LDI" | "Return-Seeking" | "Cash"
  marketValue?: number;
  weightPct?: number;
  durationYrs?: number;
  dv01?: number;
  refs?: Partial<Record<"marketValue" | "weightPct" | "durationYrs" | "dv01", LdiCellRef>>;
}

export interface PensionLdiMetrics {
  currency: string;
  // Funded Status
  planAssets?: number;
  pbo?: number;
  abo?: number;
  fundedStatus?: number;
  fundedRatioPct?: number;
  aboFundedRatioPct?: number;
  // PBO & Asset Roll-Forward
  beginningPbo?: number;
  serviceCost?: number;
  interestCost?: number;
  actuarialLossGain?: number;
  benefitsPaid?: number;
  beginningPlanAssets?: number;
  actualReturn?: number;
  expectedReturn?: number;
  employerContributions?: number;
  discountRatePct?: number;
  eroaRatePct?: number;
  // Corridor & NPBC
  unrecognizedGainLoss?: number;
  avgRemainingServiceYrs?: number;
  corridorAmortization?: number;
  netPeriodicBenefitCost?: number;
  // LDI Hedge & Glidepath
  pboDv01?: number;
  ldiHedgeDv01?: number;
  unhedgedDv01?: number;
  interestRateHedgeRatioPct?: number;
  ldiAllocationPct?: number;
  returnSeekingAllocationPct?: number;
  // Mandate Book
  mandateCount: number;
  mandateTotalMv?: number;
  mandateTotalWeightPct?: number;
  mandateTotalDv01?: number;
  maxSingleMandatePct?: number;
  // Score
  ldiScore: number;
  ldiGrade: "A+" | "A" | "B+" | "B" | "C" | "D" | "F";
}

export interface PensionLdiAuditOptions {
  minFundedPct?: number; // Default 90% (FAIL < 80% ERISA At-Risk), range [50, 150]
  minHedgeRatioPct?: number; // Default 70% (FAIL < 40%), range [0, 120]
  maxSingleMandatePct?: number; // Default 45% (FAIL > 70%), range [10, 100]
  maxDiscountRatePct?: number; // Default 8.5% sanity upper bound, range [1, 20]
  currency?: string;
  materiality?: number;
}

export interface PensionLdiAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "none";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: PensionLdiMetrics;
  checks: LdiAuditCheck[];
  mandates: LdiMandateRow[];
  warnings: string[];
}

type FieldKey =
  | "planAssets"
  | "pbo"
  | "abo"
  | "fundedStatus"
  | "fundedRatioPct"
  | "aboFundedRatioPct"
  | "beginningPbo"
  | "serviceCost"
  | "interestCost"
  | "actuarialLossGain"
  | "benefitsPaid"
  | "beginningPlanAssets"
  | "actualReturn"
  | "expectedReturn"
  | "employerContributions"
  | "discountRatePct"
  | "eroaRatePct"
  | "unrecognizedGainLoss"
  | "avgRemainingServiceYrs"
  | "corridorAmortization"
  | "netPeriodicBenefitCost"
  | "pboDv01"
  | "ldiHedgeDv01"
  | "unhedgedDv01"
  | "interestRateHedgeRatioPct"
  | "ldiAllocationPct"
  | "returnSeekingAllocationPct";

interface ExtractedField {
  value: number;
  ref: LdiCellRef;
  score: number;
}

const KNOWN_ISO_CCY_SRC =
  "(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|INR|KRW|BRL|MXN|TWD|SEK|NOK|DKK|ZAR|PLN|AED|SAR|NZD)";

const EXPLICIT_LDI_SHEET_RE =
  /\b(?:ldi|pension[\s_-]*ldi|glidepath|funded[\s_-]*status|pbo[\s_-]*roll|asc[\s_-]*715[\s_-]*ldi|defined[\s_-]*benefit|db[\s_-]*plan|endowment[\s_-]*ldi|liability[\s_-]*driven)\b/i;

const CORE_UNAMBIGUOUS_LDI_ANCHORS = new Set<FieldKey>([
  "pbo",
  "abo",
  "fundedStatus",
  "fundedRatioPct",
  "aboFundedRatioPct",
  "beginningPbo",
  "serviceCost",
  "interestCost",
  "netPeriodicBenefitCost",
  "corridorAmortization",
  "pboDv01",
  "ldiHedgeDv01",
  "interestRateHedgeRatioPct",
  "ldiAllocationPct",
  "planAssets",
]);

const PCT_FIELDS = new Set<FieldKey>([
  "fundedRatioPct",
  "aboFundedRatioPct",
  "discountRatePct",
  "eroaRatePct",
  "interestRateHedgeRatioPct",
  "ldiAllocationPct",
  "returnSeekingAllocationPct",
]);

const MONETARY_FIELDS = new Set<FieldKey>([
  "planAssets",
  "pbo",
  "abo",
  "fundedStatus",
  "beginningPbo",
  "serviceCost",
  "interestCost",
  "actuarialLossGain",
  "benefitsPaid",
  "beginningPlanAssets",
  "actualReturn",
  "expectedReturn",
  "employerContributions",
  "unrecognizedGainLoss",
  "corridorAmortization",
  "netPeriodicBenefitCost",
  "pboDv01",
  "ldiHedgeDv01",
  "unhedgedDv01",
]);

const FIELD_PATTERNS: Array<{ key: FieldKey; patterns: RegExp[]; anti?: RegExp }> = [
  // LDI Hedge & Glidepath
  {
    key: "interestRateHedgeRatioPct",
    patterns: [
      /\b(?:interest[\s-]*rate|rate|liability|ldi|pbo)\s+hedge\s+ratio\b/i,
      /\bldi\s+dv01\s+hedge\s+(?:ratio|coverage)\b/i,
    ],
  },
  {
    key: "ldiHedgeDv01",
    patterns: [
      /\b(?:ldi|hedging|fixed[\s-]*income|plan\s+asset(?:s)?)\s+(?:portfolio\s+)?(?:dv01|pv01)\b/i,
      /\bhedge\s+(?:portfolio\s+)?(?:dv01|pv01)\b/i,
    ],
    anti: /\b(?:pbo|liability|unhedged|net\s+dv01|ratio|%|pct)\b/i,
  },
  {
    key: "pboDv01",
    patterns: [
      /\b(?:pbo|pension\s+liability|liability)\s+(?:dv01|pv01)\b/i,
      /\b(?:dv01|pv01)\s+of\s+(?:pbo|liabilit(?:y|ies))\b/i,
    ],
    anti: /\b(?:ldi|hedge|unhedged|net|ratio|%|pct)\b/i,
  },
  {
    key: "unhedgedDv01",
    patterns: [
      /\b(?:unhedged|net\s+ldi|residual|net\s+pension)\s+(?:dv01|pv01)(?:\s+gap)?\b/i,
      /\b(?:dv01|pv01)\s+gap\b/i,
    ],
  },
  {
    key: "ldiAllocationPct",
    patterns: [
      /\b(?:ldi|liability[\s-]*hedging|hedging\s+fixed[\s-]*income)\s+(?:sleeve\s+|target\s+)?(?:allocation|weight)\b/i,
    ],
    // RT145-04: Reject dollar-denominated allocation rows like "LDI Allocation ($M)" unless explicit %/pct/percent
    anti: /^(?!.*(?:%|\bpct\b|\bpercent)).*(?:\$|€|£|¥|\b(?:usd|eur|gbp|dollars?|amount)\b|\(\s*(?:\$|€|£|usd|eur|gbp)?\s*(?:in\s+)?(?:mm|mn|bn|m|b|k|millions?|billions?|thousands?)\s*\))/i,
  },
  {
    key: "returnSeekingAllocationPct",
    patterns: [
      /\b(?:return[\s-]*seeking|growth|equity\s*&\s*alts?)\s+(?:sleeve\s+|target\s+)?(?:allocation|weight)\b/i,
    ],
    anti: /^(?!.*(?:%|\bpct\b|\bpercent)).*(?:\$|€|£|¥|\b(?:usd|eur|gbp|dollars?|amount)\b|\(\s*(?:\$|€|£|usd|eur|gbp)?\s*(?:in\s+)?(?:mm|mn|bn|m|b|k|millions?|billions?|thousands?)\s*\))/i,
  },
  // Funded Status & Ratios
  {
    key: "aboFundedRatioPct",
    patterns: [/\babo\s+funded\s+(?:ratio|status\s*%|percentage)\b/i],
  },
  {
    key: "fundedRatioPct",
    patterns: [/\b(?:pbo\s+|plan\s+|pension\s+)?funded\s+(?:ratio|status\s*\(%?\)|percentage)\b/i],
    anti: /\babo\b/i,
  },
  {
    key: "fundedStatus",
    patterns: [
      /\b(?:net\s+)?(?:pension\s+|plan\s+)?funded\s+status\b/i,
      /\b(?:net\s+)?pension\s+(?:surplus|deficit|overfunded|underfunded)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio\b)/i,
  },
  // RT145-02: Assumptions, Roll-Forward Items, Corridor & NPBC MUST precede pbo/abo/planAssets so "PBO Service Cost" / "PBO Discount Rate" never get swallowed by `pbo`!
  {
    key: "discountRatePct",
    patterns: [/\b(?:pbo\s+|pension\s+|asc\s*715\s+)?discount\s+rate\b/i],
    anti: /^(?!.*(?:%|\bpct\b|\bpercent|\brate\b)).*(?:\$|€|£|¥)/i,
  },
  {
    key: "eroaRatePct",
    patterns: [
      /\bexpected\s+(?:long[\s-]*term\s+)?(?:rate\s+of\s+)?return\s+(?:on\s+plan\s+assets?\s+)?(?:rate|assumption)\b/i,
      /\beroa\s+rate\b/i,
      /\bexpected\s+return\s+on\s+plan\s+assets?\s*\(%\)/i,
    ],
  },
  {
    key: "serviceCost",
    patterns: [/\b(?:annual\s+|pbo\s+|pension\s+)?service\s+cost\b/i],
    anti: /(?:\(%?\)|%|pct\b|ratio\b|prior\s+service)/i,
  },
  {
    key: "interestCost",
    patterns: [/\b(?:pbo\s+|pension\s+)?interest\s+cost\b/i],
    anti: /(?:\(%?\)|%|pct\b|ratio\b|rate\b)/i,
  },
  {
    key: "unrecognizedGainLoss",
    patterns: [
      /\bunrecognized\s+actuarial\s+(?:net\s+)?(?:loss|gain)(?:\s*\/\s*\(?(?:gain|loss)\)?)?\b/i,
      /\baccumulated\s+(?:aoci\s+)?actuarial\s+(?:loss|gain)\b/i,
    ],
    anti: /\bamortization\b/i,
  },
  {
    key: "actuarialLossGain",
    patterns: [
      /\bactuarial\s+(?:loss|gain)(?:\s*\/\s*\(?(?:gain|loss)\)?)?\b/i,
      /\b(?:pbo\s+)?actuarial\s+(?:remeasurement|experience)\s+(?:loss|gain)\b/i,
    ],
    anti: /\b(?:unrecognized|accumulated|aoci|amortization|corridor)\b/i,
  },
  {
    key: "benefitsPaid",
    patterns: [/\bbenefits?\s+paid\b/i, /\bparticipant\s+benefit\s+disbursements?\b/i],
    anti: /(?:\(%?\)|%|pct\b|ratio\b)/i,
  },
  {
    key: "expectedReturn",
    patterns: [/\bexpected\s+return\s+on\s+plan\s+assets?\b/i, /\beroa\s+(?:amount|credit|dollar)\b/i],
    anti: /(?:\(%?\)|%|pct\b|ratio\b|rate\b|assumption)/i,
  },
  {
    key: "actualReturn",
    patterns: [/\bactual\s+return\s+on\s+plan\s+assets?\b/i],
    anti: /(?:\(%?\)|%|pct\b|ratio\b|rate\b)/i,
  },
  {
    key: "employerContributions",
    patterns: [/\bemployer\s+contributions?\b/i, /\bsponsor\s+(?:cash\s+)?contributions?\b/i],
    anti: /(?:\(%?\)|%|pct\b|ratio\b)/i,
  },
  {
    key: "avgRemainingServiceYrs",
    patterns: [
      /\b(?:average|avg\.?)\s+remaining\s+service(?:\s+(?:period|life|years?))?\b/i,
      /\bcorridor\s+amortization\s+period\b/i,
    ],
  },
  {
    key: "corridorAmortization",
    patterns: [
      /\b(?:10%\s+)?corridor\s+amortization\b/i,
      /\bamortization\s+of\s+(?:unrecognized\s+)?(?:actuarial\s+)?(?:net\s+)?(?:loss|gain)\b/i,
    ],
    anti: /\b(?:period|years?|yrs)\b/i,
  },
  {
    key: "netPeriodicBenefitCost",
    patterns: [
      /\bnet\s+periodic\s+(?:benefit|pension)\s+cost\b/i,
      /\bnpbc\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio\b)/i,
  },
  // PBO & Plan Assets (Beginning vs Ending) — RT145-02 hardened anti-guards
  {
    key: "beginningPbo",
    patterns: [
      /\bbeginning\s+(?:pbo|projected\s+benefit\s+obligation)\b/i,
      /\b(?:pbo|projected\s+benefit\s+obligation)\s*(?:,|\-|\s+)?\s*(?:beginning|opening|boy)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio\b|dv01|pv01|duration|rate|sensitivity)/i,
  },
  {
    key: "pbo",
    patterns: [
      /\b(?:ending\s+)?(?:projected\s+benefit\s+obligation|pbo)\b/i,
    ],
    anti: /\b(?:beginning|opening|boy|dv01|pv01|funded|ratio|%|pct|hedge|change|service|interest|actuarial|benefits?\s+paid|discount|rate|duration|amortization|corridor|unrecognized|npbc|cost|loss|gain|contribution|return|sensitivity|allocation|weight|volatility)\b/i,
  },
  {
    key: "abo",
    patterns: [/\b(?:ending\s+)?(?:accumulated\s+benefit\s+obligation|abo)\b/i],
    anti: /\b(?:funded|ratio|%|pct|dv01|pv01|duration|rate|service|interest|change|sensitivity|discount|cost|loss|gain)\b/i,
  },
  {
    key: "beginningPlanAssets",
    patterns: [
      /\bbeginning\s+(?:fair\s+value\s+of\s+)?plan\s+assets?\b/i,
      /\b(?:fair\s+value\s+of\s+)?plan\s+assets?\s*(?:,|\-|\s+)?\s*(?:beginning|opening|boy)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio\b|dv01|pv01|duration|return|eroa|allocation|weight)/i,
  },
  {
    key: "planAssets",
    patterns: [
      /\b(?:ending\s+)?(?:fair\s+value\s+of\s+)?plan\s+assets?\b/i,
      /\b(?:pension|trust)\s+plan\s+assets?\b/i,
    ],
    anti: /\b(?:beginning|opening|boy|return|eroa|dv01|pv01|ratio|%|pct|duration|allocation|weight|sensitivity|volatility|change|contribution|benefits?\s+paid|service|interest|cost|loss|gain)\b/i,
  },
];

// RT145-01: Gain-only label detector so positive "Actuarial Gain" / "Unrecognized Actuarial Gain" normalizes to negative (reduces PBO / creates negative corridor credit!)
function isGainOnlyLabel(label: string): boolean {
  return /\bgain\b/i.test(label) && !/\bloss\b/i.test(label);
}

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
    const cleaned = trimmed.replace(/\s*(?:years?|yrs?|y)$/i, "").trim();
    const parsed = parseFinancialNumber(cleaned, { allowYearLikeNumber: true });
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
  const labelSaysPct = /%|\bpct\b|\bpercent/i.test(label);
  if (key === "fundedRatioPct" || key === "aboFundedRatioPct" || key === "interestRateHedgeRatioPct") {
    if (!labelSaysPct && Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 2.5) return rawVal * 100;
    return rawVal;
  }
  if (!labelSaysPct && Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 1.0) return rawVal * 100;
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
  return undefined;
}

function detectCurrency(wb?: XlsxWorkbookModel, pdf?: PdfExtractionResult, override?: string): string {
  if (override && /^[A-Z]{3}$/.test(override.trim().toUpperCase())) return override.trim().toUpperCase();
  if (wb) {
    const ordered = wb.sheets
      .filter((s) => !/^_crossfoot_/i.test(s.name))
      .sort((a, b) => (EXPLICIT_LDI_SHEET_RE.test(b.name) ? 1 : 0) - (EXPLICIT_LDI_SHEET_RE.test(a.name) ? 1 : 0));
    for (const sheet of ordered) {
      for (const cell of sheet.cells.values()) {
        if (typeof cell.cachedValue === "string") {
          const t = detectCurrencyFromTextStrict(cell.cachedValue);
          if (t) return t;
        }
        if (cell.numFmt) {
          const f = detectCurrencyFromNumFmt(cell.numFmt);
          if (f) return f;
        }
      }
    }
  }
  if (pdf) {
    const joined = [
      ...pdf.tables.flatMap((t) => [t.title, t.bannerText ?? "", ...t.headers]),
      ...pdf.narrativeClaims.map((n) => `${n.label} ${n.rawText}`),
    ].join("\n");
    const t = detectCurrencyFromTextStrict(joined);
    if (t) return t;
  }
  return "USD";
}

function detectRowScaleMultiplier(label: string, sheetBannerScale: number): number {
  // RT145-05: Check explicit unscaled / actual override BEFORE banner scale, and support full ISO currencies (CHF/CAD/AUD/JPY/etc.) & ($ in actual)!
  const l = label.toLowerCase();
  const ccy = "(?:[\\$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|jpy|hkd|sgd|sek|nok|dkk|inr|cny|krw|brl|mxn|zar)";
  if (new RegExp(`\\(\\s*(?:${ccy}\\s*)?(?:(?:in\\s+)?(?:actual|units?|exact|dollars?)(?:\\s+(?:dollars?|units?|amounts?))?|${ccy})\\s*\\)`, "i").test(l)) {
    // Only treat pure `(CHF)` / `($)` without m/bn/k as 1x unscaled
    if (!/\b(?:bn|b|billions?|mm|mn|m|millions?|k|thousands?|000s?)\b/i.test(l)) return 1;
  }
  const bannerFromLbl = Number(detectScaleBanner(label));
  if (Number.isFinite(bannerFromLbl) && bannerFromLbl > 1) return bannerFromLbl;
  if (new RegExp(`\\(\\s*(?:${ccy}\\s*)?(?:in\\s+)?(?:bn|b|billions?)\\s*\\)`, "i").test(l)) return 1e9;
  if (new RegExp(`\\(\\s*(?:${ccy}\\s*)?(?:in\\s+)?(?:mm|m|mn|millions?)\\s*\\)`, "i").test(l)) return 1e6;
  if (new RegExp(`\\(\\s*(?:${ccy}\\s*)?(?:in\\s+)?(?:k|thousands?|000s?)\\s*\\)`, "i").test(l)) return 1e3;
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
  // RT145-06: Replace underscores with spaces so sheet names like "Pension_LDI_FY2026" match \bFY2026!
  const s = normalizeLabel(header).replace(/_/g, " ");
  if (!s) return undefined;
  const q1 = s.match(/\bQ([1-4])[\s'\-]*(?:20)?(\d{2})\b/i) ?? s.match(/\b([1-4])Q[\s'\-]*(?:20)?(\d{2})\b/i);
  if (q1) return (2000 + Number(q1[2])) * 10 + Number(q1[1]);
  const fy = s.match(/\b(?:FY|CY|YE)[\s'\-]*(?:20)?(\d{2})(?:E|A|P)?\b/i);
  if (fy) return (2000 + Number(fy[1])) * 10 + 5;
  const yr = s.match(/\b(20\d{2}|199\d)\b/);
  if (yr) return Number(yr[1]) * 10 + 5;
  return undefined;
}

const MANDATE_SUBTOTAL_SKIP_RE = /^(?:sub[\s-]*total|subtotal)(?:\s*[\-–—:]\s*.*|\s+.*)?$/i;

const MANDATE_TOTAL_STOP_RE =
  /^(?:total(?:\s+(?:plan\s+assets?|portfolio|ldi|mandates?|trust|all))?|grand\s*total|sum(?:\s+of\s+mandates)?)(?:\s*\([^)]*\))?$/i;

interface MandateTableFooting {
  sheet: string;
  tableIdx: number;
  start: number;
  end: number;
  marketValue?: ExtractedField;
  weightPct?: ExtractedField;
  dv01?: ExtractedField;
}

function parseSheetFieldsAndMandates(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  mandates: LdiMandateRow[],
  mandateFootings: MandateTableFooting[],
  tableCounter: { next: number },
  isExplicitSheet: boolean,
  warnings: string[],
): void {
  const rawRowCount = sheet.rowCount || 200;
  const rawColCount = sheet.colCount || 20;
  const maxRow = Math.min(rawRowCount, 300);
  const maxCol = Math.min(rawColCount, 26);
  if (rawRowCount > 300 || rawColCount > 26) {
    warnings.push(`Sheet "${sheet.name}" (${rawRowCount}×${rawColCount}) exceeded scan bounds (300×26); rows/columns beyond 300×26 were not inspected.`);
  }

  let bannerScale = 1;
  for (let r = 1; r <= Math.min(8, maxRow); r++) {
    for (let c = 1; c <= Math.min(8, maxCol); c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${r}`);
      if (typeof cell?.cachedValue === "string") {
        const sc = Math.max(Number(detectScaleBanner(cell.cachedValue)) || 1, detectRowScaleMultiplier(cell.cachedValue, 1));
        if (Number.isFinite(sc) && sc > 1) {
          bannerScale = sc;
          break;
        }
      }
    }
    if (bannerScale > 1) break;
  }

  const mandateRowSet = new Set<number>();
  type MandateCols = Partial<Record<"name" | "sleeve" | "mv" | "weight" | "dur" | "dv01", number>>;

  let rScan = 1;
  while (rScan <= maxRow) {
    const cand: MandateCols = {};
    let hits = 0;
    for (let c = 1; c <= maxCol; c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${rScan}`);
      const txt = typeof cell?.cachedValue === "string" ? normalizeLabel(cell.cachedValue) : "";
      if (!txt || txt.length > 60) continue;
      if (cand.name === undefined && /\b(?:mandate|manager|fund|strategy|asset\s+class|portfolio\s+sleeve)\b/i.test(txt)) {
        cand.name = c;
      } else if (cand.sleeve === undefined && /\b(?:sleeve|bucket|category|role|ldi\s*\/\s*growth)\b/i.test(txt)) {
        cand.sleeve = c;
      } else if (cand.mv === undefined && /\b(?:market\s+value|mv|nav|aum|fair\s+value|balance)\b/i.test(txt) && !/(?:%|pct|weight)/i.test(txt)) {
        cand.mv = c;
        hits++;
      } else if (cand.weight === undefined && /\b(?:weight|allocation|share)\b/i.test(txt)) {
        cand.weight = c;
        hits++;
      } else if (cand.dur === undefined && /\b(?:mod(?:ified)?\s+)?dur(?:ation)?\b/i.test(txt)) {
        cand.dur = c;
        hits++;
      } else if (cand.dv01 === undefined && /\b(?:dv01|pv01)\b/i.test(txt)) {
        cand.dv01 = c;
        hits++;
      }
    }

    const hasLdiScheduleEvidence = isExplicitSheet || cand.sleeve !== undefined || cand.dv01 !== undefined || cand.dur !== undefined;
    if (cand.name !== undefined && hits >= 2 && cand.mv !== undefined && hasLdiScheduleEvidence) {
      const hdrRow = rScan;
      mandateRowSet.add(hdrRow);
      const colScale = (colIdx?: number): number => {
        if (colIdx === undefined) return bannerScale;
        const hCell = sheet.cells.get(`${colIndexToLetter(colIdx)}${hdrRow}`);
        const hTxt = typeof hCell?.cachedValue === "string" ? hCell.cachedValue : "";
        return detectRowScaleMultiplier(hTxt, bannerScale);
      };
      const mvScale = colScale(cand.mv);
      const dvScale = colScale(cand.dv01);
      const wHdrTxt = cand.weight !== undefined && typeof sheet.cells.get(`${colIndexToLetter(cand.weight)}${hdrRow}`)?.cachedValue === "string"
        ? normalizeLabel(String(sheet.cells.get(`${colIndexToLetter(cand.weight)}${hdrRow}`)!.cachedValue))
        : "";
      const start = mandates.length;
      const curTableIdx = tableCounter.next++;
      let totMv: ExtractedField | undefined;
      let totWeight: ExtractedField | undefined;
      let totDv01: ExtractedField | undefined;

      let blankStreak = 0;
      let r = hdrRow + 1;
      for (; r <= maxRow; r++) {
        const nCell = sheet.cells.get(`${colIndexToLetter(cand.name)}${r}`);
        const rawName = typeof nCell?.cachedValue === "string" ? normalizeLabel(nCell.cachedValue) : "";
        if (!rawName) {
          blankStreak++;
          if (blankStreak >= 2) break;
          continue;
        }
        blankStreak = 0;

        const readMoney = (colIdx: number | undefined, scale: number) => {
          if (colIdx === undefined) return { val: undefined, ref: undefined };
          const addr = `${colIndexToLetter(colIdx)}${r}`;
          const cell = sheet.cells.get(addr);
          const p = getParsedCellVal(cell);
          if (!p) return { val: undefined, ref: undefined };
          if (p.isZeroDash) return { val: 0, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
          return { val: p.hasExplicitScale ? p.value : p.value * scale, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
        };
        const readPct = (colIdx: number | undefined, hdrText: string) => {
          if (colIdx === undefined) return { val: undefined, ref: undefined };
          const addr = `${colIndexToLetter(colIdx)}${r}`;
          const cell = sheet.cells.get(addr);
          const p = getParsedCellVal(cell);
          if (!p) return { val: undefined, ref: undefined };
          if (p.isZeroDash) return { val: 0, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
          const hdrSaysPct = /%|\bpct\b|\bpercent/i.test(hdrText);
          const val = p.isPercent
            ? p.value
            : isPercentFormat(cell?.numFmt)
              ? p.value * 100
              : !hdrSaysPct && p.value > 0 && p.value <= 1.0
                ? p.value * 100
                : p.value;
          return { val, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
        };
        const readNum = (colIdx: number | undefined) => {
          if (colIdx === undefined) return { val: undefined, ref: undefined };
          const addr = `${colIndexToLetter(colIdx)}${r}`;
          const cell = sheet.cells.get(addr);
          const p = getParsedCellVal(cell);
          if (!p) return { val: undefined, ref: undefined };
          return { val: p.isZeroDash ? 0 : p.value, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
        };

        if (MANDATE_SUBTOTAL_SKIP_RE.test(rawName)) {
          mandateRowSet.add(r);
          continue;
        }
        if (MANDATE_TOTAL_STOP_RE.test(rawName)) {
          mandateRowSet.add(r);
          const mv = readMoney(cand.mv, mvScale);
          const wt = readPct(cand.weight, wHdrTxt);
          const dv = readMoney(cand.dv01, dvScale);
          if (mv.val !== undefined && mv.ref) totMv = { value: mv.val, ref: mv.ref, score: 10 };
          if (wt.val !== undefined && wt.ref) totWeight = { value: wt.val, ref: wt.ref, score: 10 };
          if (dv.val !== undefined && dv.ref) totDv01 = { value: dv.val, ref: dv.ref, score: 10 };
          break;
        }
        mandateRowSet.add(r);

        const mv = readMoney(cand.mv, mvScale);
        const wt = readPct(cand.weight, wHdrTxt);
        const dur = readNum(cand.dur);
        const dv = readMoney(cand.dv01, dvScale);
        const slCell = cand.sleeve !== undefined ? sheet.cells.get(`${colIndexToLetter(cand.sleeve)}${r}`) : undefined;
        const sleeve = typeof slCell?.cachedValue === "string" ? normalizeLabel(slCell.cachedValue) : undefined;

        if (mv.val !== undefined || wt.val !== undefined) {
          const refs: LdiMandateRow["refs"] = {};
          if (mv.ref) refs.marketValue = mv.ref;
          if (wt.ref) refs.weightPct = wt.ref;
          if (dur.ref) refs.durationYrs = dur.ref;
          if (dv.ref) refs.dv01 = dv.ref;
          mandates.push({
            mandateName: rawName,
            row: r,
            tableIdx: curTableIdx,
            sleeve,
            marketValue: mv.val,
            weightPct: wt.val,
            durationYrs: dur.val,
            dv01: dv.val,
            refs,
          });
        }
      }
      if (mandates.length > start && (totMv || totWeight || totDv01)) {
        mandateFootings.push({
          sheet: sheet.name,
          tableIdx: curTableIdx,
          start,
          end: mandates.length,
          marketValue: totMv,
          weightPct: totWeight,
          dv01: totDv01,
        });
      }
      rScan = r + 1;
      continue;
    }
    rScan++;
  }

  // Latest-period column detection
  let preferredPeriodCol: number | undefined;
  let bestPeriodCount = 0;
  for (let r = 1; r <= Math.min(12, maxRow); r++) {
    if (mandateRowSet.has(r)) continue;
    let pCount = 0;
    let bestRank = -1;
    let bestCol: number | undefined;
    for (let c = 1; c <= maxCol; c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${r}`);
      if (typeof cell?.cachedValue !== "string") continue;
      const rank = parsePeriodSortRank(cell.cachedValue);
      if (rank !== undefined) {
        pCount++;
        if (rank > bestRank) {
          bestRank = rank;
          bestCol = c;
        }
      }
    }
    if (pCount >= 2 && pCount >= bestPeriodCount && bestCol !== undefined) {
      bestPeriodCount = pCount;
      preferredPeriodCol = bestCol;
    }
  }

  for (let r = 1; r <= maxRow; r++) {
    if (mandateRowSet.has(r)) continue;
    for (let c = 1; c <= Math.min(6, maxCol); c++) {
      const lblCell = sheet.cells.get(`${colIndexToLetter(c)}${r}`);
      if (typeof lblCell?.cachedValue !== "string") continue;
      const label = normalizeLabel(lblCell.cachedValue);
      const key = matchFieldKey(label);
      if (!key) continue;

      let valCell: XlsxCellModel | undefined;
      let valAddr = "";
      let parsedVal: CellNumericParse | undefined;

      if (preferredPeriodCol !== undefined && preferredPeriodCol > c) {
        const pAddr = `${colIndexToLetter(preferredPeriodCol)}${r}`;
        const pCell = sheet.cells.get(pAddr);
        const pParsed = getParsedCellVal(pCell);
        if (pParsed) {
          valCell = pCell;
          valAddr = pAddr;
          parsedVal = pParsed.isZeroDash ? { ...pParsed, value: 0 } : pParsed;
        } else {
          continue;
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
            if (!/^(?:\$|€|£|%|bps|yrs?|years?|x|\$m|\$b|\$bn|\$mm|usd|eur|gbp|jpy)$/i.test(cand.cachedValue.trim())) break;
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
      // RT145-04: Reject currency-formatted or explicitly scaled monetary cells for PCT_FIELDS!
      if (PCT_FIELDS.has(key) && !parsedVal.isPercent && !isPercentFormat(valCell.numFmt)) {
        if (parsedVal.hasExplicitScale || (valCell.numFmt && detectCurrencyFromNumFmt(valCell.numFmt))) continue;
      }

      // RT145-05: Also inspect column header scale if present in top 4 rows
      let colHeaderScale = bannerScale;
      if (MONETARY_FIELDS.has(key) && !parsedVal.hasExplicitScale) {
        const valColIdx = valCell.col;
        for (let hr = 1; hr <= Math.min(4, r - 1); hr++) {
          const hc = sheet.cells.get(`${colIndexToLetter(valColIdx)}${hr}`);
          if (typeof hc?.cachedValue === "string") {
            const hs = detectRowScaleMultiplier(hc.cachedValue, -1);
            if (hs > 0) {
              colHeaderScale = hs;
              break;
            }
          }
        }
      }

      let finalVal = parsedVal.value;
      if (PCT_FIELDS.has(key)) {
        finalVal = normalizePctValue(parsedVal.value, valCell.numFmt, label, key, parsedVal.isPercent);
      } else if (MONETARY_FIELDS.has(key)) {
        const scale = parsedVal.hasExplicitScale ? 1 : detectRowScaleMultiplier(label, colHeaderScale);
        finalVal = parsedVal.value * scale;
      }
      // RT145-01: Gain-only labels ("Actuarial Gain", "Unrecognized Actuarial Gain") invert positive amounts to negative polarity!
      if ((key === "actuarialLossGain" || key === "unrecognizedGainLoss") && isGainOnlyLabel(label) && finalVal > 0) {
        finalVal = -finalVal;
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

function pdfCellUnscaledValue(
  cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number],
): number {
  if (cell.parsed.isZeroDash) return 0;
  if (cell.scaleSource === "banner" || (cell.appliedScale > 1n && cell.parsed.scaleMultiplier === cell.appliedScale)) {
    return Number(cell.parsed.displayedValueMicro) / 1_000_000;
  }
  return Number(cell.parsed.valueMicro) / 1_000_000;
}

function pdfCellMonetaryValue(
  cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number],
  rowLabel: string,
  tblScale: number,
): number {
  const raw = Number(cell.parsed.valueMicro) / 1_000_000;
  if (cell.parsed.scaleMultiplier > 1n || cell.scaleSource !== "none") return raw;
  if (cell.appliedScale > 1n) return raw * Number(cell.appliedScale);
  return raw * detectRowScaleMultiplier(rowLabel, tblScale);
}

function parsePdfLdi(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  mandates: LdiMandateRow[],
  mandateFootings: MandateTableFooting[],
  tableCounter: { next: number },
): void {
  let docScale = 1;
  for (const tbl of pdf.tables) {
    const s = Math.max(Number(tbl.bannerScale) || 1, Number(detectScaleBanner(`${tbl.title} ${tbl.bannerText ?? ""}`)) || 1, detectRowScaleMultiplier(`${tbl.title} ${tbl.bannerText ?? ""}`, 1));
    if (s > docScale) docScale = s;
  }

  for (const tbl of pdf.tables) {
    const pageLabel = `Page ${tbl.page}`;
    const ownTblScale = Math.max(Number(tbl.bannerScale) || 1, Number(detectScaleBanner(`${tbl.title} ${tbl.bannerText ?? ""}`)) || 1, detectRowScaleMultiplier(`${tbl.title} ${tbl.bannerText ?? ""}`, 1));
    const tblScale = ownTblScale > 1 ? ownTblScale : docScale;
    const hdrs = tbl.headers.map((h) => normalizeLabel(h));
    const allCols = tbl.rows.flatMap((r) => r.cells.map((c) => c.colIndex));
    const minCol = allCols.length > 0 ? Math.min(...allCols) : 0;
    const firstIsLabel = hdrs.length > 0 && /\b(?:mandate|manager|fund|strategy|sleeve|metric|parameter|item|line\s*item)\b/i.test(hdrs[0]!);
    const offset = firstIsLabel && minCol === 0 ? -1 : 0;

    let mvCol = -1;
    let wtCol = -1;
    let durCol = -1;
    let dvCol = -1;
    // RT145-03: Also track which header names map to numeric columns when text columns (e.g. "Sleeve") emit no numeric cell
    const numericHdrIdxMap = new Map<string, number>();
    let numSeq = minCol;
    for (let hi = 0; hi < hdrs.length; hi++) {
      const h = hdrs[hi]!;
      const isTextOnlyHdr =
        (hi === 0 && firstIsLabel) ||
        /\b(?:sleeve|category|asset\s+class|bucket|type|manager\s+type|strategy\s+type|notes?)\b/i.test(h);
      const ci = hi + offset;
      if (ci >= 0) {
        if (mvCol < 0 && /\b(?:market\s+value|mv|nav|aum|fair\s+value)\b/i.test(h)) mvCol = ci;
        else if (wtCol < 0 && /\b(?:weight|allocation|share)\b/i.test(h)) wtCol = ci;
        else if (durCol < 0 && /\b(?:mod(?:ified)?\s+)?dur(?:ation)?\b/i.test(h)) durCol = ci;
        else if (dvCol < 0 && /\b(?:dv01|pv01)\b/i.test(h)) dvCol = ci;
      }
      if (!isTextOnlyHdr) {
        if (!numericHdrIdxMap.has("mv") && /\b(?:market\s+value|mv|nav|aum|fair\s+value)\b/i.test(h)) numericHdrIdxMap.set("mv", numSeq);
        else if (!numericHdrIdxMap.has("wt") && /\b(?:weight|allocation|share)\b/i.test(h)) numericHdrIdxMap.set("wt", numSeq);
        else if (!numericHdrIdxMap.has("dur") && /\b(?:mod(?:ified)?\s+)?dur(?:ation)?\b/i.test(h)) numericHdrIdxMap.set("dur", numSeq);
        else if (!numericHdrIdxMap.has("dv") && /\b(?:dv01|pv01)\b/i.test(h)) numericHdrIdxMap.set("dv", numSeq);
        numSeq++;
      }
    }
    const maxColSeen = allCols.length > 0 ? Math.max(...allCols) : -1;
    const hasShiftedTextCols = maxColSeen >= 0 && Math.max(mvCol, wtCol, durCol, dvCol) > maxColSeen;
    if (hasShiftedTextCols) {
      mvCol = numericHdrIdxMap.get("mv") ?? mvCol;
      wtCol = numericHdrIdxMap.get("wt") ?? wtCol;
      durCol = numericHdrIdxMap.get("dur") ?? durCol;
      dvCol = numericHdrIdxMap.get("dv") ?? dvCol;
    }

    if (mvCol >= 0 && (wtCol >= 0 || dvCol >= 0 || durCol >= 0)) {
      const curIdx = tableCounter.next++;
      const start = mandates.length;
      let totMv: ExtractedField | undefined;
      let totWt: ExtractedField | undefined;
      let totDv: ExtractedField | undefined;
      const wtHdr = hdrs.find((h) => /\b(?:weight|allocation|share)\b/i.test(h)) ?? "";
      for (const r of tbl.rows) {
        const name = normalizeLabel(r.label);
        if (!name) continue;
        if (MANDATE_SUBTOTAL_SKIP_RE.test(name)) continue;
        const byCol = new Map(r.cells.map((c) => [c.colIndex, c]));
        // RT145-03: Prefer direct cell.colHeader matching when populated, falling back to aligned colIndex!
        const findByHdr = (re: RegExp, fallbackIdx: number) => {
          const byH = r.cells.find((c) => c.colHeader && re.test(normalizeLabel(c.colHeader)));
          return byH ?? (fallbackIdx >= 0 ? byCol.get(fallbackIdx) : undefined);
        };
        const mvC = findByHdr(/\b(?:market\s+value|mv|nav|aum|fair\s+value)\b/i, mvCol);
        const wtC = findByHdr(/\b(?:weight|allocation|share)\b/i, wtCol);
        const dC = findByHdr(/\b(?:mod(?:ified)?\s+)?dur(?:ation)?\b/i, durCol);
        const dvC = findByHdr(/\b(?:dv01|pv01)\b/i, dvCol);
        const mv = mvC ? (mvC.parsed.isZeroDash ? 0 : pdfCellMonetaryValue(mvC, name, tblScale)) : undefined;
        const rawWt = wtC ? pdfCellUnscaledValue(wtC) : undefined;
        const wt =
          rawWt !== undefined
            ? wtC!.parsed.isPercent || /%/.test(wtC!.rawText) || /%|\bpct\b/i.test(wtHdr)
              ? rawWt
              : rawWt > 0 && rawWt <= 1
                ? rawWt * 100
                : rawWt
            : undefined;
        const dur = dC ? pdfCellUnscaledValue(dC) : undefined;
        const dv = dvC ? (dvC.parsed.isZeroDash ? 0 : pdfCellMonetaryValue(dvC, name, tblScale)) : undefined;
        const refBase: LdiCellRef = { sheet: pageLabel, address: `${tbl.id}:R${r.rowIndex + 1}`, label: name, sourceKind: "pdf" };
        if (MANDATE_TOTAL_STOP_RE.test(name)) {
          if (mv !== undefined) totMv = { value: mv, ref: refBase, score: 10 };
          if (wt !== undefined) totWt = { value: wt, ref: refBase, score: 10 };
          if (dv !== undefined) totDv = { value: dv, ref: refBase, score: 10 };
          break;
        }
        if (mv !== undefined || wt !== undefined) {
          mandates.push({
            mandateName: name,
            row: r.rowIndex + 1,
            tableIdx: curIdx,
            marketValue: mv,
            weightPct: wt,
            durationYrs: dur,
            dv01: dv,
            refs: {
              ...(mv !== undefined ? { marketValue: refBase } : {}),
              ...(wt !== undefined ? { weightPct: refBase } : {}),
              ...(dur !== undefined ? { durationYrs: refBase } : {}),
              ...(dv !== undefined ? { dv01: refBase } : {}),
            },
          });
        }
      }
      if (mandates.length > start && (totMv || totWt || totDv)) {
        mandateFootings.push({ sheet: pageLabel, tableIdx: curIdx, start, end: mandates.length, marketValue: totMv, weightPct: totWt, dv01: totDv });
      }
      continue;
    }

    let targetPdfCol: number | undefined;
    let bestRank = -1;
    let pCount = 0;
    for (let hi = 0; hi < hdrs.length; hi++) {
      const rank = parsePeriodSortRank(hdrs[hi]!);
      if (rank !== undefined) {
        pCount++;
        const ci = hi + offset;
        if (ci >= 0 && rank > bestRank) {
          bestRank = rank;
          targetPdfCol = ci;
        }
      }
    }
    if (pCount < 2) targetPdfCol = undefined;

    for (const r of tbl.rows) {
      const lbl = normalizeLabel(r.label);
      const key = matchFieldKey(lbl);
      if (!key || r.cells.length === 0) continue;
      const cell = targetPdfCol !== undefined ? r.cells.find((c) => c.colIndex === targetPdfCol) : (r.cells.find((c) => !c.parsed.isZeroDash) ?? r.cells[0]);
      if (!cell) continue;
      const rawNum = MONETARY_FIELDS.has(key)
        ? (cell.parsed.isZeroDash ? 0 : Number(cell.parsed.valueMicro) / 1_000_000)
        : pdfCellUnscaledValue(cell);
      if (!Number.isFinite(rawNum)) continue;
      const rawIsBps = Boolean(cell.parsed.isBps || /\bbps\b|\bbasis\s*points?\b/i.test(cell.rawText));
      if (MONETARY_FIELDS.has(key) && (cell.parsed.isPercent || /%/.test(cell.rawText) || rawIsBps)) continue;
      if (PCT_FIELDS.has(key) && !cell.parsed.isPercent && !/%/.test(cell.rawText) && cell.parsed.scaleMultiplier > 1n && cell.scaleSource !== "banner") continue;

      let finalVal = rawNum;
      if (PCT_FIELDS.has(key)) {
        finalVal = normalizePctValue(rawNum, undefined, lbl, key, Boolean(cell.parsed.isPercent || /%/.test(cell.rawText)));
      } else if (MONETARY_FIELDS.has(key)) {
        finalVal = pdfCellMonetaryValue(cell, lbl, tblScale);
      }
      if ((key === "actuarialLossGain" || key === "unrecognizedGainLoss") && isGainOnlyLabel(lbl) && finalVal > 0) {
        finalVal = -finalVal;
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
    // RT145-03: Guard !nc.parsed, reject bps on monetary narrative claims, and NEVER multiply unscaled prose by table docScale!
    if (!key || !nc.parsed || nc.parsed.isZeroDash) continue;
    const rawNum = MONETARY_FIELDS.has(key)
      ? Number(nc.parsed.valueMicro) / 1_000_000
      : Number(nc.parsed.displayedValueMicro) / 1_000_000;
    if (!Number.isFinite(rawNum)) continue;
    const ncIsBps = Boolean(nc.parsed.isBps || /\bbps\b|\bbasis\s*points?\b/i.test(nc.rawText));
    if (MONETARY_FIELDS.has(key) && (nc.parsed.isPercent || /%/.test(nc.rawText) || ncIsBps)) continue;
    if (PCT_FIELDS.has(key) && !nc.parsed.isPercent && !/%/.test(nc.rawText) && nc.parsed.scaleMultiplier > 1n) continue;
    let finalVal = rawNum;
    if (PCT_FIELDS.has(key)) {
      finalVal = normalizePctValue(rawNum, undefined, lbl, key, Boolean(nc.parsed.isPercent || /%/.test(nc.rawText)));
    } else if (MONETARY_FIELDS.has(key)) {
      finalVal = nc.parsed.scaleMultiplier > 1n ? rawNum : rawNum * detectRowScaleMultiplier(lbl, 1);
    }
    if ((key === "actuarialLossGain" || key === "unrecognizedGainLoss") && isGainOnlyLabel(lbl) && finalVal > 0) {
      finalVal = -finalVal;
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

export function formatLdiMoney(value: number | undefined, currency = "USD"): string {
  if (value === undefined || !Number.isFinite(value)) return "—";
  const sym = currency === "USD" ? "$" : currency === "EUR" ? "€" : currency === "GBP" ? "£" : currency === "JPY" ? "¥" : `${currency} `;
  const sign = value < 0 ? "-" : "";
  const abs = Math.abs(value);
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function safeOpt(v: number | undefined, fallback: number, min: number, max: number): number {
  if (v === undefined || !Number.isFinite(v) || v < min || v > max) return fallback;
  return v;
}

export function runPensionLdiAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: PensionLdiAuditOptions = {},
): PensionLdiAuditReport {
  const minFundedPct = safeOpt(options.minFundedPct, 90, 50, 150);
  const minHedgeRatioPct = safeOpt(options.minHedgeRatioPct, 70, 0, 120);
  const maxSingleMandateLimitPct = safeOpt(options.maxSingleMandatePct, 45, 10, 100);
  const maxDiscountRatePct = safeOpt(options.maxDiscountRatePct, 8.5, 1, 20);

  let sourceKind: "xlsx" | "pdf" | "none" = input.xlsxModel ? "xlsx" : input.pdfModel ? "pdf" : "none";
  let sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "No source";
  let currency = detectCurrency(input.xlsxModel, input.pdfModel, options.currency);
  const warnings: string[] = [];
  const checks: LdiAuditCheck[] = [];
  const fields = new Map<FieldKey, ExtractedField>();
  const mandates: LdiMandateRow[] = [];
  const mandateFootings: MandateTableFooting[] = [];
  const tableCounter = { next: 0 };

  let explicitSheetsCount = 0;
  if (input.xlsxModel) {
    const sheets = input.xlsxModel.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    const explicitSheets = sheets.filter((s) => EXPLICIT_LDI_SHEET_RE.test(s.name));
    explicitSheetsCount = explicitSheets.length;
    const sheetsToScanErrors = explicitSheets.length > 0 ? explicitSheets : sheets;

    // RT145-06: Parse each sheet into its OWN field map first, then rank sheets by (explicit, periodRank, coreAnchors)
    // so a prior-year formula sheet NEVER overwrites current-year hardcoded fields!
    const parsedSheets = sheets.map((s) => {
      const sFields = new Map<FieldKey, ExtractedField>();
      parseSheetFieldsAndMandates(s, sFields, mandates, mandateFootings, tableCounter, EXPLICIT_LDI_SHEET_RE.test(s.name), warnings);
      let sCore = 0;
      for (const k of CORE_UNAMBIGUOUS_LDI_ANCHORS) if (sFields.has(k)) sCore++;
      const sRank = parsePeriodSortRank(s.name) ?? 0;
      return { sheet: s, sFields, sCore, sRank, isExplicit: EXPLICIT_LDI_SHEET_RE.test(s.name) };
    });
    parsedSheets.sort((a, b) => {
      if ((b.isExplicit ? 1 : 0) !== (a.isExplicit ? 1 : 0)) return (b.isExplicit ? 1 : 0) - (a.isExplicit ? 1 : 0);
      if (b.sRank !== a.sRank) return b.sRank - a.sRank;
      return b.sCore - a.sCore;
    });
    const primaryRank = parsedSheets[0]?.sRank ?? 0;
    for (const ps of parsedSheets) {
      // RT145-06: Never bleed fields from a DIFFERENT dated fiscal period sheet (e.g. FY2025 into FY2026)!
      if (primaryRank > 0 && ps.sRank > 0 && ps.sRank !== primaryRank) continue;
      for (const [k, v] of ps.sFields.entries()) {
        if (!fields.has(k)) fields.set(k, v);
      }
    }

    let errIdx = 0;
    for (const s of sheetsToScanErrors) {
      for (const [addr, cell] of s.cells.entries()) {
        const err = cellHasError(cell);
        if (err) {
          errIdx++;
          if (errIdx <= 20) {
            checks.push({
              id: `LDI-ERR-${errIdx}`,
              kind: "LDI_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency,
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. Pension funded status, PBO roll-forward & LDI hedge ratios cannot rely on broken formulas.`,
              refs: [{ sheet: s.name, address: addr, label: err, sourceKind: "xlsx" }],
            });
          }
        }
      }
    }
    if (errIdx > 20) warnings.push(`Formula Integrity Gate truncated after 20 errors (${errIdx} total broken cells detected).`);
  }

  const countCoreAnchors = (map: Map<FieldKey, ExtractedField> = fields): number => {
    let n = 0;
    for (const k of CORE_UNAMBIGUOUS_LDI_ANCHORS) if (map.has(k)) n++;
    return n;
  };
  let coreAnchorCount = countCoreAnchors();

  if (input.pdfModel && (!input.xlsxModel || (coreAnchorCount < 2 && mandates.length === 0))) {
    const pdfFields = new Map<FieldKey, ExtractedField>();
    const pdfMandates: LdiMandateRow[] = [];
    const pdfFootings: MandateTableFooting[] = [];
    const pdfCounter = { next: 0 };
    parsePdfLdi(input.pdfModel, pdfFields, pdfMandates, pdfFootings, pdfCounter);
    const pdfCoreCount = countCoreAnchors(pdfFields);
    if (pdfCoreCount >= 2 || pdfMandates.length > 0 || !input.xlsxModel) {
      fields.clear();
      for (const [k, v] of pdfFields.entries()) fields.set(k, v);
      mandates.length = 0;
      mandates.push(...pdfMandates);
      mandateFootings.length = 0;
      mandateFootings.push(...pdfFootings);
      if (pdfCoreCount >= 2 || pdfMandates.length > 0) checks.length = 0;
      coreAnchorCount = pdfCoreCount;
      if (coreAnchorCount >= 2 || mandates.length > 0) {
        sourceKind = "pdf";
        sourceName = input.pdfModel.fileName;
        currency = detectCurrency(undefined, input.pdfModel, options.currency);
      }
    }
  }

  const getVal = (k: FieldKey): number | undefined => fields.get(k)?.value;
  const getRef = (k: FieldKey): LdiCellRef | undefined => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): LdiCellRef[] =>
    keys.map((k) => getRef(k)).filter((r): r is LdiCellRef => r !== undefined);

  if (coreAnchorCount < 2 && !(mandates.length > 0 && coreAnchorCount >= 1) && mandates.length < 2) {
    warnings.push(
      "Insufficient Pension LDI / Endowment anchors detected (need >= 2 among Plan Assets, PBO, ABO, Funded Status/Ratio, Service/Interest Cost, Corridor Amortization, NPBC, PBO/LDI DV01, Hedge Ratio, or an LDI Mandate Allocation schedule).",
    );
    // RT145-10: Unrelated non-LDI workbooks (0 explicit LDI sheets and 0 core LDI anchors) MUST return INCOMPLETE even if they contain formula errors!
    const hasRelevantErrors = (explicitSheetsCount > 0 || coreAnchorCount > 0) && checks.some((c) => c.status === "FAIL");
    const keptChecks = hasRelevantErrors ? checks : [];
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: hasRelevantErrors ? "FAIL" : "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: keptChecks.filter((c) => c.status === "FAIL").length,
      metrics: {
        currency,
        mandateCount: 0,
        ldiScore: 0,
        ldiGrade: "F",
      },
      checks: keptChecks,
      mandates: [],
      warnings,
    };
  }

  const scaleBase = Math.max(
    Math.abs(getVal("pbo") ?? 0),
    Math.abs(getVal("planAssets") ?? 0),
    Math.abs(getVal("beginningPbo") ?? 0),
    1,
  );
  const moneyTol =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : Math.max(1000, scaleBase * 0.001);

  const addCheck = (chk: Omit<LdiAuditCheck, "severity"> & { severity?: "GREEN" | "AMBER" | "RED" }) => {
    const severity: "GREEN" | "AMBER" | "RED" =
      chk.severity ?? (chk.status === "PASS" ? "GREEN" : chk.status === "WARNING" ? "AMBER" : "RED");
    checks.push({ ...chk, severity });
  };

  const planAssets = getVal("planAssets");
  const pbo = getVal("pbo");
  const abo = getVal("abo");
  const fundedStatus = getVal("fundedStatus");
  const fundedRatioPct = getVal("fundedRatioPct");
  const aboFundedRatioPct = getVal("aboFundedRatioPct");
  const beginningPbo = getVal("beginningPbo");
  const serviceCost = getVal("serviceCost");
  const interestCost = getVal("interestCost");
  const actuarialLossGain = getVal("actuarialLossGain");
  const benefitsPaid = getVal("benefitsPaid");
  const beginningPlanAssets = getVal("beginningPlanAssets");
  const actualReturn = getVal("actualReturn");
  const expectedReturn = getVal("expectedReturn");
  const employerContributions = getVal("employerContributions");
  const discountRatePct = getVal("discountRatePct");
  const eroaRatePct = getVal("eroaRatePct");
  const unrecognizedGainLoss = getVal("unrecognizedGainLoss");
  const avgRemainingServiceYrs = getVal("avgRemainingServiceYrs");
  const corridorAmortization = getVal("corridorAmortization");
  const netPeriodicBenefitCost = getVal("netPeriodicBenefitCost");
  const pboDv01 = getVal("pboDv01");
  const ldiHedgeDv01 = getVal("ldiHedgeDv01");
  const unhedgedDv01 = getVal("unhedgedDv01");
  const interestRateHedgeRatioPct = getVal("interestRateHedgeRatioPct");
  const ldiAllocationPct = getVal("ldiAllocationPct");
  const returnSeekingAllocationPct = getVal("returnSeekingAllocationPct");

  const primarySheet =
    getRef("pbo")?.sheet ??
    getRef("planAssets")?.sheet ??
    getRef("interestRateHedgeRatioPct")?.sheet ??
    mandates[0]?.refs?.marketValue?.sheet ??
    "Pension_LDI";

  // ── 1. FUNDED STATUS & ERISA / PPA SOLVENCY PROOFS ──
  if (pbo !== undefined && pbo <= 0) {
    addCheck({
      id: "LDI-PBO-NONPOS",
      kind: "LDI_FUNDED_STATUS",
      sheetName: getRef("pbo")?.sheet ?? primarySheet,
      category: "Funded Status & Solvency",
      title: "Projected Benefit Obligation (PBO) Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: pbo,
      variance: pbo,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `PBO (${formatLdiMoney(pbo, currency)}) is <= 0 — funded ratio cannot be certified.`,
      refs: collectRefs("pbo"),
    });
  }
  if (planAssets !== undefined && planAssets < 0) {
    addCheck({
      id: "LDI-ASSETS-NEG",
      kind: "LDI_FUNDED_STATUS",
      sheetName: getRef("planAssets")?.sheet ?? primarySheet,
      category: "Funded Status & Solvency",
      title: "Fair Value of Plan Assets Cannot Be Negative",
      expectedValue: 0,
      actualValue: planAssets,
      variance: planAssets,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Plan Assets (${formatLdiMoney(planAssets, currency)}) is negative.`,
      refs: collectRefs("planAssets"),
    });
  }

  const effFundedStatus = fundedStatus ?? (planAssets !== undefined && pbo !== undefined ? planAssets - pbo : undefined);
  if (planAssets !== undefined && pbo !== undefined && fundedStatus !== undefined) {
    const expFs = planAssets - pbo;
    const variance = fundedStatus - expFs;
    const pass = Math.abs(variance) <= moneyTol;
    addCheck({
      id: "LDI-FUNDED-BRIDGE",
      kind: "LDI_FUNDED_STATUS",
      sheetName: getRef("fundedStatus")?.sheet ?? primarySheet,
      category: "Funded Status & Solvency",
      title: "Net Funded Status Bridge (Fair Value of Plan Assets − PBO)",
      expectedValue: expFs,
      actualValue: fundedStatus,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Plan Assets (${formatLdiMoney(planAssets, currency)}) − PBO (${formatLdiMoney(pbo, currency)}) = ${formatLdiMoney(expFs, currency)} vs Reported Funded Status ${formatLdiMoney(fundedStatus, currency)}.`,
      refs: collectRefs("planAssets", "pbo", "fundedStatus"),
    });
  }

  let effFundedRatioPct = fundedRatioPct;
  if (planAssets !== undefined && pbo !== undefined && pbo > 0) {
    const expFr = (planAssets / pbo) * 100;
    effFundedRatioPct = effFundedRatioPct ?? expFr;
    if (fundedRatioPct !== undefined) {
      const variance = fundedRatioPct - expFr;
      const pass = Math.abs(variance) <= 0.15;
      addCheck({
        id: "LDI-FUNDED-RATIO-PROOF",
        kind: "LDI_FUNDED_STATUS",
        sheetName: getRef("fundedRatioPct")?.sheet ?? primarySheet,
        category: "Funded Status & Solvency",
        title: "PBO Funded Ratio Proof (Plan Assets / PBO)",
        expectedValue: expFr,
        actualValue: fundedRatioPct,
        variance,
        unit: "PCT",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `Plan Assets / PBO = ${expFr.toFixed(2)}% vs Reported ${fundedRatioPct.toFixed(2)}%.`,
        refs: collectRefs("planAssets", "pbo", "fundedRatioPct"),
      });
    }
  }

  if (effFundedRatioPct !== undefined) {
    const isFail = effFundedRatioPct < 80;
    const isWarn = !isFail && effFundedRatioPct < minFundedPct;
    // RT145-11: When failing the non-overridable ERISA 80% At-Risk floor, measure expected/variance against max(minFundedPct, 80) so variance is never contradictory!
    const effFloor = isFail ? Math.max(minFundedPct, 80) : minFundedPct;
    addCheck({
      id: "LDI-ERISA-FUNDED-GATE",
      kind: "LDI_FUNDED_STATUS",
      sheetName: getRef("fundedRatioPct")?.sheet ?? getRef("pbo")?.sheet ?? primarySheet,
      category: "Funded Status & Solvency",
      title: `ERISA / PPA Pension Funding Gate (>= ${minFundedPct.toFixed(0)}%, non-overridable FAIL < 80% At-Risk)`,
      expectedValue: effFloor,
      actualValue: effFundedRatioPct,
      variance: effFundedRatioPct - effFloor,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `ERISA AT-RISK BREACH: Funded Ratio (${effFundedRatioPct.toFixed(2)}%) < 80% — mandatory IRC §436 benefit restrictions & PBGC VRP acceleration!`
        : isWarn
          ? `WATCH: Funded Ratio (${effFundedRatioPct.toFixed(2)}%) is below ${minFundedPct.toFixed(0)}% target glidepath threshold.`
          : `PASS: Funded Ratio (${effFundedRatioPct.toFixed(2)}%) exceeds ${minFundedPct.toFixed(0)}% LDI target.`,
      refs: collectRefs("fundedRatioPct", "planAssets", "pbo"),
    });
  }

  // RT145-07: Explicit FAIL for negative ABO
  if (abo !== undefined && abo < 0) {
    addCheck({
      id: "LDI-ABO-NEG",
      kind: "LDI_FUNDED_STATUS",
      sheetName: getRef("abo")?.sheet ?? primarySheet,
      category: "Funded Status & Solvency",
      title: "Accumulated Benefit Obligation (ABO) Cannot Be Negative",
      expectedValue: 0,
      actualValue: abo,
      variance: abo,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `ABO (${formatLdiMoney(abo, currency)}) is negative — invalid actuarial obligation.`,
      refs: collectRefs("abo"),
    });
  }

  if (abo !== undefined && abo >= 0 && pbo !== undefined && pbo > 0) {
    const pass = abo <= pbo + moneyTol;
    addCheck({
      id: "LDI-ABO-LE-PBO",
      kind: "LDI_FUNDED_STATUS",
      sheetName: getRef("abo")?.sheet ?? primarySheet,
      category: "Funded Status & Solvency",
      title: "Actuarial Hierarchy Proof (ABO <= PBO)",
      expectedValue: pbo,
      actualValue: abo,
      variance: abo - pbo,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `PASS: ABO (${formatLdiMoney(abo, currency)}) <= PBO (${formatLdiMoney(pbo, currency)}).`
        : `VIOLATION: ABO (${formatLdiMoney(abo, currency)}) exceeds PBO (${formatLdiMoney(pbo, currency)}) — impossible under positive salary progression!`,
      refs: collectRefs("abo", "pbo"),
    });
  }
  if (abo !== undefined && abo > 0 && planAssets !== undefined && aboFundedRatioPct !== undefined) {
    const expAboFr = (planAssets / abo) * 100;
    const variance = aboFundedRatioPct - expAboFr;
    addCheck({
      id: "LDI-ABO-RATIO-PROOF",
      kind: "LDI_FUNDED_STATUS",
      sheetName: getRef("aboFundedRatioPct")?.sheet ?? primarySheet,
      category: "Funded Status & Solvency",
      title: "ABO Funded Ratio Proof (Plan Assets / ABO)",
      expectedValue: expAboFr,
      actualValue: aboFundedRatioPct,
      variance,
      unit: "PCT",
      currency,
      status: Math.abs(variance) <= 0.15 ? "PASS" : "FAIL",
      detail: `Plan Assets / ABO = ${expAboFr.toFixed(2)}% vs Reported ${aboFundedRatioPct.toFixed(2)}%.`,
      refs: collectRefs("planAssets", "abo", "aboFundedRatioPct"),
    });
  }

  // ── 2. ASC 715 PBO & PLAN ASSET ROLL-FORWARD BRIDGES ──
  // RT145-07: Explicit FAIL gates for non-positive beginning PBO / Plan Assets
  if (beginningPbo !== undefined && beginningPbo <= 0) {
    addCheck({
      id: "LDI-BEG-PBO-NONPOS",
      kind: "LDI_ROLLFORWARD",
      sheetName: getRef("beginningPbo")?.sheet ?? primarySheet,
      category: "ASC 715 Actuarial Roll-Forward",
      title: "Beginning PBO Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: beginningPbo,
      variance: beginningPbo,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Beginning PBO (${formatLdiMoney(beginningPbo, currency)}) is <= 0 — interest cost & roll-forward cannot be certified.`,
      refs: collectRefs("beginningPbo"),
    });
  }
  if (beginningPlanAssets !== undefined && beginningPlanAssets <= 0) {
    addCheck({
      id: "LDI-BEG-ASSETS-NONPOS",
      kind: "LDI_ROLLFORWARD",
      sheetName: getRef("beginningPlanAssets")?.sheet ?? primarySheet,
      category: "ASC 715 Actuarial Roll-Forward",
      title: "Beginning Plan Assets Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: beginningPlanAssets,
      variance: beginningPlanAssets,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Beginning Plan Assets (${formatLdiMoney(beginningPlanAssets, currency)}) is <= 0 — EROA cannot be certified.`,
      refs: collectRefs("beginningPlanAssets"),
    });
  }
  if (eroaRatePct !== undefined && (eroaRatePct < 0 || eroaRatePct > 12)) {
    const isFailEroa = eroaRatePct < 0 || eroaRatePct > 20;
    addCheck({
      id: "LDI-EROA-RATE-BOUNDS",
      kind: "LDI_ROLLFORWARD",
      sheetName: getRef("eroaRatePct")?.sheet ?? primarySheet,
      category: "ASC 715 Actuarial Roll-Forward",
      title: "ASC 715 Expected Return on Plan Assets (EROA) Rate Sanity Gate [0%..12%]",
      expectedValue: eroaRatePct < 0 ? 0 : 12,
      actualValue: eroaRatePct,
      variance: eroaRatePct - (eroaRatePct < 0 ? 0 : 12),
      unit: "PCT",
      currency,
      status: isFailEroa ? "FAIL" : "WARNING",
      detail: `Reported EROA Rate (${eroaRatePct.toFixed(2)}%) is outside plausible long-term pension return bounds.`,
      refs: collectRefs("eroaRatePct"),
    });
  }

  if (beginningPbo !== undefined && beginningPbo > 0 && pbo !== undefined && (serviceCost !== undefined || interestCost !== undefined || benefitsPaid !== undefined)) {
    const benOut = Math.abs(benefitsPaid ?? 0);
    const expEndPbo = beginningPbo + (serviceCost ?? 0) + (interestCost ?? 0) + (actuarialLossGain ?? 0) - benOut;
    const variance = pbo - expEndPbo;
    const pass = Math.abs(variance) <= moneyTol;
    addCheck({
      id: "LDI-PBO-ROLLFORWARD",
      kind: "LDI_ROLLFORWARD",
      sheetName: getRef("pbo")?.sheet ?? primarySheet,
      category: "ASC 715 Actuarial Roll-Forward",
      title: "PBO Roll-Forward Proof (Beg PBO + Service + Interest + Act. Loss/(Gain) − Benefits Paid)",
      expectedValue: expEndPbo,
      actualValue: pbo,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Expected Ending PBO = ${formatLdiMoney(expEndPbo, currency)} vs Reported ${formatLdiMoney(pbo, currency)}.`,
      refs: collectRefs("beginningPbo", "serviceCost", "interestCost", "actuarialLossGain", "benefitsPaid", "pbo"),
    });
  }

  if (beginningPbo !== undefined && beginningPbo > 0 && discountRatePct !== undefined && interestCost !== undefined) {
    const benHalf = Math.abs(benefitsPaid ?? 0) * 0.5;
    const expIntFull = beginningPbo * (discountRatePct / 100);
    const expIntMid = Math.max(0, beginningPbo - benHalf) * (discountRatePct / 100);
    const bestExp = Math.abs(interestCost - expIntMid) < Math.abs(interestCost - expIntFull) ? expIntMid : expIntFull;
    const variance = interestCost - bestExp;
    const intTol = Math.max(moneyTol, Math.abs(bestExp) * 0.05);
    addCheck({
      id: "LDI-INTEREST-COST-SANITY",
      kind: "LDI_ROLLFORWARD",
      sheetName: getRef("interestCost")?.sheet ?? primarySheet,
      category: "ASC 715 Actuarial Roll-Forward",
      title: "ASC 715 Interest Cost Proof (Beg PBO × Discount Rate)",
      expectedValue: bestExp,
      actualValue: interestCost,
      variance,
      unit: "MONEY",
      currency,
      status: Math.abs(variance) <= intTol ? "PASS" : "FAIL",
      detail: `Expected Interest Cost (@ ${discountRatePct.toFixed(2)}%) = ${formatLdiMoney(bestExp, currency)} vs Reported ${formatLdiMoney(interestCost, currency)}.`,
      refs: collectRefs("beginningPbo", "discountRatePct", "interestCost"),
    });
  }

  if (discountRatePct !== undefined && (discountRatePct <= 0 || discountRatePct > maxDiscountRatePct)) {
    addCheck({
      id: "LDI-DISCOUNT-RATE-BOUNDS",
      kind: "LDI_ROLLFORWARD",
      sheetName: getRef("discountRatePct")?.sheet ?? primarySheet,
      category: "ASC 715 Actuarial Roll-Forward",
      title: `ASC 715 AA-Bond Discount Rate Sanity Gate (0%..${maxDiscountRatePct.toFixed(1)}%]`,
      expectedValue: maxDiscountRatePct,
      actualValue: discountRatePct,
      variance: discountRatePct - maxDiscountRatePct,
      unit: "PCT",
      currency,
      status: discountRatePct <= 0 ? "FAIL" : "WARNING",
      detail: `Reported Discount Rate (${discountRatePct.toFixed(2)}%) is outside plausible AA corporate bond yield bounds.`,
      refs: collectRefs("discountRatePct"),
    });
  }

  if (beginningPlanAssets !== undefined && planAssets !== undefined && (actualReturn !== undefined || employerContributions !== undefined || benefitsPaid !== undefined)) {
    const benOut = Math.abs(benefitsPaid ?? 0);
    const expEndAssets = beginningPlanAssets + (actualReturn ?? 0) + (employerContributions ?? 0) - benOut;
    const variance = planAssets - expEndAssets;
    addCheck({
      id: "LDI-ASSETS-ROLLFORWARD",
      kind: "LDI_ROLLFORWARD",
      sheetName: getRef("planAssets")?.sheet ?? primarySheet,
      category: "ASC 715 Actuarial Roll-Forward",
      title: "Plan Assets Roll-Forward Proof (Beg Assets + Actual Return + Contributions − Benefits Paid)",
      expectedValue: expEndAssets,
      actualValue: planAssets,
      variance,
      unit: "MONEY",
      currency,
      status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
      detail: `Expected Ending Plan Assets = ${formatLdiMoney(expEndAssets, currency)} vs Reported ${formatLdiMoney(planAssets, currency)}.`,
      refs: collectRefs("beginningPlanAssets", "actualReturn", "employerContributions", "benefitsPaid", "planAssets"),
    });
  }

  if (beginningPlanAssets !== undefined && beginningPlanAssets > 0 && eroaRatePct !== undefined && expectedReturn !== undefined) {
    const expEroa = beginningPlanAssets * (eroaRatePct / 100);
    // RT145-07: Preserve sign when eroaRatePct < 0; allow credit/debit convention when eroaRatePct >= 0
    const actualEroa = eroaRatePct >= 0 ? Math.abs(expectedReturn) : expectedReturn;
    const variance = actualEroa - expEroa;
    const eroaTol = Math.max(moneyTol, Math.abs(expEroa) * 0.05);
    addCheck({
      id: "LDI-EROA-PROOF",
      kind: "LDI_ROLLFORWARD",
      sheetName: getRef("expectedReturn")?.sheet ?? primarySheet,
      category: "ASC 715 Actuarial Roll-Forward",
      title: "Expected Return on Plan Assets (EROA) Proof (Beg Plan Assets × EROA Rate)",
      expectedValue: expEroa,
      actualValue: actualEroa,
      variance,
      unit: "MONEY",
      currency,
      status: Math.abs(variance) <= eroaTol ? "PASS" : "FAIL",
      detail: `Expected EROA (@ ${eroaRatePct.toFixed(2)}%) = ${formatLdiMoney(expEroa, currency)} vs Reported ${formatLdiMoney(actualEroa, currency)}.`,
      refs: collectRefs("beginningPlanAssets", "eroaRatePct", "expectedReturn"),
    });
  }

  // ── 3. ASC 715 10% CORRIDOR AMORTIZATION & NET PERIODIC BENEFIT COST (NPBC) ──
  if (avgRemainingServiceYrs !== undefined && avgRemainingServiceYrs <= 0) {
    addCheck({
      id: "LDI-AVG-SVC-NONPOS",
      kind: "LDI_CORRIDOR_NPBC",
      sheetName: getRef("avgRemainingServiceYrs")?.sheet ?? primarySheet,
      category: "ASC 715 Corridor & NPBC",
      title: "Average Remaining Service Period Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: avgRemainingServiceYrs,
      variance: avgRemainingServiceYrs,
      unit: "YRS",
      currency,
      status: "FAIL",
      detail: `Average Remaining Service Period (${avgRemainingServiceYrs.toFixed(2)} yrs) is <= 0 — ASC 715 corridor amortization divisor is invalid.`,
      refs: collectRefs("avgRemainingServiceYrs"),
    });
  }
  const hasBoyCorridor = beginningPbo !== undefined || beginningPlanAssets !== undefined;
  const corridorBase = Math.max(beginningPbo ?? pbo ?? 0, beginningPlanAssets ?? planAssets ?? 0);
  if (unrecognizedGainLoss !== undefined && corridorBase > 0 && avgRemainingServiceYrs !== undefined && avgRemainingServiceYrs > 0 && corridorAmortization !== undefined) {
    if (!hasBoyCorridor) {
      warnings.push("ASC 715-30-35-24 requires beginning-of-year PBO & Plan Assets for the 10% corridor; ending balances were substituted because beginning balances were not reported.");
    }
    const corridor = 0.1 * corridorBase;
    const excess = Math.max(0, Math.abs(unrecognizedGainLoss) - corridor);
    const expAmort = (unrecognizedGainLoss < 0 ? -1 : 1) * (excess / avgRemainingServiceYrs);
    const variance = corridorAmortization - expAmort;
    const pass = Math.abs(variance) <= Math.max(moneyTol, Math.abs(expAmort) * 0.02);
    addCheck({
      id: "LDI-CORRIDOR-AMORT",
      kind: "LDI_CORRIDOR_NPBC",
      sheetName: getRef("corridorAmortization")?.sheet ?? primarySheet,
      category: "ASC 715 Corridor & NPBC",
      title: "ASC 715 10% Corridor Amortization Proof (max(0, |AOCI| − 10%·max(PBO,Assets)) / Avg Service)",
      expectedValue: expAmort,
      actualValue: corridorAmortization,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `10% Corridor = ${formatLdiMoney(corridor, currency)}, Excess = ${formatLdiMoney(excess, currency)} / ${avgRemainingServiceYrs.toFixed(1)} yrs = ${formatLdiMoney(expAmort, currency)} vs Reported ${formatLdiMoney(corridorAmortization, currency)}.`,
      refs: collectRefs("unrecognizedGainLoss", "avgRemainingServiceYrs", "corridorAmortization"),
    });
  }

  if (netPeriodicBenefitCost !== undefined && serviceCost !== undefined && interestCost !== undefined) {
    // RT145-07: Do NOT silently substitute 0 for missing EROA when Beginning Plan Assets & EROA Rate are reported!
    let eroaCredit = expectedReturn !== undefined ? Math.abs(expectedReturn) : undefined;
    if (eroaCredit === undefined && beginningPlanAssets !== undefined && beginningPlanAssets > 0 && eroaRatePct !== undefined) {
      eroaCredit = beginningPlanAssets * (eroaRatePct / 100);
      warnings.push(`NPBC proof used implied EROA (${formatLdiMoney(eroaCredit, currency)} = Beg Plan Assets × ${eroaRatePct.toFixed(2)}%) because no standalone Expected Return line was reported.`);
    }
    const amort = corridorAmortization ?? 0;
    const expNpbc = serviceCost + interestCost - (eroaCredit ?? 0) + amort;
    const variance = netPeriodicBenefitCost - expNpbc;
    addCheck({
      id: "LDI-NPBC-BRIDGE",
      kind: "LDI_CORRIDOR_NPBC",
      sheetName: getRef("netPeriodicBenefitCost")?.sheet ?? primarySheet,
      category: "ASC 715 Corridor & NPBC",
      title: "Net Periodic Benefit Cost (NPBC) Proof (Service + Interest − EROA + Amortization)",
      expectedValue: expNpbc,
      actualValue: netPeriodicBenefitCost,
      variance,
      unit: "MONEY",
      currency,
      status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
      detail: `Expected NPBC = ${formatLdiMoney(expNpbc, currency)} vs Reported ${formatLdiMoney(netPeriodicBenefitCost, currency)}.`,
      refs: collectRefs("serviceCost", "interestCost", "expectedReturn", "corridorAmortization", "netPeriodicBenefitCost"),
    });
  }

  // ── 4. LDI INTEREST-RATE HEDGE RATIO & GLIDEPATH ALLOCATION ──
  if (ldiHedgeDv01 !== undefined && ldiHedgeDv01 < 0) {
    addCheck({
      id: "LDI-HEDGE-DV01-NEG",
      kind: "LDI_HEDGE_GLIDEPATH",
      sheetName: getRef("ldiHedgeDv01")?.sheet ?? primarySheet,
      category: "LDI Hedge Ratio & Glidepath",
      title: "LDI Hedging Portfolio DV01 Cannot Be Negative",
      expectedValue: 0,
      actualValue: ldiHedgeDv01,
      variance: ldiHedgeDv01,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `LDI Hedging DV01 (${formatLdiMoney(ldiHedgeDv01, currency)}) is negative — inverse interest-rate exposure amplifies liability risk.`,
      refs: collectRefs("ldiHedgeDv01"),
    });
  }
  if (pboDv01 !== undefined && pboDv01 <= 0) {
    addCheck({
      id: "LDI-PBO-DV01-NONPOS",
      kind: "LDI_HEDGE_GLIDEPATH",
      sheetName: getRef("pboDv01")?.sheet ?? primarySheet,
      category: "LDI Hedge Ratio & Glidepath",
      title: "PBO Liability DV01 Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: pboDv01,
      variance: pboDv01,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `PBO Liability DV01 (${formatLdiMoney(pboDv01, currency)}) is <= 0 — interest-rate hedge ratio is invalid.`,
      refs: collectRefs("pboDv01"),
    });
  }

  let effHedgePct = interestRateHedgeRatioPct;
  if (ldiHedgeDv01 !== undefined && pboDv01 !== undefined && pboDv01 > 0) {
    const expHedge = (ldiHedgeDv01 / pboDv01) * 100;
    effHedgePct = effHedgePct ?? expHedge;
    if (interestRateHedgeRatioPct !== undefined) {
      const variance = interestRateHedgeRatioPct - expHedge;
      addCheck({
        id: "LDI-HEDGE-RATIO-PROOF",
        kind: "LDI_HEDGE_GLIDEPATH",
        sheetName: getRef("interestRateHedgeRatioPct")?.sheet ?? primarySheet,
        category: "LDI Hedge Ratio & Glidepath",
        title: "LDI Interest-Rate Hedge Ratio Proof (LDI Hedging DV01 / PBO Liability DV01)",
        expectedValue: expHedge,
        actualValue: interestRateHedgeRatioPct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.5 ? "PASS" : "FAIL",
        detail: `LDI DV01 (${formatLdiMoney(ldiHedgeDv01, currency)}) / PBO DV01 (${formatLdiMoney(pboDv01, currency)}) = ${expHedge.toFixed(2)}% vs Reported ${interestRateHedgeRatioPct.toFixed(2)}%.`,
        refs: collectRefs("ldiHedgeDv01", "pboDv01", "interestRateHedgeRatioPct"),
      });
    }
    if (unhedgedDv01 !== undefined) {
      const expGapSigned = ldiHedgeDv01 - pboDv01;
      const expGapAbs = pboDv01 - ldiHedgeDv01;
      const bestExp = Math.abs(unhedgedDv01 - expGapAbs) < Math.abs(unhedgedDv01 - expGapSigned) ? expGapAbs : expGapSigned;
      const variance = unhedgedDv01 - bestExp;
      const dvTol = Math.max(500, Math.abs(pboDv01) * 0.01);
      addCheck({
        id: "LDI-UNHEDGED-DV01-PROOF",
        kind: "LDI_HEDGE_GLIDEPATH",
        sheetName: getRef("unhedgedDv01")?.sheet ?? primarySheet,
        category: "LDI Hedge Ratio & Glidepath",
        title: "Unhedged Liability DV01 Gap Proof (|LDI DV01 − PBO DV01|)",
        expectedValue: bestExp,
        actualValue: unhedgedDv01,
        variance,
        unit: "MONEY",
        currency,
        status: Math.abs(variance) <= dvTol ? "PASS" : "FAIL",
        detail: `Expected Unhedged DV01 = ${formatLdiMoney(bestExp, currency)} vs Reported ${formatLdiMoney(unhedgedDv01, currency)}.`,
        refs: collectRefs("ldiHedgeDv01", "pboDv01", "unhedgedDv01"),
      });
    }
  }

  if (effHedgePct !== undefined) {
    const isFail = effHedgePct < 40 || effHedgePct > 120;
    const isWarn = !isFail && (effHedgePct < minHedgeRatioPct || effHedgePct > 105);
    const effHedgeTarget = effHedgePct > 120 ? 120 : effHedgePct < 40 ? Math.max(minHedgeRatioPct, 40) : effHedgePct > 105 ? 105 : minHedgeRatioPct;
    addCheck({
      id: "LDI-HEDGE-RATIO-GATE",
      kind: "LDI_HEDGE_GLIDEPATH",
      sheetName: getRef("interestRateHedgeRatioPct")?.sheet ?? getRef("ldiHedgeDv01")?.sheet ?? primarySheet,
      category: "LDI Hedge Ratio & Glidepath",
      title: `LDI Interest-Rate Hedge Coverage Gate (>= ${minHedgeRatioPct.toFixed(0)}%, non-overridable FAIL < 40% or > 120%)`,
      expectedValue: effHedgeTarget,
      actualValue: effHedgePct,
      variance: effHedgePct - effHedgeTarget,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: effHedgePct > 120
        ? `OVER-HEDGED BREACH: Interest-Rate Hedge Ratio (${effHedgePct.toFixed(2)}%) exceeds 120% — leveraged duration overshoot!`
        : effHedgePct < 40
          ? `UNDER-HEDGED BREACH: Interest-Rate Hedge Ratio (${effHedgePct.toFixed(2)}%) < 40% — severe funded-status volatility to discount-rate moves!`
          : isWarn
            ? `WATCH: Interest-Rate Hedge Ratio (${effHedgePct.toFixed(2)}%) is outside target [${minHedgeRatioPct.toFixed(0)}%, 105%] glidepath band.`
            : `PASS: Interest-Rate Hedge Ratio (${effHedgePct.toFixed(2)}%) aligns cleanly with LDI glidepath target.`,
      refs: collectRefs("interestRateHedgeRatioPct", "ldiHedgeDv01", "pboDv01"),
    });
  }

  if (ldiAllocationPct !== undefined && returnSeekingAllocationPct !== undefined) {
    const sumAlloc = ldiAllocationPct + returnSeekingAllocationPct;
    const variance = sumAlloc - 100;
    addCheck({
      id: "LDI-GLIDEPATH-ALLOC-SUM",
      kind: "LDI_HEDGE_GLIDEPATH",
      sheetName: getRef("ldiAllocationPct")?.sheet ?? primarySheet,
      category: "LDI Hedge Ratio & Glidepath",
      title: "Glidepath Asset Allocation Footing (LDI Hedging % + Return-Seeking % = 100%)",
      expectedValue: 100,
      actualValue: sumAlloc,
      variance,
      unit: "PCT",
      currency,
      status: Math.abs(variance) <= 1.0 ? "PASS" : "FAIL",
      detail: `LDI Sleeve (${ldiAllocationPct.toFixed(1)}%) + Return-Seeking (${returnSeekingAllocationPct.toFixed(1)}%) = ${sumAlloc.toFixed(1)}% (target 100.0%).`,
      refs: collectRefs("ldiAllocationPct", "returnSeekingAllocationPct"),
    });
  }

  // ── 5. LDI MANDATE / MANAGER ALLOCATION SCHEDULE ──
  let mandateTotalMv: number | undefined;
  let mandateTotalWeightPct: number | undefined;
  let mandateTotalDv01: number | undefined;
  let maxSingleMandatePct: number | undefined;

  if (mandates.length > 0) {
    const seen = new Set<string>();
    const dupes: string[] = [];
    const dupeRefs: LdiCellRef[] = [];
    const tableIds = new Set<number>();
    const primaryTableIdx = mandates[0]?.tableIdx ?? 0;
    let sumMv = 0;
    let sumWt = 0;
    let sumDv = 0;
    let hasMv = false;
    let hasWt = false;
    let hasDv = false;
    let primaryHasNegMv = false;
    let primaryRowCount = 0;
    let topMv = 0;
    let topName = "";
    let topRef: LdiCellRef | undefined;

    for (let i = 0; i < mandates.length; i++) {
      const mRow = mandates[i]!;
      const mSheet = mRow.refs?.marketValue?.sheet ?? mRow.refs?.weightPct?.sheet ?? primarySheet;
      const tIdx = mRow.tableIdx ?? 0;
      tableIds.add(tIdx);
      const key = `${mSheet.toLowerCase()}#${tIdx}:${mRow.mandateName.toLowerCase().replace(/\s+/g, " ")}`;
      if (seen.has(key)) {
        dupes.push(mRow.mandateName);
        const rr = mRow.refs?.marketValue ?? mRow.refs?.weightPct;
        if (rr) dupeRefs.push(rr);
      }
      seen.add(key);

      if (mRow.marketValue !== undefined && mRow.marketValue < 0) {
        addCheck({
          id: `LDI-MANDATE-NEG-${i + 1}`,
          kind: "LDI_MANDATE_BOOK",
          sheetName: mSheet,
          category: "LDI Mandate Allocation Book",
          title: `Mandate "${mRow.mandateName}" Market Value Cannot Be Negative`,
          expectedValue: 0,
          actualValue: mRow.marketValue,
          variance: mRow.marketValue,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Mandate "${mRow.mandateName}" Market Value (${formatLdiMoney(mRow.marketValue, currency)}) is negative.`,
          refs: mRow.refs?.marketValue ? [mRow.refs.marketValue] : [],
        });
      }
      // RT145-07: Explicit FAIL gates for negative mandate weight, duration & DV01
      if (mRow.weightPct !== undefined && mRow.weightPct < 0) {
        addCheck({
          id: `LDI-MANDATE-NEG-WT-${i + 1}`,
          kind: "LDI_MANDATE_BOOK",
          sheetName: mSheet,
          category: "LDI Mandate Allocation Book",
          title: `Mandate "${mRow.mandateName}" Weight (%) Cannot Be Negative`,
          expectedValue: 0,
          actualValue: mRow.weightPct,
          variance: mRow.weightPct,
          unit: "PCT",
          currency,
          status: "FAIL",
          detail: `Mandate "${mRow.mandateName}" Weight (${mRow.weightPct.toFixed(2)}%) is negative.`,
          refs: mRow.refs?.weightPct ? [mRow.refs.weightPct] : [],
        });
      }
      if (mRow.durationYrs !== undefined && mRow.durationYrs < 0) {
        addCheck({
          id: `LDI-MANDATE-NEG-DUR-${i + 1}`,
          kind: "LDI_MANDATE_BOOK",
          sheetName: mSheet,
          category: "LDI Mandate Allocation Book",
          title: `Mandate "${mRow.mandateName}" Duration Cannot Be Negative`,
          expectedValue: 0,
          actualValue: mRow.durationYrs,
          variance: mRow.durationYrs,
          unit: "YRS",
          currency,
          status: "FAIL",
          detail: `Mandate "${mRow.mandateName}" Duration (${mRow.durationYrs.toFixed(2)} yrs) is negative.`,
          refs: mRow.refs?.durationYrs ? [mRow.refs.durationYrs] : [],
        });
      }
      if (mRow.dv01 !== undefined && mRow.dv01 < 0) {
        addCheck({
          id: `LDI-MANDATE-NEG-DV01-${i + 1}`,
          kind: "LDI_MANDATE_BOOK",
          sheetName: mSheet,
          category: "LDI Mandate Allocation Book",
          title: `Mandate "${mRow.mandateName}" DV01 Cannot Be Negative`,
          expectedValue: 0,
          actualValue: mRow.dv01,
          variance: mRow.dv01,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Mandate "${mRow.mandateName}" DV01 (${formatLdiMoney(mRow.dv01, currency)}) is negative.`,
          refs: mRow.refs?.dv01 ? [mRow.refs.dv01] : [],
        });
      }

      // RT145-08: Scope headline totals & concentration to primary mandate table when multiple tables exist so we NEVER double-count!
      if (tIdx === primaryTableIdx) {
        primaryRowCount++;
        if (mRow.marketValue !== undefined) {
          if (mRow.marketValue < 0) primaryHasNegMv = true;
          sumMv += mRow.marketValue;
          hasMv = true;
          if (mRow.marketValue > topMv) {
            topMv = mRow.marketValue;
            topName = mRow.mandateName;
            topRef = mRow.refs?.marketValue;
          }
        }
        if (mRow.weightPct !== undefined) {
          sumWt += mRow.weightPct;
          hasWt = true;
        }
        if (mRow.dv01 !== undefined) {
          sumDv += mRow.dv01;
          hasDv = true;
        }
      }
    }

    if (tableIds.size > 1) {
      warnings.push(`Detected ${tableIds.size} separate mandate tables; headline mandate totals & concentration reflect the primary schedule only to avoid double-counting.`);
    }

    if (dupes.length > 0) {
      addCheck({
        id: "LDI-MANDATE-DUPES",
        kind: "LDI_MANDATE_BOOK",
        sheetName: dupeRefs[0]?.sheet ?? primarySheet,
        category: "LDI Mandate Allocation Book",
        title: "Duplicate LDI Mandate Names Detected",
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Duplicate mandate entries (${dupes.join(", ")}) risk double-counting plan assets & DV01.`,
        refs: dupeRefs,
      });
    }

    if (hasMv) mandateTotalMv = sumMv;
    if (hasWt) mandateTotalWeightPct = sumWt;
    if (hasDv) mandateTotalDv01 = sumDv;

    if (hasMv && !primaryHasNegMv && sumMv > 0 && primaryRowCount >= 2) {
      maxSingleMandatePct = (topMv / sumMv) * 100;
      const isFail = maxSingleMandatePct > 70;
      const isWarn = !isFail && maxSingleMandatePct > maxSingleMandateLimitPct;
      const effCap = isFail ? Math.min(maxSingleMandateLimitPct, 70) : maxSingleMandateLimitPct;
      addCheck({
        id: "LDI-MANDATE-CONC",
        kind: "LDI_MANDATE_BOOK",
        sheetName: topRef?.sheet ?? primarySheet,
        category: "LDI Mandate Allocation Book",
        title: `Single-Mandate Manager Concentration Gate (<= ${maxSingleMandateLimitPct.toFixed(0)}%, non-overridable FAIL > 70%)`,
        expectedValue: effCap,
        actualValue: maxSingleMandatePct,
        variance: maxSingleMandatePct - effCap,
        unit: "PCT",
        currency,
        status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
        detail: isFail
          ? `CONCENTRATION BREACH: Mandate "${topName}" represents ${maxSingleMandatePct.toFixed(1)}% of plan assets (> 70% cap).`
          : isWarn
            ? `WATCH: Mandate "${topName}" represents ${maxSingleMandatePct.toFixed(1)}% of plan assets (> ${maxSingleMandateLimitPct.toFixed(0)}% guideline).`
            : `PASS: Largest mandate "${topName}" is ${maxSingleMandatePct.toFixed(1)}% of plan assets across ${primaryRowCount} mandates.`,
        refs: topRef ? [topRef] : [],
      });
    }

    // Per-table footings
    for (let ti = 0; ti < mandateFootings.length; ti++) {
      const mf = mandateFootings[ti]!;
      const slice = mandates.slice(mf.start, mf.end);
      const idSuf = mandateFootings.length > 1 ? `-${ti + 1}` : "";
      if (mf.marketValue) {
        const sM = slice.reduce((a, m) => a + (m.marketValue ?? 0), 0);
        const variance = sM - mf.marketValue.value;
        addCheck({
          id: `LDI-MANDATE-FOOT-MV${idSuf}`,
          kind: "LDI_MANDATE_BOOK",
          sheetName: mf.marketValue.ref.sheet,
          category: "LDI Mandate Allocation Book",
          title: `Mandate Schedule Market Value Footing${mandateFootings.length > 1 ? ` (${mf.sheet})` : ""}`,
          expectedValue: sM,
          actualValue: mf.marketValue.value,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} mandates (${formatLdiMoney(sM, currency)}) vs Reported Total (${formatLdiMoney(mf.marketValue.value, currency)}).`,
          refs: [mf.marketValue.ref],
        });
      }
      if (mf.weightPct) {
        const sW = slice.reduce((a, m) => a + (m.weightPct ?? 0), 0);
        const variance = sW - mf.weightPct.value;
        addCheck({
          id: `LDI-MANDATE-FOOT-WT${idSuf}`,
          kind: "LDI_MANDATE_BOOK",
          sheetName: mf.weightPct.ref.sheet,
          category: "LDI Mandate Allocation Book",
          title: `Mandate Schedule Allocation Weight Footing${mandateFootings.length > 1 ? ` (${mf.sheet})` : ""}`,
          expectedValue: sW,
          actualValue: mf.weightPct.value,
          variance,
          unit: "PCT",
          currency,
          status: Math.abs(variance) <= 0.5 && Math.abs(sW - 100) <= 1.0 ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} mandate weights (${sW.toFixed(2)}%) vs Reported Total (${mf.weightPct.value.toFixed(2)}%).`,
          refs: [mf.weightPct.ref],
        });
      }
      if (mf.dv01 && slice.some((m) => m.dv01 !== undefined)) {
        const sD = slice.reduce((a, m) => a + (m.dv01 ?? 0), 0);
        const variance = sD - mf.dv01.value;
        const dvTol = Math.max(500, Math.abs(sD) * 0.01);
        addCheck({
          id: `LDI-MANDATE-FOOT-DV01${idSuf}`,
          kind: "LDI_MANDATE_BOOK",
          sheetName: mf.dv01.ref.sheet,
          category: "LDI Mandate Allocation Book",
          title: `Mandate Schedule Total DV01 Footing${mandateFootings.length > 1 ? ` (${mf.sheet})` : ""}`,
          expectedValue: sD,
          actualValue: mf.dv01.value,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= dvTol ? "PASS" : "FAIL",
          detail: `Sum of mandate DV01s (${formatLdiMoney(sD, currency)}) vs Reported Total DV01 (${formatLdiMoney(mf.dv01.value, currency)}).`,
          refs: [mf.dv01.ref],
        });
      }
    }

    if (tableIds.size === 1 && hasMv && planAssets !== undefined) {
      const variance = sumMv - planAssets;
      addCheck({
        id: "LDI-MANDATE-TO-PLAN-ASSETS",
        kind: "LDI_MANDATE_BOOK",
        sheetName: getRef("planAssets")?.sheet ?? primarySheet,
        category: "LDI Mandate Allocation Book",
        title: "Mandate Book Market Value Reconciliation to Fair Value of Plan Assets",
        expectedValue: planAssets,
        actualValue: sumMv,
        variance,
        unit: "MONEY",
        currency,
        status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
        detail: `Mandate Schedule Total (${formatLdiMoney(sumMv, currency)}) vs Fair Value of Plan Assets (${formatLdiMoney(planAssets, currency)}).`,
        refs: collectRefs("planAssets"),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const totalChecks = checks.length;

  let ldiScore = 100;
  if (totalChecks === 0) {
    ldiScore = 0;
  } else {
    const failPenalty = failCount * Math.max(12, Math.round(65 / Math.max(totalChecks, 1)));
    const warnPenalty = warningCount * 4;
    ldiScore = Math.max(0, Math.min(100, 100 - failPenalty - warnPenalty));
    const hasCritical = checks.some(
      (c) =>
        c.status === "FAIL" &&
        (c.id === "LDI-ERISA-FUNDED-GATE" ||
          c.id === "LDI-HEDGE-RATIO-GATE" ||
          c.id === "LDI-PBO-NONPOS" ||
          c.id === "LDI-ABO-LE-PBO" ||
          c.kind === "LDI_EVAL_ERROR"),
    );
    if (hasCritical) ldiScore = Math.min(ldiScore, 55);
  }

  const ldiGrade: PensionLdiMetrics["ldiGrade"] =
    ldiScore >= 95 ? "A+" : ldiScore >= 88 ? "A" : ldiScore >= 80 ? "B+" : ldiScore >= 70 ? "B" : ldiScore >= 58 ? "C" : ldiScore >= 45 ? "D" : "F";
  const overallStatus: PensionLdiAuditReport["overallStatus"] =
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
      planAssets,
      pbo,
      abo,
      fundedStatus: effFundedStatus,
      fundedRatioPct: effFundedRatioPct,
      aboFundedRatioPct,
      beginningPbo,
      serviceCost,
      interestCost,
      actuarialLossGain,
      benefitsPaid,
      beginningPlanAssets,
      actualReturn,
      expectedReturn,
      employerContributions,
      discountRatePct,
      eroaRatePct,
      unrecognizedGainLoss,
      avgRemainingServiceYrs,
      corridorAmortization,
      netPeriodicBenefitCost,
      pboDv01,
      ldiHedgeDv01,
      unhedgedDv01,
      interestRateHedgeRatioPct: effHedgePct,
      ldiAllocationPct,
      returnSeekingAllocationPct,
      mandateCount: mandates.length,
      mandateTotalMv,
      mandateTotalWeightPct,
      mandateTotalDv01,
      maxSingleMandatePct,
      ldiScore,
      ldiGrade,
    },
    checks,
    mandates,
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
  return escMdInline(s).replace(/\\/g, "\\\\").replace(/\|/g, "\\|");
}

export function renderPensionLdiMarkdown(
  report: PensionLdiAuditReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const fm = (v?: number) => formatLdiMoney(v, m.currency);
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");

  const lines: string[] = [
    `# Crossfoot Institutional Pension Plan & Endowment LDI (ASC 715 & Glidepath) Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${escMdInline(report.version)} (Enterprise Super-Engine #33 · 1,680 Canonical Functions)`,
    `- **Source:** \`${escMdInline(report.sourceName)}\` (${report.sourceKind.toUpperCase()})`,
    ...(engagement?.clientName ? [`- **Plan Sponsor / Endowment:** ${escMdInline(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Measurement Date / Period:** ${escMdInline(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${escMdInline(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${escMdInline(engagement.reviewer)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.ldiScore}/100 (${m.ldiGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive Pension Funded Status, ASC 715 & LDI Hedge Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| Fair Value of Plan Assets / PBO / ABO | ${fm(m.planAssets)} / ${fm(m.pbo)} / ${fm(m.abo)} |`,
    `| Net Funded Status & Funded Ratio | ${fm(m.fundedStatus)} / ${fp(m.fundedRatioPct)} |`,
    `| ASC 715 Discount Rate / EROA Rate | ${fp(m.discountRatePct)} / ${fp(m.eroaRatePct)} |`,
    `| Service Cost / Interest Cost / NPBC | ${fm(m.serviceCost)} / ${fm(m.interestCost)} / ${fm(m.netPeriodicBenefitCost)} |`,
    `| 10% Corridor Amortization | ${fm(m.corridorAmortization)} |`,
    `| LDI Hedging DV01 / PBO Liability DV01 | ${fm(m.ldiHedgeDv01)} / ${fm(m.pboDv01)} |`,
    `| Interest-Rate Hedge Ratio & Glidepath | ${fp(m.interestRateHedgeRatioPct)} (LDI ${fp(m.ldiAllocationPct)} / Growth ${fp(m.returnSeekingAllocationPct)}) |`,
    "",
  ];

  if (report.mandates.length > 0) {
    lines.push("## LDI Mandate & Manager Allocation Schedule", "");
    lines.push("| Mandate | Sleeve | Market Value | Weight (%) | Duration (yrs) | DV01 |");
    lines.push("|---|---|---:|---:|---:|---:|");
    for (const r of report.mandates) {
      lines.push(
        `| ${escMdCell(r.mandateName)} | ${escMdCell(r.sleeve ?? "—")} | ${fm(r.marketValue)} | ${fp(r.weightPct)} | ${r.durationYrs !== undefined ? r.durationYrs.toFixed(2) : "—"} | ${fm(r.dv01)} |`,
      );
    }
    lines.push(
      `| **Total** | — | **${fm(m.mandateTotalMv)}** | **${fp(m.mandateTotalWeightPct)}** | — | **${fm(m.mandateTotalDv01)}** |`,
      "",
    );
  }

  lines.push("## Deterministic Funded Status, Roll-Forward & LDI Proofs", "");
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
    "*Automated deterministic tie-out by Crossfoot (100% local, zero-upload). Not an actuarial valuation opinion under ASC 715 or ERISA.*",
  );
  return lines.join("\n");
}
