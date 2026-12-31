/**
 * Crossfoot HISTORIC v15.7.0 — Enterprise Platform Super-Engine #35 (1,700 CANONICAL FUNCTIONS!!):
 * Institutional Sovereign Wealth Fund (SWF) & University Endowment Spending Policy Engine
 * (Yale / Tobin Hybrid Spending Rule, Real Purchasing Power Preservation vs CPI,
 * Intergenerational Equity, Total Portfolio Illiquidity Budget & Private Markets Pacing Model)
 *
 * Deterministic, zero-upload verification of Endowment & Sovereign Wealth Fund Investment Policies:
 *  1. Endowment NAV Roll-Forward & Spending Distribution Proofs:
 *     Ending NAV = Beginning NAV + Net Investment Return + New Gifts / Contributions − Annual Spending Distribution;
 *     Effective Spending Rate (%) = Annual Spending Distribution / Beginning NAV (or Trailing 12Q Avg NAV) × 100;
 *     Operating Budget Dependence (%) = Annual Spending Distribution / Operating Budget × 100
 *  2. Yale / Tobin Hybrid Spending Rule & Banded Collar Proofs:
 *     Prior-Year Spending Escalated = Prior-Year Spending × (1 + CPI Inflation %);
 *     Market-Value Component = Policy Target Spending Rate (%) × Trailing Avg NAV (or Beginning NAV);
 *     Yale / Tobin Hybrid Spending = w × Prior-Year Spending Escalated + (1 − w) × Market-Value Component;
 *     Spending Collar Compliance (Floor % <= Effective Spending Rate <= Ceiling % & <= maxSpendingRatePct [5.5%], FAIL > 7.5%)
 *  3. Real Purchasing Power Preservation & Intergenerational Equity (CPI + Spending Hurdle):
 *     Required Nominal Return Hurdle (%) = Effective Spending Rate (%) + CPI Inflation (%) + Admin/Mgmt Fee (%);
 *     Real Return (%) = Nominal Investment Return (%) − CPI Inflation (%) (or Fisher exact);
 *     Net Real Corpus Growth (%) = Real Return (%) − Effective Spending Rate (%) (Watch < 0%, FAIL < -2.5%)
 *  4. Total Portfolio Illiquidity Budget, Unfunded Private Commitments & Liquid Buffer Coverage:
 *     Liquid Assets + Illiquid / Private Assets = Ending NAV;
 *     Illiquid Allocation (%) = Illiquid Assets / Ending NAV × 100 (Watch > maxIlliquidPct [55%], FAIL > 75%);
 *     Unfunded-to-Liquid Overhang (%) = Unfunded Private Commitments / Liquid Assets × 100
 *       (Watch > maxUnfundedToLiquidPct [50%], FAIL > 85%);
 *     Liquid Buffer Coverage (x) = Liquid Assets / (Annual Spending + Annual Expected Capital Calls)
 *       (Watch < minLiquidCoverageX [3.0x], FAIL < 1.5x);
 *     Net Private Markets Cash Flow = Private Distributions − Private Capital Calls
 *  5. Asset Class & Liquidity Tier Allocation Schedule:
 *     Per-asset-class non-negativity, Target vs Actual Weight drift (> 10% watch), duplicate guard (per sheet#tableIdx),
 *     per-table Total MV / Weight (100%) / Unfunded footings & headline NAV/Unfunded reconciliation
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

export interface SwfCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type SwfCheckKind =
  | "SWF_EVAL_ERROR"
  | "SWF_NAV_SPENDING"
  | "SWF_YALE_TOBIN"
  | "SWF_REAL_POWER"
  | "SWF_ILLIQUIDITY_PACING"
  | "SWF_ALLOC_BOOK";

export interface SwfAuditCheck {
  id: string;
  kind: SwfCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "X";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: SwfCellRef[];
}

export interface SwfAssetClassRow {
  assetClass: string;
  row: number;
  tableIdx?: number;
  liquidityTier?: string;
  marketValue?: number;
  targetWeightPct?: number;
  actualWeightPct?: number;
  unfundedCommitments?: number;
  refs?: Partial<Record<"marketValue" | "targetWeightPct" | "actualWeightPct" | "unfundedCommitments", SwfCellRef>>;
}

export interface EndowmentSpendingMetrics {
  currency: string;
  // NAV & Spending
  beginningNav?: number;
  netInvestmentReturn?: number;
  newGiftsContributions?: number;
  annualSpending?: number;
  endingNav?: number;
  trailingAvgNav?: number;
  effectiveSpendingRatePct?: number;
  operatingBudget?: number;
  budgetDependencePct?: number;
  // Yale / Tobin Rule
  priorYearSpending?: number;
  smoothingWeightPct?: number;
  policyTargetSpendingPct?: number;
  spendingFloorPct?: number;
  spendingCeilingPct?: number;
  // Real Purchasing Power
  nominalReturnPct?: number;
  cpiInflationPct?: number;
  adminFeePct?: number;
  requiredNominalHurdlePct?: number;
  realReturnPct?: number;
  netRealCorpusGrowthPct?: number;
  // Illiquidity & Pacing
  liquidAssets?: number;
  illiquidAssets?: number;
  illiquidAllocationPct?: number;
  unfundedCommitments?: number;
  unfundedToLiquidPct?: number;
  annualCapitalCalls?: number;
  annualPrivateDistributions?: number;
  netPrivateCashFlow?: number;
  liquidCoverageX?: number;
  // Allocation Book
  assetClassCount: number;
  bookTotalMv?: number;
  bookTotalActualWeightPct?: number;
  bookTotalUnfunded?: number;
  // Score
  swfScore: number;
  swfGrade: "A+" | "A" | "B+" | "B" | "C" | "D" | "F";
}

export interface EndowmentSpendingAuditOptions {
  maxSpendingRatePct?: number; // Default 5.5% (non-overridable FAIL > 7.5%), range [2, 10]
  maxIlliquidPct?: number; // Default 55% (non-overridable FAIL > 75%), range [15, 85]
  maxUnfundedToLiquidPct?: number; // Default 50% (non-overridable FAIL > 85%), range [10, 100]
  minLiquidCoverageX?: number; // Default 3.0x (non-overridable FAIL < 1.5x), range [1.0, 10.0]
  currency?: string;
  materiality?: number;
}

export interface EndowmentSpendingAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "none";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: EndowmentSpendingMetrics;
  checks: SwfAuditCheck[];
  assetClasses: SwfAssetClassRow[];
  warnings: string[];
}

type FieldKey =
  | "beginningNav"
  | "netInvestmentReturn"
  | "newGiftsContributions"
  | "annualSpending"
  | "endingNav"
  | "trailingAvgNav"
  | "effectiveSpendingRatePct"
  | "operatingBudget"
  | "budgetDependencePct"
  | "priorYearSpending"
  | "smoothingWeightPct"
  | "policyTargetSpendingPct"
  | "spendingFloorPct"
  | "spendingCeilingPct"
  | "nominalReturnPct"
  | "cpiInflationPct"
  | "adminFeePct"
  | "requiredNominalHurdlePct"
  | "realReturnPct"
  | "netRealCorpusGrowthPct"
  | "liquidAssets"
  | "illiquidAssets"
  | "illiquidAllocationPct"
  | "unfundedCommitments"
  | "unfundedToLiquidPct"
  | "annualCapitalCalls"
  | "annualPrivateDistributions"
  | "netPrivateCashFlow"
  | "liquidCoverageX";

interface ExtractedField {
  value: number;
  ref: SwfCellRef;
  score: number;
}

const MONETARY_FIELDS = new Set<FieldKey>([
  "beginningNav",
  "netInvestmentReturn",
  "newGiftsContributions",
  "annualSpending",
  "endingNav",
  "trailingAvgNav",
  "operatingBudget",
  "priorYearSpending",
  "liquidAssets",
  "illiquidAssets",
  "unfundedCommitments",
  "annualCapitalCalls",
  "annualPrivateDistributions",
  "netPrivateCashFlow",
]);

const PCT_FIELDS = new Set<FieldKey>([
  "effectiveSpendingRatePct",
  "budgetDependencePct",
  "smoothingWeightPct",
  "policyTargetSpendingPct",
  "spendingFloorPct",
  "spendingCeilingPct",
  "nominalReturnPct",
  "cpiInflationPct",
  "adminFeePct",
  "requiredNominalHurdlePct",
  "realReturnPct",
  "netRealCorpusGrowthPct",
  "illiquidAllocationPct",
  "unfundedToLiquidPct",
]);

const RATIO_X_FIELDS = new Set<FieldKey>(["liquidCoverageX"]);

const DISTINCTIVE_SWF_ANCHORS: FieldKey[] = [
  "annualSpending",
  "effectiveSpendingRatePct",
  "priorYearSpending",
  "smoothingWeightPct",
  "policyTargetSpendingPct",
  "spendingFloorPct",
  "spendingCeilingPct",
  "requiredNominalHurdlePct",
  "netRealCorpusGrowthPct",
  "illiquidAllocationPct",
  "unfundedToLiquidPct",
  "liquidCoverageX",
  "trailingAvgNav",
  "budgetDependencePct",
];

const CORE_UNAMBIGUOUS_SWF_ANCHORS: FieldKey[] = [
  ...DISTINCTIVE_SWF_ANCHORS,
  "unfundedCommitments",
];

const EXPLICIT_SWF_SHEET_RE =
  /^(?!.*(?:\bpension\b.*\bldi\b|\bldi\b.*\bpension\b)).*(?:endowment|swf|sovereign[\s_-]*wealth|spending[\s_-]*(?:policy|rule)|yale[\s_-]*tobin|illiquidity[\s_-]*budget|(?:private[\s_-]*markets?|commitment|capital[\s_-]*call)[\s_-]*pacing|intergenerational)/i;

const MONETARY_ANTI_FOR_PCT =
  /^(?!.*(?:%|\bpct\b|\bpercent|\brate\b|\bhurdle\b|\bweight\b|\ballocation\b|\bceiling\b|\bfloor\b|\bgrowth\b|\binflation\b)).*(?:\$|€|£|¥|₹|\b(?:usd|eur|gbp|jpy|chf|cad|aud|nzd|cny|hkd|sgd|inr|krw|sek|nok|dkk|brl|mxn|zar|twd|pln|aed|sar|dollars?|amount)\b|\(\s*(?:\$|€|£|¥|₹|usd|eur|gbp|chf|cad|aud|nzd|jpy|hkd|sgd|inr|cny|krw|sek|nok|dkk|brl|mxn|zar|twd|pln|aed|sar)?\s*(?:in\s+)?(?:mm|mn|bn|m|b|k|millions?|billions?|thousands?)\s*\))/i;

interface FieldPatternSpec {
  key: FieldKey;
  patterns: RegExp[];
  anti?: RegExp;
}

const FIELD_PATTERNS: FieldPatternSpec[] = [
  // Specific Rates, Weights, Collars & Ratios FIRST
  {
    key: "spendingFloorPct",
    patterns: [/\bspending\s+(?:rate\s+)?(?:collar\s+|band\s+|policy\s+)?floor\b/i, /\bmin(?:imum)?\s+spending\s+rate\b/i],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "spendingCeilingPct",
    patterns: [/\bspending\s+(?:rate\s+)?(?:collar\s+|band\s+|policy\s+)?(?:ceiling|cap)\b/i, /\bmax(?:imum)?\s+spending\s+rate\b/i],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "policyTargetSpendingPct",
    patterns: [
      /\b(?:policy\s+|long[\s-]*term\s+)?target\s+spending\s+rate\b/i,
      /\bspending\s+(?:policy\s+)?target\s+rate\b/i,
      /\blong[\s-]*term\s+spending\s+policy\s+rate\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "effectiveSpendingRatePct",
    patterns: [
      /\beffective\s+spending\s+rate\b/i,
      /\bactual\s+spending\s+rate\b/i,
      /\bendowment\s+spending\s+rate\b/i,
      /\bswf\s+withdrawal\s+rate\b/i,
    ],
    anti: /\b(?:target|policy|floor|ceiling|cap|min|max)\b/i,
  },
  {
    key: "smoothingWeightPct",
    patterns: [
      /\b(?:yale|tobin|hybrid)\s+(?:rule\s+)?smoothing\s+weight\b/i,
      /\bsmoothing\s+weight(?:\s*\(w\))?\b/i,
      /\bprior[\s-]*year\s+spending\s+weight\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "budgetDependencePct",
    patterns: [
      /\b(?:operating\s+)?budget\s+dependence\b/i,
      /\bendowment\s+support\s+%?\s*of\s+(?:operating\s+)?budget\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "requiredNominalHurdlePct",
    patterns: [
      /\brequired\s+nominal\s+(?:return\s+)?hurdle\b/i,
      /\bnominal\s+return\s+hurdle\b/i,
      /\bpurchasing\s+power\s+hurdle\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "netRealCorpusGrowthPct",
    patterns: [
      /\bnet\s+real\s+(?:corpus\s+|endowment\s+)?(?:growth|return)\b/i,
      /\breal\s+corpus\s+growth\b/i,
      /\bintergenerational\s+real\s+(?:growth|surplus)\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "realReturnPct",
    patterns: [
      /\breal\s+(?:investment\s+)?return\b/i,
      /\binflation[\s-]*adjusted\s+return\b/i,
    ],
    anti: /\b(?:net\s+real|corpus|hurdle|target)\b/i,
  },
  {
    key: "nominalReturnPct",
    patterns: [
      /\bnominal\s+(?:investment\s+)?return(?:\s*\(%\))?/i,
      /\btotal\s+portfolio\s+return\s*(?:\(%\)|\(nominal\)|%(?!\w))/i,
      /\b(?:annual|net)\s+investment\s+return\s*(?:\(%\)|%(?!\w))/i,
    ],
    anti: /\b(?:hurdle|real|target|required)\b/i,
  },
  {
    key: "cpiInflationPct",
    patterns: [
      /\b(?:cpi|hepi|consumer\s+price)\s+inflation(?:\s+(?:rate|assumption))?\b/i,
      /\binflation\s+(?:rate|assumption)\s*(?:\((?:cpi|hepi|%)\)|%(?!\w))/i,
      /\blong[\s-]*term\s+inflation(?:\s+(?:rate|assumption))?\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "adminFeePct",
    patterns: [
      /\b(?:internal\s+)?(?:(?:admin(?:istrative)?\s*(?:&|and)\s*)?(?:management|investment\s+office)|admin(?:istrative)?)\s+fees?(?:\s+rate\b|\s*\(?%(?!\w)\)?)/i,
      /\boperating\s+expense\s+ratio\s*\(?%(?!\w)\)?/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "unfundedToLiquidPct",
    patterns: [
      /\bunfunded[\s/-]*to[\s/-]*liquid(?:\s+(?:ratio|overhang|assets?))?\b/i,
      /\bunfunded\s+(?:commitments?\s+)?%?\s*of\s+liquid\s+assets?\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "illiquidAllocationPct",
    patterns: [
      /\billiquid(?:ity)?\s+(?:assets?\s+)?(?:(?:allocation|weight|share)\b|%(?!\w))/i,
      /\bprivate\s+markets?\s+(?:illiquid\s+)?(?:allocation|weight)\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "liquidCoverageX",
    patterns: [
      /\b(?:annual\s+)?liquid(?:ity)?\s+(?:buffer\s+)?coverage(?:\s+(?:multiple|ratio))?\b/i,
      /\bliquid\s+assets?\s*\/\s*(?:spending|outflows?)\b/i,
    ],
  },
  // Specific Monetary Lines
  {
    key: "priorYearSpending",
    patterns: [
      /\bprior[\s-]*year\s+(?:endowment\s+|swf\s+)?(?:spending|distribution|withdrawal)\b/i,
      /\b(?:fy\d{2,4}\s+)?previous[\s-]*year\s+spending\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b|weight\b)/i,
  },
  {
    key: "annualSpending",
    patterns: [
      /\b(?:annual\s+)?(?:endowment\s+|swf\s+|yale[\s-]*tobin\s+)?spending\s+distribution\b/i,
      /\bannual\s+(?:endowment\s+|swf\s+)?(?:spending|withdrawal|payout)\b/i,
      /\bpolicy\s+spending\s+payout\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b|prior|previous|floor|ceiling|target|weight)/i,
  },
  {
    key: "operatingBudget",
    patterns: [
      /\b(?:university|institution(?:al)?|sovereign|fiscal)\s+operating\s+budget\b/i,
      /\btotal\s+operating\s+budget\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|dependence|ratio)/i,
  },
  {
    key: "netPrivateCashFlow",
    patterns: [
      /\bnet\s+private\s+(?:markets?\s+)?cash\s*flow\b/i,
      /\bprivate\s+markets?\s+net\s+cash\s*flow\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b)/i,
  },
  {
    key: "annualCapitalCalls",
    patterns: [
      /\b(?:annual\s+|expected\s+)?(?:private\s+(?:markets?\s+)?)?capital\s+calls?\b/i,
      /\bannual\s+private\s+contributions?\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio)/i,
  },
  {
    key: "annualPrivateDistributions",
    patterns: [
      /\b(?:annual\s+|expected\s+)?private\s+(?:markets?\s+)?distributions?\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio)/i,
  },
  {
    key: "unfundedCommitments",
    patterns: [
      /\b(?:total\s+)?unfunded\s+(?:private\s+(?:markets?\s+)?)?(?:capital\s+)?commitments?\b/i,
      /\bundrawn\s+private\s+commitments?\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio|overhang|to[\s/-]*liquid)/i,
  },
  {
    key: "illiquidAssets",
    patterns: [
      /\b(?:total\s+)?illiquid\s+(?:&?\s*private\s+)?(?:assets?|portfolio|investments?)\b/i,
      /\bprivate\s+markets?\s+(?:nav|market\s+value|assets?)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|allocation|weight|ratio|unfunded)/i,
  },
  {
    key: "liquidAssets",
    patterns: [
      /\b(?:total\s+)?liquid\s+(?:assets?|portfolio|reserves?|securities)\b/i,
      /\bpublic\s+&\s+cash\s+liquid\s+assets?\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|allocation|weight|ratio|coverage|unfunded|illiquid)/i,
  },
  {
    key: "newGiftsContributions",
    patterns: [
      /\b(?:new\s+)?(?:gifts?|donations?|philanthropic)\s*(?:&|and|\/)?\s*(?:contributions?|inflows?)?\b/i,
      /\b(?:swf\s+)?fiscal\s+(?:contributions?|inflows?|transfers?|deposits?)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|private\s+contributions?|capital\s+calls?|\bfiscal\s+year\b|\bfiscal\s+(?:balance|deficit|surplus)\b)/i,
  },
  {
    key: "netInvestmentReturn",
    patterns: [
      /\bnet\s+investment\s+(?:return|gain|income)\b/i,
      /\bportfolio\s+investment\s+gain\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b|real\b|nominal\b)/i,
  },
  // Broad NAV Lines LAST
  {
    key: "trailingAvgNav",
    patterns: [
      /\btrailing\s+(?:\d+[\s-]*(?:q|quarter|year|yr)\s+)?(?:avg\.?|average)\s+(?:endowment\s+|swf\s+)?(?:nav|market\s+value|aum)\b/i,
      /\b(?:12[\s-]*quarter|3[\s-]*year)\s+average\s+(?:nav|market\s+value)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b)/i,
  },
  {
    key: "beginningNav",
    patterns: [
      /\bbeginning\s+(?:endowment\s+|swf\s+|fund\s+)?(?:nav|market\s+value|aum|corpus)\b/i,
      /\b(?:endowment\s+|swf\s+)?(?:nav|aum)\s*(?:,|\-|\s+)?\s*(?:beginning|opening|boy)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b)/i,
  },
  {
    key: "endingNav",
    patterns: [
      /\b(?:ending\s+|total\s+)?(?:endowment|swf|sovereign\s+wealth\s+fund)\s+(?:nav|market\s+value|aum|corpus)\b/i,
      /\bending\s+(?:portfolio\s+|fund\s+)?(?:nav|aum)\b/i,
    ],
    anti: /\b(?:beginning|opening|boy|trailing|avg|average|return|spending|ratio|%|pct|rate|growth|illiquid|liquid|unfunded)\b/i,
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

function cellHasError(cell: XlsxCellModel | undefined): string | undefined {
  if (!cell) return undefined;
  if (cell.staleCheckStatus === "EVAL_ERROR") return "EVAL_ERROR";
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!)$/i.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return undefined;
}

function isPercentFormat(numFmt?: string): boolean {
  if (!numFmt) return false;
  return /%/.test(numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, ""));
}

const KNOWN_ISO_CCY_SRC =
  "USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|CNY|HKD|SGD|INR|KRW|SEK|NOK|DKK|BRL|MXN|ZAR|TWD|PLN|AED|SAR";
const KNOWN_ISO_CCY_RE = new RegExp(`\\b(${KNOWN_ISO_CCY_SRC})\\b`, "i");

function detectCurrencyFromNumFmt(numFmt?: string): string | undefined {
  if (!numFmt) return undefined;
  const cleaned = numFmt.replace(/\\./g, "");
  const bracket = cleaned.match(/\[\$([^-\]]+)/);
  if (bracket?.[1]) {
    const sym = bracket[1].trim();
    if (/^(?:USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|CNY|HKD|SGD|INR|KRW|SEK|NOK|DKK|BRL|MXN|ZAR|TWD|PLN|AED|SAR)$/i.test(sym)) return sym.toUpperCase();
    if (sym === "$") return "USD";
    if (sym === "€") return "EUR";
    if (sym === "£") return "GBP";
    if (sym === "¥") return "JPY";
    if (sym === "₹") return "INR";
  }
  const stripped = cleaned.replace(/"[^"]*"/g, "");
  if (/€/.test(stripped)) return "EUR";
  if (/£/.test(stripped)) return "GBP";
  if (/¥/.test(stripped)) return "JPY";
  if (/₹/.test(stripped)) return "INR";
  if (/\$/.test(stripped)) return "USD";
  return undefined;
}

function detectCurrencyFromTextStrict(text: string): string | undefined {
  const m = text.match(KNOWN_ISO_CCY_RE);
  if (m) return m[1]!.toUpperCase();
  if (/€/.test(text)) return "EUR";
  if (/£/.test(text)) return "GBP";
  if (/¥/.test(text)) return "JPY";
  if (/₹/.test(text)) return "INR";
  if (/\$/.test(text)) return "USD";
  return undefined;
}

interface CellNumericParse {
  value: number;
  hasExplicitScale: boolean;
  isPercent: boolean;
  isBps: boolean;
  isZeroDash: boolean;
}

function getParsedCellVal(cell: XlsxCellModel | undefined): CellNumericParse | undefined {
  if (!cell) return undefined;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, hasExplicitScale: false, isPercent: false, isBps: false, isZeroDash: false };
  }
  if (typeof v === "string") {
    const trimmed = v.trim();
    if (!trimmed) return undefined;
    if (/^(?:[-—–]+|n\/a)$/i.test(trimmed)) {
      return { value: 0, hasExplicitScale: false, isPercent: false, isBps: false, isZeroDash: true };
    }
    const isBps = /\bbps\b|\bbasis\s*points?\b/i.test(trimmed);
    const stripped = trimmed.replace(/\s*(?:bps|basis\s*points?|yrs?|years?|x)\s*$/i, "").trim();
    const p = parseFinancialNumber(stripped);
    if (!p) return undefined;
    return {
      value: Number(p.valueMicro) / 1_000_000,
      hasExplicitScale: p.scaleMultiplier > 1n,
      isPercent: Boolean(p.isPercent || /%/.test(trimmed)),
      isBps,
      isZeroDash: Boolean(p.isZeroDash),
    };
  }
  return undefined;
}

function normalizePctValue(
  raw: number,
  numFmt: string | undefined,
  label: string,
  parsedIsPercent: boolean,
): number {
  if (parsedIsPercent) return raw;
  if (isPercentFormat(numFmt)) return raw * 100;
  const labelSaysPct = /%|\bpct\b|\bpercent/i.test(label);
  if (!labelSaysPct && raw !== 0 && Math.abs(raw) <= 1.0) return raw * 100;
  return raw;
}

function detectCurrencyFromHeaderContextual(text: string): string | undefined {
  // RT147-20: Never match initials on "Prepared by: SAR" / "Reviewer: CAD" metadata lines; require currency context for ISO codes!
  if (/^\s*(?:prepared\s+by|reviewed\s+by|reviewer|analyst|author|owner|contact|manager)\s*[:\-]/i.test(text)) {
    return undefined;
  }
  const isoCtx = text.match(
    new RegExp(
      `(?:\\(\\s*(${KNOWN_ISO_CCY_SRC})\\b|\\bin\\s+(${KNOWN_ISO_CCY_SRC})\\b|\\b(${KNOWN_ISO_CCY_SRC})\\s+(?:in\\s+)?(?:millions?|billions?|thousands?|mm|mn|bn|m|b|k)\\b|\\b(?:currency|ccy|denominated\\s+in|reporting\\s+currency)\\s*[:\\-]?\\s*(${KNOWN_ISO_CCY_SRC})\\b|^\\s*(${KNOWN_ISO_CCY_SRC})\\s*$)`,
      "i",
    ),
  );
  if (isoCtx) {
    const hit = isoCtx[1] ?? isoCtx[2] ?? isoCtx[3] ?? isoCtx[4] ?? isoCtx[5];
    if (hit) return hit.toUpperCase();
  }
  if (/€/.test(text)) return "EUR";
  if (/£/.test(text)) return "GBP";
  if (/¥/.test(text)) return "JPY";
  if (/₹/.test(text)) return "INR";
  if (/\$/.test(text)) return "USD";
  return undefined;
}

function detectCurrency(
  xlsx?: XlsxWorkbookModel,
  pdf?: PdfExtractionResult,
  override?: string,
): string {
  if (override) return override.toUpperCase();
  if (xlsx) {
    const activeSheets = xlsx.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    const orderedSheets = [
      ...activeSheets.filter((s) => EXPLICIT_SWF_SHEET_RE.test(s.name)),
      ...activeSheets.filter((s) => !EXPLICIT_SWF_SHEET_RE.test(s.name)),
    ];
    // Pass 1: Explicit currency banners / symbols in header rows (rows 1..6) across sheets
    for (const s of orderedSheets) {
      for (const cell of s.cells.values()) {
        if (cell.row <= 6 && typeof cell.cachedValue === "string") {
          const t = detectCurrencyFromHeaderContextual(cell.cachedValue);
          if (t) return t;
        }
      }
    }
    // Pass 2: Cell number formats on monetary cells
    for (const s of orderedSheets) {
      for (const cell of s.cells.values()) {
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
    const t = detectCurrencyFromHeaderContextual(joined) ?? detectCurrencyFromTextStrict(joined);
    if (t) return t;
  }
  return "USD";
}

function detectRowScaleMultiplier(label: string, sheetBannerScale: number): number {
  const l = label.toLowerCase();
  const ccy = "(?:[\\$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|jpy|hkd|sgd|sek|nok|dkk|inr|cny|krw|brl|mxn|zar|twd|pln|aed|sar)";
  if (
    new RegExp(
      `\\(\\s*(?:${ccy}\\s*)?(?:in\\s+)?(?:actual|units?|exact|dollars?)(?:\\s+(?:dollars?|units?|amounts?))?\\s*\\)`,
      "i",
    ).test(l)
  ) {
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

function pivotTwoDigitYear(yy: number): number {
  return yy >= 70 ? 1900 + yy : 2000 + yy;
}

function parsePeriodSortRank(header: string): number | undefined {
  const s = normalizeLabel(header).replace(/_/g, " ");
  if (!s) return undefined;
  const q4 = s.match(/\bQ([1-4])[\s'\-]*(19\d{2}|20\d{2})\b/i) ?? s.match(/\b([1-4])Q[\s'\-]*(19\d{2}|20\d{2})\b/i);
  if (q4) return Number(q4[2]) * 10 + Number(q4[1]);
  const q2 = s.match(/\bQ([1-4])[\s'\-]*(\d{2})\b/i) ?? s.match(/\b([1-4])Q[\s'\-]*(\d{2})\b/i);
  if (q2) return pivotTwoDigitYear(Number(q2[2])) * 10 + Number(q2[1]);
  const fy4 = s.match(/\b(?:FY|CY|YE)[\s'\-]*(19\d{2}|20\d{2})(?:E|A|P)?\b/i);
  if (fy4) return Number(fy4[1]) * 10 + 5;
  const fy2 = s.match(/\b(?:FY|CY|YE)[\s'\-]*(\d{2})(?:E|A|P)?\b/i);
  if (fy2) return pivotTwoDigitYear(Number(fy2[1])) * 10 + 5;
  const yr = s.match(/\b(20\d{2}|19\d{2})\b/);
  if (yr) return Number(yr[1]) * 10 + 5;
  return undefined;
}

const PROJECTED_COL_HEADER_RE = /\b(?:target|budget|plan|forecast|projected|projection|goal|policy|long[\s-]*term|pro\s*forma|scenario|stress)\b/i;

const ALLOC_SUBTOTAL_SKIP_RE =
  /^(?:(?:sub[\s-]*total|subtotal)(?:\s*[\-–—:]\s*.*|\s+.*)?|total\s+(?:liquid|illiquid|public|private|marketable|non[\s-]*marketable|fixed\s+income|equities?|alternatives?|real\s+assets?|hedge\s+funds?|cash|absolute\s+return|credit|venture|buyout|growth)(?:\s+.*)?)$/i;

const ALLOC_TOTAL_STOP_RE =
  /^(?:total(?:\s+(?:endowment|swf|portfolio|fund|assets?|nav|aum|allocation|all|commitments?|unfunded|market\s+value))*|grand\s*total|sum(?:\s+of\s+assets)?)(?:\s*\([^)]*\))?$/i;

interface AllocTableFooting {
  sheet: string;
  tableIdx: number;
  start: number;
  end: number;
  marketValue?: ExtractedField;
  targetWeightPct?: ExtractedField;
  actualWeightPct?: ExtractedField;
  unfundedCommitments?: ExtractedField;
}

function parseSheetFieldsAndAlloc(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  assetClasses: SwfAssetClassRow[],
  allocFootings: AllocTableFooting[],
  tableCounter: { next: number },
  isExplicitSheet: boolean,
): void {
  let maxRow = 0;
  let maxCol = 0;
  let bannerScale = 1;
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    if (cell.row <= 6 && typeof cell.cachedValue === "string") {
      const s = Math.max(Number(detectScaleBanner(cell.cachedValue)) || 1, detectRowScaleMultiplier(cell.cachedValue, 1));
      if (s > bannerScale) bannerScale = s;
    }
  }
  if (maxRow === 0 || maxCol === 0) return;

  const allocRowSet = new Set<number>();

  // Detect Asset Class / Liquidity Tier Allocation tables
  let rScan = 1;
  while (rScan <= maxRow) {
    const cand: {
      name?: number;
      tier?: number;
      mv?: number;
      targetWt?: number;
      actualWt?: number;
      unfunded?: number;
    } = {};
    for (let c = 1; c <= maxCol; c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${rScan}`);
      if (typeof cell?.cachedValue !== "string") continue;
      const h = normalizeLabel(cell.cachedValue);
      if (!h) continue;
      if (cand.name === undefined && /\b(?:asset\s+class|sleeve|strategy|bucket|category|segment)\b/i.test(h) && !/\b(?:weight|allocation|value|tier|unfunded)\b/i.test(h)) {
        cand.name = c;
      } else if (cand.tier === undefined && /\b(?:liquidity\s+tier|liquidity|tier|horizon)\b/i.test(h)) {
        cand.tier = c;
      } else if (cand.mv === undefined && /\b(?:market\s+value|mv|nav|aum|fair\s+value)\b/i.test(h) && !/(?:%|\bpct\b|\bpercent|\bweight|\ballocation|\bshare|\bdrift|\bratio|\bchange)/i.test(h)) {
        cand.mv = c;
      } else if (cand.targetWt === undefined && /\b(?:target|policy)\s+(?:weight|allocation)\b/i.test(h) && !/\b(?:drift|variance|delta|diff|bps)\b/i.test(h)) {
        cand.targetWt = c;
      } else if (cand.actualWt === undefined && /\b(?:actual\s+)?(?:weight|allocation|share)\b/i.test(h) && !/\b(?:target|policy|drift|variance|delta|diff|change|spread|bps|over\/under)\b/i.test(h)) {
        cand.actualWt = c;
      } else if (cand.unfunded === undefined && /\b(?:unfunded|undrawn\s+commitments?)\b/i.test(h) && !/(?:%|\bpct\b|\bpercent|\bratio|\bweight|\bshare|\boverhang)/i.test(h)) {
        cand.unfunded = c;
      }
    }

    if (cand.name !== undefined && cand.mv !== undefined && (cand.actualWt !== undefined || cand.targetWt !== undefined || cand.unfunded !== undefined)) {
      allocRowSet.add(rScan);
      const curTableIdx = tableCounter.next++;
      const start = assetClasses.length;
      const getHdr = (ci?: number) => (ci !== undefined ? String(sheet.cells.get(`${colIndexToLetter(ci)}${rScan}`)?.cachedValue ?? "") : "");
      const mvScale = detectRowScaleMultiplier(getHdr(cand.mv), bannerScale);
      const unfScale = detectRowScaleMultiplier(getHdr(cand.unfunded), bannerScale);
      const twHdr = getHdr(cand.targetWt);
      const awHdr = getHdr(cand.actualWt);

      let totMv: ExtractedField | undefined;
      let totTw: ExtractedField | undefined;
      let totAw: ExtractedField | undefined;
      let totUnf: ExtractedField | undefined;

      let r = rScan + 1;
      for (; r <= maxRow; r++) {
        const nameCell = sheet.cells.get(`${colIndexToLetter(cand.name)}${r}`);
        const rawName = typeof nameCell?.cachedValue === "string" ? normalizeLabel(nameCell.cachedValue) : "";
        if (!rawName) {
          const hasAny = cand.mv !== undefined && getParsedCellVal(sheet.cells.get(`${colIndexToLetter(cand.mv)}${r}`));
          if (!hasAny) break;
          continue;
        }
        const readMoney = (colIdx: number | undefined, colScale: number) => {
          if (colIdx === undefined) return { val: undefined, ref: undefined };
          const addr = `${colIndexToLetter(colIdx)}${r}`;
          const cell = sheet.cells.get(addr);
          const p = getParsedCellVal(cell);
          if (!p) return { val: undefined, ref: undefined };
          if (p.isZeroDash) return { val: 0, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
          // RT147-19: Reject percent/bps cells inside monetary columns!
          if (isPercentFormat(cell?.numFmt) || p.isPercent || p.isBps) return { val: undefined, ref: undefined };
          const scale = p.hasExplicitScale ? 1 : detectRowScaleMultiplier(rawName, colScale);
          return { val: p.value * scale, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
        };
        const readPct = (colIdx: number | undefined, hdrTxt: string) => {
          if (colIdx === undefined) return { val: undefined, ref: undefined };
          const addr = `${colIndexToLetter(colIdx)}${r}`;
          const cell = sheet.cells.get(addr);
          const p = getParsedCellVal(cell);
          if (!p) return { val: undefined, ref: undefined };
          if (p.isZeroDash) return { val: 0, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
          // RT147-19: Reject currency-formatted / scaled monetary values inside weight columns!
          if (!p.isPercent && !isPercentFormat(cell?.numFmt)) {
            if (p.hasExplicitScale || (cell?.numFmt && detectCurrencyFromNumFmt(cell.numFmt))) {
              return { val: undefined, ref: undefined };
            }
          }
          const hdrSaysPct = /%|\bpct\b|\bpercent/i.test(hdrTxt);
          const val = p.isPercent
            ? p.value
            : isPercentFormat(cell?.numFmt)
              ? p.value * 100
              : !hdrSaysPct && p.value !== 0 && Math.abs(p.value) <= 1.0
                ? p.value * 100
                : p.value;
          return { val, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
        };

        if (ALLOC_SUBTOTAL_SKIP_RE.test(rawName)) {
          allocRowSet.add(r);
          continue;
        }
        if (ALLOC_TOTAL_STOP_RE.test(rawName)) {
          allocRowSet.add(r);
          const mv = readMoney(cand.mv, mvScale);
          const tw = readPct(cand.targetWt, twHdr);
          const aw = readPct(cand.actualWt, awHdr);
          const unf = readMoney(cand.unfunded, unfScale);
          if (mv.val !== undefined && mv.ref) totMv = { value: mv.val, ref: mv.ref, score: 10 };
          if (tw.val !== undefined && tw.ref) totTw = { value: tw.val, ref: tw.ref, score: 10 };
          if (aw.val !== undefined && aw.ref) totAw = { value: aw.val, ref: aw.ref, score: 10 };
          if (unf.val !== undefined && unf.ref) totUnf = { value: unf.val, ref: unf.ref, score: 10 };
          break;
        }
        allocRowSet.add(r);

        const mv = readMoney(cand.mv, mvScale);
        const tw = readPct(cand.targetWt, twHdr);
        const aw = readPct(cand.actualWt, awHdr);
        const unf = readMoney(cand.unfunded, unfScale);
        const tierCell = cand.tier !== undefined ? sheet.cells.get(`${colIndexToLetter(cand.tier)}${r}`) : undefined;
        const liquidityTier = typeof tierCell?.cachedValue === "string" ? normalizeLabel(tierCell.cachedValue) : undefined;

        if (mv.val !== undefined || aw.val !== undefined) {
          const refs: SwfAssetClassRow["refs"] = {};
          if (mv.ref) refs.marketValue = mv.ref;
          if (tw.ref) refs.targetWeightPct = tw.ref;
          if (aw.ref) refs.actualWeightPct = aw.ref;
          if (unf.ref) refs.unfundedCommitments = unf.ref;
          assetClasses.push({
            assetClass: rawName,
            row: r,
            tableIdx: curTableIdx,
            liquidityTier,
            marketValue: mv.val,
            targetWeightPct: tw.val,
            actualWeightPct: aw.val,
            unfundedCommitments: unf.val,
            refs,
          });
        }
      }
      if (assetClasses.length > start && (totMv || totTw || totAw || totUnf)) {
        allocFootings.push({
          sheet: sheet.name,
          tableIdx: curTableIdx,
          start,
          end: assetClasses.length,
          marketValue: totMv,
          targetWeightPct: totTw,
          actualWeightPct: totAw,
          unfundedCommitments: totUnf,
        });
      }
      rScan = r + 1;
      continue;
    }
    rScan++;
  }

  // Latest-period column detection (RT147-13: exclude Target/Budget/Plan columns unless all period columns are projected!)
  let preferredPeriodCol: number | undefined;
  let periodHeaderCols: number[] = [];
  let bestPeriodCount = 0;
  for (let r = 1; r <= Math.min(12, maxRow); r++) {
    if (allocRowSet.has(r)) continue;
    const actualCols: Array<{ c: number; rank: number }> = [];
    const projCols: Array<{ c: number; rank: number }> = [];
    for (let c = 1; c <= maxCol; c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${r}`);
      if (typeof cell?.cachedValue !== "string") continue;
      const rank = parsePeriodSortRank(cell.cachedValue);
      if (rank !== undefined) {
        if (PROJECTED_COL_HEADER_RE.test(cell.cachedValue)) projCols.push({ c, rank });
        else actualCols.push({ c, rank });
      }
    }
    const totalP = actualCols.length + projCols.length;
    const pool = actualCols.length > 0 ? actualCols : projCols;
    if (totalP >= 2 && totalP >= bestPeriodCount && pool.length > 0) {
      pool.sort((a, b) => b.rank - a.rank);
      bestPeriodCount = totalP;
      preferredPeriodCol = pool[0]!.c;
      periodHeaderCols = [...actualCols, ...projCols].map((x) => x.c);
    }
  }

  for (let r = 1; r <= maxRow; r++) {
    if (allocRowSet.has(r)) continue;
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
          // RT147-13: If this row has values in OTHER multi-period columns (e.g. FY2025 populated, FY2026 blank), do NOT pull stale FY2025!
          // Only fall back to single-column policy parameter block when ONLY one value sits in the immediate value column (c+1) and no other period columns have values!
          const otherPeriodPopulated = periodHeaderCols.some(
            (pc) => pc !== preferredPeriodCol && pc > c + 1 && getParsedCellVal(sheet.cells.get(`${colIndexToLetter(pc)}${r}`)) !== undefined,
          );
          if (otherPeriodPopulated) continue;
          const prevPeriodCol = periodHeaderCols.find((pc) => pc === c + 1);
          if (prevPeriodCol !== undefined) {
            // Check whether rows directly above/below use preferredPeriodCol (multi-period table row with missing latest period)
            // vs a standalone single-column policy block (where preferredPeriodCol is empty on adjacent rows too)!
            const adjHasPref =
              getParsedCellVal(sheet.cells.get(`${colIndexToLetter(preferredPeriodCol)}${r - 1}`)) !== undefined ||
              getParsedCellVal(sheet.cells.get(`${colIndexToLetter(preferredPeriodCol)}${r + 1}`)) !== undefined;
            if (adjHasPref) continue;
          }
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
            if (
              !/^\(?(?:\$|€|£|¥|₹|%|pct|bps|yrs?|years?|x|\$m|\$mm|\$mn|\$b|\$bn|\$k|€m|£m|mm|mn|bn|usd|eur|gbp|jpy|chf|cad|aud|nzd|inr|sgd|hkd|aed|sar)\)?$/i.test(
                cand.cachedValue.trim(),
              )
            ) {
              break;
            }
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
      if (PCT_FIELDS.has(key) && !parsedVal.isPercent && !isPercentFormat(valCell.numFmt)) {
        if (parsedVal.hasExplicitScale || (valCell.numFmt && detectCurrencyFromNumFmt(valCell.numFmt))) continue;
      }

      let colHeaderScale = bannerScale;
      if (MONETARY_FIELDS.has(key) && !parsedVal.hasExplicitScale) {
        const valColIdx = valCell.col;
        // RT147-22: Scan upwards from r-1 (up to 12 rows above) to catch sub-table column headers on row 5+!
        for (let hr = r - 1; hr >= Math.max(1, r - 12); hr--) {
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
        finalVal = parsedVal.isBps ? parsedVal.value / 100 : normalizePctValue(parsedVal.value, valCell.numFmt, label, parsedVal.isPercent);
      } else if (MONETARY_FIELDS.has(key)) {
        const scale = parsedVal.hasExplicitScale ? 1 : detectRowScaleMultiplier(label, colHeaderScale);
        finalVal = parsedVal.value * scale;
      } else if (RATIO_X_FIELDS.has(key)) {
        finalVal = parsedVal.value;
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

function parsePdfSwf(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  assetClasses: SwfAssetClassRow[],
  allocFootings: AllocTableFooting[],
  tableCounter: { next: number },
): void {
  for (const tbl of pdf.tables) {
    const pageLabel = `Page ${tbl.page}`;
    // RT147-11: When tbl.bannerScale is explicitly set (including downward overrides via applyTableScaleOverrides!), trust it as authoritative!
    const tblScale =
      tbl.bannerScale !== undefined && tbl.bannerScale > 0n
        ? Number(tbl.bannerScale)
        : Math.max(
            Number(detectScaleBanner(`${tbl.title} ${tbl.bannerText ?? ""}`)) || 1,
            detectRowScaleMultiplier(`${tbl.title} ${tbl.bannerText ?? ""}`, 1),
          );
    const hdrs = tbl.headers.map((h) => normalizeLabel(h));
    const allCols = tbl.rows.flatMap((r) => r.cells.map((c) => c.colIndex));
    const minCol = allCols.length > 0 ? Math.min(...allCols) : 0;
    const distinctColCount = new Set(allCols).size;
    // RT147-10: Align PDF firstIsLabel with Excel (include bucket|category|segment) & fallback when hdrs.length > distinctColCount!
    const firstIsLabel =
      hdrs.length > 0 &&
      (/\b(?:asset\s+class|sleeve|strategy|bucket|category|segment|metric|parameter|item|line\s*item)\b/i.test(hdrs[0]!) ||
        (distinctColCount > 0 && hdrs.length === distinctColCount + 1 && !/\b(?:market\s+value|mv|nav|aum|weight|allocation|unfunded)\b/i.test(hdrs[0]!)));
    const offset = firstIsLabel && minCol === 0 ? -1 : 0;

    let mvCol = -1;
    let twCol = -1;
    let awCol = -1;
    let unfCol = -1;
    const numIdx = new Map<string, number>();
    let seq = minCol;
    const isPdfMvHdr = (h: string) =>
      /\b(?:market\s+value|mv|nav|aum|fair\s+value)\b/i.test(h) && !/(?:%|\bpct\b|\bpercent|\bweight|\ballocation|\bshare|\bdrift|\bratio|\bchange)/i.test(h);
    const isPdfTwHdr = (h: string) =>
      /\b(?:target|policy)\s+(?:weight|allocation)\b/i.test(h) && !/\b(?:drift|variance|delta|diff|bps)\b/i.test(h);
    const isPdfAwHdr = (h: string) =>
      /\b(?:actual\s+)?(?:weight|allocation|share)\b/i.test(h) && !/\b(?:target|policy|drift|variance|delta|diff|change|spread|bps|over\/under)\b/i.test(h);
    const isPdfUnfHdr = (h: string) =>
      /\b(?:unfunded|undrawn\s+commitments?)\b/i.test(h) && !/(?:%|\bpct\b|\bpercent|\bratio|\bweight|\bshare|\boverhang)/i.test(h);

    for (let hi = 0; hi < hdrs.length; hi++) {
      const h = hdrs[hi]!;
      const isTextHdr = (hi === 0 && firstIsLabel) || /\b(?:liquidity\s+tier|liquidity|tier|horizon|notes?)\b/i.test(h);
      const ci = hi + offset;
      if (ci >= 0) {
        if (mvCol < 0 && isPdfMvHdr(h)) mvCol = ci;
        else if (twCol < 0 && isPdfTwHdr(h)) twCol = ci;
        else if (awCol < 0 && isPdfAwHdr(h)) awCol = ci;
        else if (unfCol < 0 && isPdfUnfHdr(h)) unfCol = ci;
      }
      if (!isTextHdr) {
        if (!numIdx.has("mv") && isPdfMvHdr(h)) numIdx.set("mv", seq);
        else if (!numIdx.has("tw") && isPdfTwHdr(h)) numIdx.set("tw", seq);
        else if (!numIdx.has("aw") && isPdfAwHdr(h)) numIdx.set("aw", seq);
        else if (!numIdx.has("unf") && isPdfUnfHdr(h)) numIdx.set("unf", seq);
        seq++;
      }
    }
    const maxColSeen = allCols.length > 0 ? Math.max(...allCols) : -1;
    if (maxColSeen >= 0 && Math.max(mvCol, twCol, awCol, unfCol) > maxColSeen) {
      mvCol = numIdx.get("mv") ?? mvCol;
      twCol = numIdx.get("tw") ?? twCol;
      awCol = numIdx.get("aw") ?? awCol;
      unfCol = numIdx.get("unf") ?? unfCol;
    }

    if (mvCol >= 0 && (awCol >= 0 || twCol >= 0 || unfCol >= 0)) {
      const curIdx = tableCounter.next++;
      const start = assetClasses.length;
      let totMv: ExtractedField | undefined;
      let totTw: ExtractedField | undefined;
      let totAw: ExtractedField | undefined;
      let totUnf: ExtractedField | undefined;
      for (const r of tbl.rows) {
        const name = normalizeLabel(r.label);
        if (!name || ALLOC_SUBTOTAL_SKIP_RE.test(name)) continue;
        const byCol = new Map(r.cells.map((c) => [c.colIndex, c]));
        const findByPred = (pred: (h: string) => boolean, fb: number) => {
          const byH = r.cells.find((c) => c.colHeader && pred(normalizeLabel(c.colHeader)));
          return byH ?? (fb >= 0 ? byCol.get(fb) : undefined);
        };
        const mvC = findByPred(isPdfMvHdr, mvCol);
        const twC = findByPred(isPdfTwHdr, twCol);
        const awC = findByPred(isPdfAwHdr, awCol);
        const unfC = findByPred(isPdfUnfHdr, unfCol);
        const parsePdfMoneyCell = (c: typeof mvC) => {
          if (!c) return undefined;
          if (c.parsed.isZeroDash) return 0;
          if (c.parsed.isPercent || /%/.test(c.rawText) || c.parsed.isBps || /\bbps\b/i.test(c.rawText)) return undefined;
          return pdfCellMonetaryValue(c, name, tblScale);
        };
        const mv = parsePdfMoneyCell(mvC);
        const parsePdfWt = (c: typeof twC) => {
          if (!c) return undefined;
          if (c.parsed.isZeroDash) return 0;
          if (!c.parsed.isPercent && !/%/.test(c.rawText) && c.parsed.scaleMultiplier > 1n && c.scaleSource !== "banner") return undefined;
          if (!c.parsed.isPercent && !/%/.test(c.rawText) && /[$€£¥₹]/.test(c.rawText)) return undefined;
          const v = pdfCellUnscaledValue(c);
          return c.parsed.isPercent || /%/.test(c.rawText) ? v : v !== 0 && Math.abs(v) <= 1 ? v * 100 : v;
        };
        const tw = parsePdfWt(twC);
        const aw = parsePdfWt(awC);
        const unf = parsePdfMoneyCell(unfC);
        const refBase: SwfCellRef = { sheet: pageLabel, address: `${tbl.id}:R${r.rowIndex + 1}`, label: name, sourceKind: "pdf" };
        if (ALLOC_TOTAL_STOP_RE.test(name)) {
          if (mv !== undefined) totMv = { value: mv, ref: refBase, score: 10 };
          if (tw !== undefined) totTw = { value: tw, ref: refBase, score: 10 };
          if (aw !== undefined) totAw = { value: aw, ref: refBase, score: 10 };
          if (unf !== undefined) totUnf = { value: unf, ref: refBase, score: 10 };
          break;
        }
        if (mv !== undefined || aw !== undefined) {
          assetClasses.push({
            assetClass: name,
            row: r.rowIndex + 1,
            tableIdx: curIdx,
            marketValue: mv,
            targetWeightPct: tw,
            actualWeightPct: aw,
            unfundedCommitments: unf,
            refs: {
              ...(mv !== undefined ? { marketValue: refBase } : {}),
              ...(tw !== undefined ? { targetWeightPct: refBase } : {}),
              ...(aw !== undefined ? { actualWeightPct: refBase } : {}),
              ...(unf !== undefined ? { unfundedCommitments: refBase } : {}),
            },
          });
        }
      }
      if (assetClasses.length > start && (totMv || totTw || totAw || totUnf)) {
        allocFootings.push({ sheet: pageLabel, tableIdx: curIdx, start, end: assetClasses.length, marketValue: totMv, targetWeightPct: totTw, actualWeightPct: totAw, unfundedCommitments: totUnf });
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
      const cell = targetPdfCol !== undefined ? r.cells.find((c) => c.colIndex === targetPdfCol) : (r.cells.find((c) => c.parsed && !c.parsed.isZeroDash) ?? r.cells[0]);
      if (!cell || !cell.parsed) continue;
      const rawNum = MONETARY_FIELDS.has(key)
        ? (cell.parsed.isZeroDash ? 0 : Number(cell.parsed.valueMicro) / 1_000_000)
        : pdfCellUnscaledValue(cell);
      if (!Number.isFinite(rawNum)) continue;
      const rawIsBps = Boolean(cell.parsed.isBps || /\bbps\b|\bbasis\s*points?\b/i.test(cell.rawText));
      if (MONETARY_FIELDS.has(key) && (cell.parsed.isPercent || /%/.test(cell.rawText) || rawIsBps)) continue;
      if (PCT_FIELDS.has(key) && !cell.parsed.isPercent && !/%/.test(cell.rawText) && cell.parsed.scaleMultiplier > 1n && cell.scaleSource !== "banner") continue;

      let finalVal = rawNum;
      if (PCT_FIELDS.has(key)) {
        finalVal = rawIsBps ? rawNum / 100 : normalizePctValue(rawNum, undefined, lbl, Boolean(cell.parsed.isPercent || /%/.test(cell.rawText)));
      } else if (MONETARY_FIELDS.has(key)) {
        finalVal = pdfCellMonetaryValue(cell, lbl, tblScale);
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
      finalVal = ncIsBps ? rawNum / 100 : normalizePctValue(rawNum, undefined, lbl, Boolean(nc.parsed.isPercent || /%/.test(nc.rawText)));
    } else if (MONETARY_FIELDS.has(key)) {
      finalVal = nc.parsed.scaleMultiplier > 1n ? rawNum : rawNum * detectRowScaleMultiplier(lbl, 1);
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

export function formatSwfMoney(value: number | undefined, currency = "USD"): string {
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

export function runEndowmentSpendingAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: EndowmentSpendingAuditOptions = {},
): EndowmentSpendingAuditReport {
  const maxSpendingRatePct = safeOpt(options.maxSpendingRatePct, 5.5, 2, 10);
  const maxIlliquidPct = safeOpt(options.maxIlliquidPct, 55, 15, 85);
  const maxUnfundedToLiquidPct = safeOpt(options.maxUnfundedToLiquidPct, 50, 10, 100);
  const minLiquidCoverageX = safeOpt(options.minLiquidCoverageX, 3.0, 1.0, 10.0);

  let sourceKind: "xlsx" | "pdf" | "none" = input.xlsxModel ? "xlsx" : input.pdfModel ? "pdf" : "none";
  let sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "No source";
  let currency = detectCurrency(input.xlsxModel, input.pdfModel, options.currency);
  const warnings: string[] = [];
  const checks: SwfAuditCheck[] = [];
  const fields = new Map<FieldKey, ExtractedField>();
  const assetClasses: SwfAssetClassRow[] = [];
  const allocFootings: AllocTableFooting[] = [];
  const tableCounter = { next: 0 };

  let explicitSheetsCount = 0;
  if (input.xlsxModel) {
    const sheets = input.xlsxModel.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    const explicitSheets = sheets.filter((s) => EXPLICIT_SWF_SHEET_RE.test(s.name));
    explicitSheetsCount = explicitSheets.length;

    const parsedSheets = sheets.map((s) => {
      const sFields = new Map<FieldKey, ExtractedField>();
      const sRows: SwfAssetClassRow[] = [];
      const sFootings: AllocTableFooting[] = [];
      parseSheetFieldsAndAlloc(s, sFields, sRows, sFootings, tableCounter, EXPLICIT_SWF_SHEET_RE.test(s.name));
      let sCore = 0;
      for (const k of CORE_UNAMBIGUOUS_SWF_ANCHORS) if (sFields.has(k)) sCore++;
      const sRank = parsePeriodSortRank(s.name) ?? 0;
      return { sheet: s, sFields, sRows, sFootings, sCore, sRank, isExplicit: EXPLICIT_SWF_SHEET_RE.test(s.name) };
    });
    parsedSheets.sort((a, b) => {
      if ((b.isExplicit ? 1 : 0) !== (a.isExplicit ? 1 : 0)) return (b.isExplicit ? 1 : 0) - (a.isExplicit ? 1 : 0);
      if (b.sRank !== a.sRank) return b.sRank - a.sRank;
      return b.sCore - a.sCore;
    });
    const primaryPs = parsedSheets[0];
    const primaryRank = primaryPs?.sRank ?? 0;
    const maxRank = parsedSheets.reduce((mx, p) => Math.max(mx, p.sRank), 0);
    const activeSheetNames = new Set<string>(explicitSheets.map((s) => s.name));
    for (const ps of parsedSheets) {
      // RT147-14: Prevent historical period tabs (e.g. FY2024_History) from bleeding into unranked primary explicit sheets or newer tabs!
      if (primaryRank > 0 && ps.sRank > 0 && ps.sRank !== primaryRank) continue;
      if (maxRank > 0 && ps.sRank > 0 && ps.sRank < maxRank) continue;
      if (primaryPs?.isExplicit && primaryRank === 0 && !ps.isExplicit && ps.sRank > 0) continue;
      let contributed = false;
      for (const [k, v] of ps.sFields.entries()) {
        if (!fields.has(k)) {
          fields.set(k, v);
          contributed = true;
        }
      }
      const offsetStart = assetClasses.length;
      if (ps.sRows.length > 0) contributed = true;
      assetClasses.push(...ps.sRows);
      for (const f of ps.sFootings) {
        allocFootings.push({ ...f, start: f.start + offsetStart, end: f.end + offsetStart });
      }
      if (contributed) activeSheetNames.add(ps.sheet.name);
    }

    // RT147-01: Scan formula errors on ALL explicit SWF sheets AND every companion sheet contributing fields or allocation rows!
    const sheetsToScanErrors =
      activeSheetNames.size > 0
        ? sheets.filter((s) => activeSheetNames.has(s.name))
        : sheets;

    let errIdx = 0;
    for (const s of sheetsToScanErrors) {
      for (const [addr, cell] of s.cells.entries()) {
        const err = cellHasError(cell);
        if (err) {
          errIdx++;
          if (errIdx <= 20) {
            checks.push({
              id: `SWF-ERR-${errIdx}`,
              kind: "SWF_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency,
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. Endowment spending policy & illiquidity pacing proofs cannot be certified with broken formulas.`,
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
    for (const k of CORE_UNAMBIGUOUS_SWF_ANCHORS) if (map.has(k)) n++;
    return n;
  };
  let coreAnchorCount = countCoreAnchors();

  if (input.pdfModel && (!input.xlsxModel || (coreAnchorCount < 2 && assetClasses.length === 0))) {
    const pdfFields = new Map<FieldKey, ExtractedField>();
    const pdfRows: SwfAssetClassRow[] = [];
    const pdfFootings: AllocTableFooting[] = [];
    const pdfCounter = { next: 0 };
    parsePdfSwf(input.pdfModel, pdfFields, pdfRows, pdfFootings, pdfCounter);
    const pdfCoreCount = countCoreAnchors(pdfFields);
    if (pdfCoreCount >= 2 || pdfRows.length > 0 || !input.xlsxModel) {
      fields.clear();
      for (const [k, v] of pdfFields.entries()) fields.set(k, v);
      assetClasses.length = 0;
      assetClasses.push(...pdfRows);
      allocFootings.length = 0;
      allocFootings.push(...pdfFootings);
      if (pdfCoreCount >= 2 || pdfRows.length > 0) checks.length = 0;
      coreAnchorCount = pdfCoreCount;
      if (coreAnchorCount >= 2 || assetClasses.length > 0) {
        sourceKind = "pdf";
        sourceName = input.pdfModel.fileName;
        currency = detectCurrency(undefined, input.pdfModel, options.currency);
      }
    }
  }

  const getVal = (k: FieldKey): number | undefined => fields.get(k)?.value;
  const getRef = (k: FieldKey): SwfCellRef | undefined => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): SwfCellRef[] =>
    keys.map((k) => getRef(k)).filter((r): r is SwfCellRef => r !== undefined);

  // RT147-03: Require at least one genuine Endowment / SWF spending/real-power/illiquidity anchor (never pass on bare PE FoF unfunded+liquid or a bare marketing Budget_Pacing table!)
  const distinctiveAnchorCount = DISTINCTIVE_SWF_ANCHORS.reduce((acc, k) => acc + (fields.has(k) ? 1 : 0), 0);
  const hasDistinctiveSwfAnchor = distinctiveAnchorCount > 0;

  if (!hasDistinctiveSwfAnchor || (coreAnchorCount < 2 && !(assetClasses.length > 0 && distinctiveAnchorCount >= 1))) {
    warnings.push(
      "Insufficient Sovereign Wealth Fund / Endowment Spending Policy anchors detected (need >= 2 among Annual Spending, Effective Spending Rate, Yale/Tobin Smoothing Weight, Policy Target Rate, Real Purchasing Power Hurdle, Illiquid Allocation, Unfunded Overhang, Liquid Coverage, or >= 1 distinctive anchor with an Asset-Class Liquidity Schedule).",
    );
    const hasRelevantErrors = (explicitSheetsCount > 0 || distinctiveAnchorCount > 0) && checks.some((c) => c.status === "FAIL");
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
        assetClassCount: 0,
        swfScore: 0,
        swfGrade: "F",
      },
      checks: keptChecks,
      assetClasses: [],
      warnings,
    };
  }

  const hasExplicitMat = options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0;
  const scaleBase = Math.max(
    Math.abs(getVal("endingNav") ?? 0),
    Math.abs(getVal("beginningNav") ?? 0),
    Math.abs(getVal("trailingAvgNav") ?? 0),
    Math.abs(getVal("annualSpending") ?? 0),
    1,
  );
  const moneyTol = hasExplicitMat ? options.materiality! : Math.max(1000, scaleBase * 0.001);

  const addCheck = (chk: Omit<SwfAuditCheck, "severity"> & { severity?: "GREEN" | "AMBER" | "RED" }) => {
    const severity: "GREEN" | "AMBER" | "RED" =
      chk.severity ?? (chk.status === "PASS" ? "GREEN" : chk.status === "WARNING" ? "AMBER" : "RED");
    checks.push({ ...chk, severity });
  };

  const beginningNav = getVal("beginningNav");
  const netInvestmentReturn = getVal("netInvestmentReturn");
  const newGiftsContributions = getVal("newGiftsContributions");
  const annualSpending = getVal("annualSpending");
  const endingNav = getVal("endingNav");
  const trailingAvgNav = getVal("trailingAvgNav");
  const effectiveSpendingRatePct = getVal("effectiveSpendingRatePct");
  const operatingBudget = getVal("operatingBudget");
  const budgetDependencePct = getVal("budgetDependencePct");
  const priorYearSpending = getVal("priorYearSpending");
  const smoothingWeightPct = getVal("smoothingWeightPct");
  const policyTargetSpendingPct = getVal("policyTargetSpendingPct");
  const spendingFloorPct = getVal("spendingFloorPct");
  const spendingCeilingPct = getVal("spendingCeilingPct");
  const nominalReturnPct = getVal("nominalReturnPct");
  const cpiInflationPct = getVal("cpiInflationPct");
  const adminFeePct = getVal("adminFeePct");
  const requiredNominalHurdlePct = getVal("requiredNominalHurdlePct");
  const realReturnPct = getVal("realReturnPct");
  const netRealCorpusGrowthPct = getVal("netRealCorpusGrowthPct");
  const liquidAssets = getVal("liquidAssets");
  const illiquidAssets = getVal("illiquidAssets");
  const illiquidAllocationPct = getVal("illiquidAllocationPct");
  const unfundedCommitments = getVal("unfundedCommitments");
  const unfundedToLiquidPct = getVal("unfundedToLiquidPct");
  const annualCapitalCalls = getVal("annualCapitalCalls");
  const annualPrivateDistributions = getVal("annualPrivateDistributions");
  const netPrivateCashFlow = getVal("netPrivateCashFlow");
  const liquidCoverageX = getVal("liquidCoverageX");

  const primarySheet =
    getRef("endingNav")?.sheet ??
    getRef("annualSpending")?.sheet ??
    getRef("effectiveSpendingRatePct")?.sheet ??
    assetClasses[0]?.refs?.marketValue?.sheet ??
    "Endowment_SWF";

  // ── 1. ENDOWMENT NAV ROLL-FORWARD & SPENDING DISTRIBUTION PROOFS ──
  if (endingNav !== undefined && endingNav <= 0) {
    addCheck({
      id: "SWF-NAV-NONPOS",
      kind: "SWF_NAV_SPENDING",
      sheetName: getRef("endingNav")?.sheet ?? primarySheet,
      category: "Endowment NAV & Spending",
      title: "Ending Endowment / SWF NAV Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: endingNav,
      variance: endingNav,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Ending NAV (${formatSwfMoney(endingNav, currency)}) is <= 0.`,
      refs: collectRefs("endingNav"),
    });
  }
  if (beginningNav !== undefined && beginningNav <= 0) {
    addCheck({
      id: "SWF-BEG-NAV-NONPOS",
      kind: "SWF_NAV_SPENDING",
      sheetName: getRef("beginningNav")?.sheet ?? primarySheet,
      category: "Endowment NAV & Spending",
      title: "Beginning Endowment / SWF NAV Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: beginningNav,
      variance: beginningNav,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Beginning NAV (${formatSwfMoney(beginningNav, currency)}) is <= 0.`,
      refs: collectRefs("beginningNav"),
    });
  }
  if (annualSpending !== undefined && annualSpending < 0) {
    addCheck({
      id: "SWF-SPEND-NEG",
      kind: "SWF_NAV_SPENDING",
      sheetName: getRef("annualSpending")?.sheet ?? primarySheet,
      category: "Endowment NAV & Spending",
      title: "Annual Spending Distribution Cannot Be Negative",
      expectedValue: 0,
      actualValue: annualSpending,
      variance: annualSpending,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Annual Spending Distribution (${formatSwfMoney(annualSpending, currency)}) is negative.`,
      refs: collectRefs("annualSpending"),
    });
  }

  if (beginningNav !== undefined && beginningNav > 0 && endingNav !== undefined && (netInvestmentReturn !== undefined || annualSpending !== undefined || newGiftsContributions !== undefined)) {
    const spendOut = Math.abs(annualSpending ?? 0);
    const expEndNav = beginningNav + (netInvestmentReturn ?? 0) + (newGiftsContributions ?? 0) - spendOut;
    const variance = endingNav - expEndNav;
    addCheck({
      id: "SWF-NAV-ROLLFORWARD",
      kind: "SWF_NAV_SPENDING",
      sheetName: getRef("endingNav")?.sheet ?? primarySheet,
      category: "Endowment NAV & Spending",
      title: "Endowment / SWF NAV Roll-Forward Proof (Beg NAV + Net Return + Gifts − Spending)",
      expectedValue: expEndNav,
      actualValue: endingNav,
      variance,
      unit: "MONEY",
      currency,
      status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
      detail: `Expected Ending NAV = ${formatSwfMoney(expEndNav, currency)} vs Reported ${formatSwfMoney(endingNav, currency)}.`,
      refs: collectRefs("beginningNav", "netInvestmentReturn", "newGiftsContributions", "annualSpending", "endingNav"),
    });
  }

  const spendingNavBasis = trailingAvgNav ?? beginningNav ?? endingNav;
  let effSpendRatePct = effectiveSpendingRatePct;
  const spendAbs = annualSpending !== undefined ? Math.abs(annualSpending) : undefined;
  if (spendAbs !== undefined && spendingNavBasis !== undefined && spendingNavBasis > 0) {
    const candBases = [trailingAvgNav, beginningNav, endingNav].filter((b): b is number => b !== undefined && b > 0);
    let bestExpRate = (spendAbs / spendingNavBasis) * 100;
    if (effectiveSpendingRatePct !== undefined && candBases.length > 1) {
      for (const b of candBases) {
        const r = (spendAbs / b) * 100;
        if (Math.abs(effectiveSpendingRatePct - r) < Math.abs(effectiveSpendingRatePct - bestExpRate)) {
          bestExpRate = r;
        }
      }
    }
    effSpendRatePct = effSpendRatePct ?? bestExpRate;
    if (effectiveSpendingRatePct !== undefined) {
      const variance = effectiveSpendingRatePct - bestExpRate;
      addCheck({
        id: "SWF-SPEND-RATE-PROOF",
        kind: "SWF_NAV_SPENDING",
        sheetName: getRef("effectiveSpendingRatePct")?.sheet ?? primarySheet,
        category: "Endowment NAV & Spending",
        title: "Effective Spending Rate Proof (Annual Spending / NAV Basis)",
        expectedValue: bestExpRate,
        actualValue: effectiveSpendingRatePct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.15 ? "PASS" : "FAIL",
        detail: `Annual Spending / NAV Basis = ${bestExpRate.toFixed(2)}% vs Reported ${effectiveSpendingRatePct.toFixed(2)}%.`,
        refs: collectRefs("annualSpending", "trailingAvgNav", "beginningNav", "endingNav", "effectiveSpendingRatePct"),
      });
    }
  }

  let effBudgetDepPct = budgetDependencePct;
  if (annualSpending !== undefined && operatingBudget !== undefined && operatingBudget > 0) {
    const expDep = (Math.abs(annualSpending) / operatingBudget) * 100;
    effBudgetDepPct = effBudgetDepPct ?? expDep;
    if (budgetDependencePct !== undefined) {
      const variance = budgetDependencePct - expDep;
      addCheck({
        id: "SWF-BUDGET-DEP-PROOF",
        kind: "SWF_NAV_SPENDING",
        sheetName: getRef("budgetDependencePct")?.sheet ?? primarySheet,
        category: "Endowment NAV & Spending",
        title: "Operating Budget Dependence Proof (Annual Spending / Operating Budget)",
        expectedValue: expDep,
        actualValue: budgetDependencePct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.25 ? "PASS" : "FAIL",
        detail: `Endowment Budget Dependence = ${expDep.toFixed(2)}% vs Reported ${budgetDependencePct.toFixed(2)}%.`,
        refs: collectRefs("annualSpending", "operatingBudget", "budgetDependencePct"),
      });
    }
  }
  if (effBudgetDepPct !== undefined && effBudgetDepPct > 45) {
    addCheck({
      id: "SWF-BUDGET-DEP-WATCH",
      kind: "SWF_NAV_SPENDING",
      sheetName: getRef("budgetDependencePct")?.sheet ?? primarySheet,
      category: "Endowment NAV & Spending",
      title: "Operating Budget Reliance Concentration Watch (<= 45%)",
      expectedValue: 45,
      actualValue: effBudgetDepPct,
      variance: effBudgetDepPct - 45,
      unit: "PCT",
      currency,
      status: "WARNING",
      detail: `WATCH: Operating budget depends on Endowment/SWF draws for ${effBudgetDepPct.toFixed(1)}% (> 45% fiscal sensitivity).`,
      refs: collectRefs("budgetDependencePct", "annualSpending", "operatingBudget"),
    });
  }

  // ── 2. YALE / TOBIN HYBRID SPENDING RULE & BANDED COLLAR PROOFS ──
  if (smoothingWeightPct !== undefined && (smoothingWeightPct < 0 || smoothingWeightPct > 100)) {
    addCheck({
      id: "SWF-SMOOTH-WEIGHT-BOUNDS",
      kind: "SWF_YALE_TOBIN",
      sheetName: getRef("smoothingWeightPct")?.sheet ?? primarySheet,
      category: "Yale / Tobin Hybrid Spending Rule",
      title: "Yale / Tobin Smoothing Weight Bounds [0%..100%]",
      expectedValue: smoothingWeightPct < 0 ? 0 : 100,
      actualValue: smoothingWeightPct,
      variance: smoothingWeightPct - (smoothingWeightPct < 0 ? 0 : 100),
      unit: "PCT",
      currency,
      status: "FAIL",
      detail: `Smoothing Weight (${smoothingWeightPct.toFixed(1)}%) must lie in [0%, 100%].`,
      refs: collectRefs("smoothingWeightPct"),
    });
  }
  if (spendingFloorPct !== undefined && spendingCeilingPct !== undefined && spendingFloorPct > spendingCeilingPct) {
    addCheck({
      id: "SWF-COLLAR-INVERTED",
      kind: "SWF_YALE_TOBIN",
      sheetName: getRef("spendingFloorPct")?.sheet ?? primarySheet,
      category: "Yale / Tobin Hybrid Spending Rule",
      title: "Spending Collar Hierarchy (Floor % <= Ceiling %)",
      expectedValue: spendingCeilingPct,
      actualValue: spendingFloorPct,
      variance: spendingFloorPct - spendingCeilingPct,
      unit: "PCT",
      currency,
      status: "FAIL",
      detail: `Inverted Spending Collar: Floor (${spendingFloorPct.toFixed(2)}%) > Ceiling (${spendingCeilingPct.toFixed(2)}%)!`,
      refs: collectRefs("spendingFloorPct", "spendingCeilingPct"),
    });
  }

  const ruleNavBasis = trailingAvgNav ?? beginningNav;
  const priorSpendAbs = priorYearSpending !== undefined ? Math.abs(priorYearSpending) : undefined;
  if (
    spendAbs !== undefined &&
    priorSpendAbs !== undefined &&
    priorSpendAbs > 0 &&
    smoothingWeightPct !== undefined &&
    smoothingWeightPct >= 0 &&
    smoothingWeightPct <= 100 &&
    policyTargetSpendingPct !== undefined &&
    policyTargetSpendingPct > 0 &&
    ruleNavBasis !== undefined &&
    ruleNavBasis > 0
  ) {
    // RT147-18: Do not silently default CPI to 0% when smoothingWeightPct > 0 and inflation is omitted!
    if (smoothingWeightPct > 0 && cpiInflationPct === undefined) {
      warnings.push(
        "Skipped Yale / Tobin Hybrid Spending Formula Proof because CPI / HEPI inflation rate was not detected (avoiding silent 0% CPI assumption).",
      );
    } else {
      const w = smoothingWeightPct / 100;
      const infl = (cpiInflationPct ?? 0) / 100;
      const rawHybrid = w * priorSpendAbs * (1 + infl) + (1 - w) * (policyTargetSpendingPct / 100) * ruleNavBasis;
      const floorAmt = spendingFloorPct !== undefined ? (spendingFloorPct / 100) * ruleNavBasis : undefined;
      const ceilAmt = spendingCeilingPct !== undefined ? (spendingCeilingPct / 100) * ruleNavBasis : undefined;
      const collaredHybrid =
        floorAmt !== undefined && ceilAmt !== undefined && floorAmt <= ceilAmt
          ? Math.min(ceilAmt, Math.max(floorAmt, rawHybrid))
          : floorAmt !== undefined
            ? Math.max(floorAmt, rawHybrid)
            : ceilAmt !== undefined
              ? Math.min(ceilAmt, rawHybrid)
              : rawHybrid;
      const variance = spendAbs - collaredHybrid;
      const ruleTol = Math.max(moneyTol, Math.abs(collaredHybrid) * 0.01);
      addCheck({
        id: "SWF-YALE-TOBIN-PROOF",
        kind: "SWF_YALE_TOBIN",
        sheetName: getRef("annualSpending")?.sheet ?? primarySheet,
        category: "Yale / Tobin Hybrid Spending Rule",
        title: "Yale / Tobin Hybrid Spending Formula Proof (w·Prior·(1+CPI) + (1−w)·Target%·NAV)",
        expectedValue: collaredHybrid,
        actualValue: spendAbs,
        variance,
        unit: "MONEY",
        currency,
        status: Math.abs(variance) <= ruleTol ? "PASS" : "FAIL",
        detail: `Yale/Tobin Rule (${smoothingWeightPct.toFixed(0)}% smooth, ${(infl * 100).toFixed(2)}% CPI, ${policyTargetSpendingPct.toFixed(2)}% target) = ${formatSwfMoney(collaredHybrid, currency)} vs Reported ${formatSwfMoney(spendAbs, currency)}.`,
        refs: collectRefs(
          "priorYearSpending",
          "smoothingWeightPct",
          "cpiInflationPct",
          "policyTargetSpendingPct",
          "spendingFloorPct",
          "spendingCeilingPct",
          "trailingAvgNav",
          "beginningNav",
          "annualSpending",
        ),
      });
    }
  }

  if (effSpendRatePct !== undefined) {
    const isFail = effSpendRatePct > 7.5 || effSpendRatePct < 0;
    const isWarn = !isFail && effSpendRatePct > maxSpendingRatePct;
    const effCap = effSpendRatePct > 7.5 ? Math.min(maxSpendingRatePct, 7.5) : effSpendRatePct < 0 ? 0 : maxSpendingRatePct;
    addCheck({
      id: "SWF-SPEND-RATE-GATE",
      kind: "SWF_YALE_TOBIN",
      sheetName: getRef("effectiveSpendingRatePct")?.sheet ?? getRef("annualSpending")?.sheet ?? primarySheet,
      category: "Yale / Tobin Hybrid Spending Rule",
      title: `Corpus Preservation Spending Cap (<= ${maxSpendingRatePct.toFixed(2)}%, non-overridable FAIL > 7.50%)`,
      expectedValue: effCap,
      actualValue: effSpendRatePct,
      variance: effSpendRatePct - effCap,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `CORPUS EROSION BREACH: Effective Spending Rate (${effSpendRatePct.toFixed(2)}%) exceeds 7.50% intergenerational ceiling!`
        : isWarn
          ? `WATCH: Effective Spending Rate (${effSpendRatePct.toFixed(2)}%) exceeds ${maxSpendingRatePct.toFixed(2)}% policy cap.`
          : `PASS: Effective Spending Rate (${effSpendRatePct.toFixed(2)}%) stays within sustainable <= ${maxSpendingRatePct.toFixed(2)}% band.`,
      refs: collectRefs("effectiveSpendingRatePct", "annualSpending"),
    });

    if (spendingFloorPct !== undefined && spendingCeilingPct !== undefined && spendingFloorPct <= spendingCeilingPct) {
      const inCollar = effSpendRatePct >= spendingFloorPct - 0.05 && effSpendRatePct <= spendingCeilingPct + 0.05;
      addCheck({
        id: "SWF-COLLAR-COMPLIANCE",
        kind: "SWF_YALE_TOBIN",
        sheetName: getRef("effectiveSpendingRatePct")?.sheet ?? primarySheet,
        category: "Yale / Tobin Hybrid Spending Rule",
        title: `Spending Policy Collar Compliance [${spendingFloorPct.toFixed(2)}%..${spendingCeilingPct.toFixed(2)}%]`,
        expectedValue: effSpendRatePct < spendingFloorPct ? spendingFloorPct : spendingCeilingPct,
        actualValue: effSpendRatePct,
        variance: effSpendRatePct < spendingFloorPct ? effSpendRatePct - spendingFloorPct : effSpendRatePct - spendingCeilingPct,
        unit: "PCT",
        currency,
        status: inCollar ? "PASS" : "FAIL",
        detail: inCollar
          ? `PASS: Effective Spending Rate (${effSpendRatePct.toFixed(2)}%) is inside policy collar [${spendingFloorPct.toFixed(2)}%, ${spendingCeilingPct.toFixed(2)}%].`
          : `COLLAR BREACH: Effective Spending Rate (${effSpendRatePct.toFixed(2)}%) breached policy collar [${spendingFloorPct.toFixed(2)}%, ${spendingCeilingPct.toFixed(2)}%]!`,
        refs: collectRefs("effectiveSpendingRatePct", "spendingFloorPct", "spendingCeilingPct"),
      });
    }
  }

  // ── 3. REAL PURCHASING POWER PRESERVATION & INTERGENERATIONAL EQUITY ──
  // RT147-18: Flag negative management / admin fee explicitly instead of silently clamping!
  if (adminFeePct !== undefined && adminFeePct < 0) {
    addCheck({
      id: "SWF-ADMIN-FEE-NEG",
      kind: "SWF_REAL_POWER",
      sheetName: getRef("adminFeePct")?.sheet ?? primarySheet,
      category: "Real Purchasing Power & Intergenerational Equity",
      title: "Admin & Management Fee Rate Cannot Be Negative",
      expectedValue: 0,
      actualValue: adminFeePct,
      variance: adminFeePct,
      unit: "PCT",
      currency,
      status: "FAIL",
      detail: `Admin / Management Fee Rate (${adminFeePct.toFixed(2)}%) is negative.`,
      refs: collectRefs("adminFeePct"),
    });
  }
  if (effSpendRatePct !== undefined && cpiInflationPct !== undefined) {
    const feeUsed = Math.max(0, adminFeePct ?? 0);
    const expHurdleAdd = effSpendRatePct + cpiInflationPct + feeUsed;
    const expHurdleFisher = ((1 + effSpendRatePct / 100) * (1 + cpiInflationPct / 100) * (1 + feeUsed / 100) - 1) * 100;
    const expHurdle =
      requiredNominalHurdlePct !== undefined &&
      Number.isFinite(expHurdleFisher) &&
      Math.abs(requiredNominalHurdlePct - expHurdleFisher) < Math.abs(requiredNominalHurdlePct - expHurdleAdd)
        ? expHurdleFisher
        : expHurdleAdd;
    if (requiredNominalHurdlePct !== undefined) {
      const variance = requiredNominalHurdlePct - expHurdle;
      addCheck({
        id: "SWF-HURDLE-PROOF",
        kind: "SWF_REAL_POWER",
        sheetName: getRef("requiredNominalHurdlePct")?.sheet ?? primarySheet,
        category: "Real Purchasing Power & Intergenerational Equity",
        title: "Required Nominal Return Hurdle Proof (Spending % + CPI Inflation % + Admin Fee %)",
        expectedValue: expHurdle,
        actualValue: requiredNominalHurdlePct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.15 ? "PASS" : "FAIL",
        detail: `Required Nominal Hurdle = ${expHurdle.toFixed(2)}% vs Reported ${requiredNominalHurdlePct.toFixed(2)}%.`,
        refs: collectRefs("effectiveSpendingRatePct", "cpiInflationPct", "adminFeePct", "requiredNominalHurdlePct"),
      });
    }
  }

  let effRealRetPct = realReturnPct;
  if (nominalReturnPct !== undefined && cpiInflationPct !== undefined) {
    const expRealSimple = nominalReturnPct - cpiInflationPct;
    const expRealFisher =
      cpiInflationPct > -100 ? ((1 + nominalReturnPct / 100) / (1 + cpiInflationPct / 100) - 1) * 100 : undefined;
    const bestReal =
      realReturnPct !== undefined &&
      expRealFisher !== undefined &&
      Number.isFinite(expRealFisher) &&
      Math.abs(realReturnPct - expRealFisher) < Math.abs(realReturnPct - expRealSimple)
        ? expRealFisher
        : expRealSimple;
    effRealRetPct = effRealRetPct ?? bestReal;
    if (realReturnPct !== undefined) {
      const variance = realReturnPct - bestReal;
      addCheck({
        id: "SWF-REAL-RETURN-PROOF",
        kind: "SWF_REAL_POWER",
        sheetName: getRef("realReturnPct")?.sheet ?? primarySheet,
        category: "Real Purchasing Power & Intergenerational Equity",
        title: "Inflation-Adjusted Real Return Proof (Nominal Return vs CPI Inflation)",
        expectedValue: bestReal,
        actualValue: realReturnPct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.15 ? "PASS" : "FAIL",
        detail: `Implied Real Return = ${bestReal.toFixed(2)}% vs Reported ${realReturnPct.toFixed(2)}%.`,
        refs: collectRefs("nominalReturnPct", "cpiInflationPct", "realReturnPct"),
      });
    }
  }

  let effNetRealGrowthPct = netRealCorpusGrowthPct;
  if (effRealRetPct !== undefined && effSpendRatePct !== undefined) {
    const expNetReal = effRealRetPct - effSpendRatePct - Math.max(0, adminFeePct ?? 0);
    const expNetRealNoFee = effRealRetPct - effSpendRatePct;
    const bestNetReal =
      netRealCorpusGrowthPct !== undefined && Math.abs(netRealCorpusGrowthPct - expNetRealNoFee) < Math.abs(netRealCorpusGrowthPct - expNetReal)
        ? expNetRealNoFee
        : expNetReal;
    effNetRealGrowthPct = effNetRealGrowthPct ?? bestNetReal;
    if (netRealCorpusGrowthPct !== undefined) {
      const variance = netRealCorpusGrowthPct - bestNetReal;
      addCheck({
        id: "SWF-NET-REAL-GROWTH-PROOF",
        kind: "SWF_REAL_POWER",
        sheetName: getRef("netRealCorpusGrowthPct")?.sheet ?? primarySheet,
        category: "Real Purchasing Power & Intergenerational Equity",
        title: "Net Real Corpus Growth Proof (Real Return % − Effective Spending %)",
        expectedValue: bestNetReal,
        actualValue: netRealCorpusGrowthPct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.2 ? "PASS" : "FAIL",
        detail: `Expected Net Real Corpus Growth = ${bestNetReal.toFixed(2)}% vs Reported ${netRealCorpusGrowthPct.toFixed(2)}%.`,
        refs: collectRefs("realReturnPct", "effectiveSpendingRatePct", "adminFeePct", "netRealCorpusGrowthPct"),
      });
    }
  }
  if (effNetRealGrowthPct !== undefined) {
    const isFail = effNetRealGrowthPct < -2.5;
    const isWarn = !isFail && effNetRealGrowthPct < 0;
    addCheck({
      id: "SWF-INTERGEN-EQUITY-GATE",
      kind: "SWF_REAL_POWER",
      sheetName: getRef("netRealCorpusGrowthPct")?.sheet ?? getRef("realReturnPct")?.sheet ?? primarySheet,
      category: "Real Purchasing Power & Intergenerational Equity",
      title: "Intergenerational Purchasing Power Preservation Gate (>= 0.00%, FAIL < -2.50%)",
      expectedValue: isFail ? -2.5 : 0,
      actualValue: effNetRealGrowthPct,
      variance: effNetRealGrowthPct - (isFail ? -2.5 : 0),
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `PURCHASING POWER EROSION: Net Real Corpus Growth (${effNetRealGrowthPct.toFixed(2)}%) < -2.50% — real endowment value is shrinking!`
        : isWarn
          ? `WATCH: Net Real Corpus Growth (${effNetRealGrowthPct.toFixed(2)}%) is negative — real purchasing power declined this period.`
          : effNetRealGrowthPct === 0
            ? `PASS: Break-even Net Real Corpus Growth (0.00%) maintains real purchasing power.`
            : `PASS: Positive Net Real Corpus Growth (+${effNetRealGrowthPct.toFixed(2)}%) preserves intergenerational equity.`,
      refs: collectRefs("netRealCorpusGrowthPct", "realReturnPct", "effectiveSpendingRatePct"),
    });
  }

  // ── 4. TOTAL PORTFOLIO ILLIQUIDITY BUDGET & PRIVATE MARKETS PACING ──
  if (liquidAssets !== undefined && liquidAssets < 0) {
    addCheck({
      id: "SWF-LIQ-NEG",
      kind: "SWF_ILLIQUIDITY_PACING",
      sheetName: getRef("liquidAssets")?.sheet ?? primarySheet,
      category: "Illiquidity Budget & Private Pacing",
      title: "Liquid Assets Cannot Be Negative",
      expectedValue: 0,
      actualValue: liquidAssets,
      variance: liquidAssets,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Liquid Assets (${formatSwfMoney(liquidAssets, currency)}) is negative.`,
      refs: collectRefs("liquidAssets"),
    });
  }
  if (illiquidAssets !== undefined && illiquidAssets < 0) {
    addCheck({
      id: "SWF-ILLIQ-NEG",
      kind: "SWF_ILLIQUIDITY_PACING",
      sheetName: getRef("illiquidAssets")?.sheet ?? primarySheet,
      category: "Illiquidity Budget & Private Pacing",
      title: "Illiquid / Private Assets Cannot Be Negative",
      expectedValue: 0,
      actualValue: illiquidAssets,
      variance: illiquidAssets,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Illiquid Assets (${formatSwfMoney(illiquidAssets, currency)}) is negative.`,
      refs: collectRefs("illiquidAssets"),
    });
  }
  if (unfundedCommitments !== undefined && unfundedCommitments < 0) {
    addCheck({
      id: "SWF-UNFUNDED-NEG",
      kind: "SWF_ILLIQUIDITY_PACING",
      sheetName: getRef("unfundedCommitments")?.sheet ?? primarySheet,
      category: "Illiquidity Budget & Private Pacing",
      title: "Unfunded Private Commitments Cannot Be Negative",
      expectedValue: 0,
      actualValue: unfundedCommitments,
      variance: unfundedCommitments,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Unfunded Commitments (${formatSwfMoney(unfundedCommitments, currency)}) is negative.`,
      refs: collectRefs("unfundedCommitments"),
    });
  }

  if (liquidAssets !== undefined && illiquidAssets !== undefined && endingNav !== undefined) {
    const expNav = liquidAssets + illiquidAssets;
    const variance = endingNav - expNav;
    addCheck({
      id: "SWF-LIQ-ILLIQ-BRIDGE",
      kind: "SWF_ILLIQUIDITY_PACING",
      sheetName: getRef("endingNav")?.sheet ?? primarySheet,
      category: "Illiquidity Budget & Private Pacing",
      title: "Portfolio Liquidity Split Proof (Liquid Assets + Illiquid Assets = Ending NAV)",
      expectedValue: expNav,
      actualValue: endingNav,
      variance,
      unit: "MONEY",
      currency,
      status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
      detail: `Liquid (${formatSwfMoney(liquidAssets, currency)}) + Illiquid (${formatSwfMoney(illiquidAssets, currency)}) = ${formatSwfMoney(expNav, currency)} vs Ending NAV ${formatSwfMoney(endingNav, currency)}.`,
      refs: collectRefs("liquidAssets", "illiquidAssets", "endingNav"),
    });
  }

  let effIlliqPct = illiquidAllocationPct;
  if (illiquidAssets !== undefined && endingNav !== undefined && endingNav > 0) {
    const expIlliq = (illiquidAssets / endingNav) * 100;
    effIlliqPct = effIlliqPct ?? expIlliq;
    if (illiquidAllocationPct !== undefined) {
      const variance = illiquidAllocationPct - expIlliq;
      addCheck({
        id: "SWF-ILLIQ-ALLOC-PROOF",
        kind: "SWF_ILLIQUIDITY_PACING",
        sheetName: getRef("illiquidAllocationPct")?.sheet ?? primarySheet,
        category: "Illiquidity Budget & Private Pacing",
        title: "Illiquid Allocation Proof (Illiquid Assets / Ending NAV)",
        expectedValue: expIlliq,
        actualValue: illiquidAllocationPct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.25 ? "PASS" : "FAIL",
        detail: `Illiquid / Ending NAV = ${expIlliq.toFixed(2)}% vs Reported ${illiquidAllocationPct.toFixed(2)}%.`,
        refs: collectRefs("illiquidAssets", "endingNav", "illiquidAllocationPct"),
      });
    }
  }
  if (effIlliqPct !== undefined) {
    const isFail = effIlliqPct > 75 || effIlliqPct < 0;
    const isWarn = !isFail && effIlliqPct > maxIlliquidPct;
    const effCap = effIlliqPct > 75 ? Math.min(maxIlliquidPct, 75) : effIlliqPct < 0 ? 0 : maxIlliquidPct;
    addCheck({
      id: "SWF-ILLIQ-BUDGET-GATE",
      kind: "SWF_ILLIQUIDITY_PACING",
      sheetName: getRef("illiquidAllocationPct")?.sheet ?? getRef("illiquidAssets")?.sheet ?? primarySheet,
      category: "Illiquidity Budget & Private Pacing",
      title: `Total Portfolio Illiquidity Budget Gate (<= ${maxIlliquidPct.toFixed(0)}%, non-overridable FAIL > 75%)`,
      expectedValue: effCap,
      actualValue: effIlliqPct,
      variance: effIlliqPct - effCap,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `ILLIQUIDITY TRAP BREACH: Illiquid Allocation (${effIlliqPct.toFixed(2)}%) exceeds 75% ceiling — severe secondary fire-sale risk!`
        : isWarn
          ? `WATCH: Illiquid Allocation (${effIlliqPct.toFixed(2)}%) exceeds ${maxIlliquidPct.toFixed(0)}% illiquidity budget.`
          : `PASS: Illiquid Allocation (${effIlliqPct.toFixed(2)}%) stays within <= ${maxIlliquidPct.toFixed(0)}% budget.`,
      refs: collectRefs("illiquidAllocationPct", "illiquidAssets", "endingNav"),
    });
  }

  let effUnfToLiqPct = unfundedToLiquidPct;
  if (unfundedCommitments !== undefined && liquidAssets !== undefined && liquidAssets > 0) {
    const expOverhang = (unfundedCommitments / liquidAssets) * 100;
    effUnfToLiqPct = effUnfToLiqPct ?? expOverhang;
    if (unfundedToLiquidPct !== undefined) {
      const variance = unfundedToLiquidPct - expOverhang;
      addCheck({
        id: "SWF-UNFUNDED-LIQ-PROOF",
        kind: "SWF_ILLIQUIDITY_PACING",
        sheetName: getRef("unfundedToLiquidPct")?.sheet ?? primarySheet,
        category: "Illiquidity Budget & Private Pacing",
        title: "Unfunded Overhang Proof (Unfunded Commitments / Liquid Assets)",
        expectedValue: expOverhang,
        actualValue: unfundedToLiquidPct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.3 ? "PASS" : "FAIL",
        detail: `Unfunded / Liquid Assets = ${expOverhang.toFixed(2)}% vs Reported ${unfundedToLiquidPct.toFixed(2)}%.`,
        refs: collectRefs("unfundedCommitments", "liquidAssets", "unfundedToLiquidPct"),
      });
    }
  }
  if (effUnfToLiqPct !== undefined) {
    const isFail = effUnfToLiqPct > 85 || effUnfToLiqPct < 0;
    const isWarn = !isFail && effUnfToLiqPct > maxUnfundedToLiquidPct;
    const effCap = effUnfToLiqPct > 85 ? Math.min(maxUnfundedToLiquidPct, 85) : effUnfToLiqPct < 0 ? 0 : maxUnfundedToLiquidPct;
    addCheck({
      id: "SWF-UNFUNDED-LIQ-GATE",
      kind: "SWF_ILLIQUIDITY_PACING",
      sheetName: getRef("unfundedToLiquidPct")?.sheet ?? getRef("unfundedCommitments")?.sheet ?? primarySheet,
      category: "Illiquidity Budget & Private Pacing",
      title: `Unfunded Commitments / Liquid Assets Overhang Gate (<= ${maxUnfundedToLiquidPct.toFixed(0)}%, non-overridable FAIL > 85%)`,
      expectedValue: effCap,
      actualValue: effUnfToLiqPct,
      variance: effUnfToLiqPct - effCap,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `CAPITAL-CALL OVERHANG BREACH: Unfunded Commitments (${effUnfToLiqPct.toFixed(2)}% of Liquid Assets) exceed 85% crisis threshold!`
        : isWarn
          ? `WATCH: Unfunded Overhang (${effUnfToLiqPct.toFixed(2)}%) exceeds ${maxUnfundedToLiquidPct.toFixed(0)}% policy limit.`
          : `PASS: Unfunded Overhang (${effUnfToLiqPct.toFixed(2)}%) is comfortably backed by liquid assets.`,
      refs: collectRefs("unfundedToLiquidPct", "unfundedCommitments", "liquidAssets"),
    });
  }

  let effNetPrivCf = netPrivateCashFlow;
  if (annualPrivateDistributions !== undefined && annualCapitalCalls !== undefined) {
    const expNetPriv = annualPrivateDistributions - Math.abs(annualCapitalCalls);
    effNetPrivCf = effNetPrivCf ?? expNetPriv;
    if (netPrivateCashFlow !== undefined) {
      const variance = netPrivateCashFlow - expNetPriv;
      addCheck({
        id: "SWF-PRIV-CF-PROOF",
        kind: "SWF_ILLIQUIDITY_PACING",
        sheetName: getRef("netPrivateCashFlow")?.sheet ?? primarySheet,
        category: "Illiquidity Budget & Private Pacing",
        title: "Private Markets Net Cash Flow Proof (Private Distributions − Capital Calls)",
        expectedValue: expNetPriv,
        actualValue: netPrivateCashFlow,
        variance,
        unit: "MONEY",
        currency,
        status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
        detail: `Distributions (${formatSwfMoney(annualPrivateDistributions, currency)}) − Calls (${formatSwfMoney(Math.abs(annualCapitalCalls), currency)}) = ${formatSwfMoney(expNetPriv, currency)} vs Reported ${formatSwfMoney(netPrivateCashFlow, currency)}.`,
        refs: collectRefs("annualPrivateDistributions", "annualCapitalCalls", "netPrivateCashFlow"),
      });
    }
  }

  let effLiqCovX = liquidCoverageX;
  const annualOutflow = (annualSpending !== undefined ? Math.abs(annualSpending) : 0) + (annualCapitalCalls !== undefined ? Math.abs(annualCapitalCalls) : 0);
  if (liquidAssets !== undefined && liquidAssets >= 0 && annualOutflow > 0) {
    if (unfundedCommitments !== undefined && unfundedCommitments > 0 && annualCapitalCalls === undefined) {
      warnings.push(
        "Liquid Buffer Coverage denominator excludes expected annual capital calls because Annual Capital Calls were not reported despite positive Unfunded Commitments.",
      );
    }
    const expCov = liquidAssets / annualOutflow;
    effLiqCovX = effLiqCovX ?? expCov;
    if (liquidCoverageX !== undefined) {
      const variance = liquidCoverageX - expCov;
      addCheck({
        id: "SWF-LIQ-COV-PROOF",
        kind: "SWF_ILLIQUIDITY_PACING",
        sheetName: getRef("liquidCoverageX")?.sheet ?? primarySheet,
        category: "Illiquidity Budget & Private Pacing",
        title: "Liquid Buffer Coverage Proof (Liquid Assets / (Annual Spending + Capital Calls))",
        expectedValue: expCov,
        actualValue: liquidCoverageX,
        variance,
        unit: "X",
        currency,
        status: Math.abs(variance) <= 0.1 ? "PASS" : "FAIL",
        detail: `Liquid Assets / Annual Cash Outflows = ${expCov.toFixed(2)}x vs Reported ${liquidCoverageX.toFixed(2)}x.`,
        refs: collectRefs("liquidAssets", "annualSpending", "annualCapitalCalls", "liquidCoverageX"),
      });
    }
  }
  if (effLiqCovX !== undefined) {
    const isFail = effLiqCovX < 1.5;
    const isWarn = !isFail && effLiqCovX < minLiquidCoverageX;
    const effFloor = isFail ? Math.max(minLiquidCoverageX, 1.5) : minLiquidCoverageX;
    addCheck({
      id: "SWF-LIQ-COV-GATE",
      kind: "SWF_ILLIQUIDITY_PACING",
      sheetName: getRef("liquidCoverageX")?.sheet ?? getRef("liquidAssets")?.sheet ?? primarySheet,
      category: "Illiquidity Budget & Private Pacing",
      title: `Liquid Buffer Coverage Gate (>= ${minLiquidCoverageX.toFixed(1)}x, non-overridable FAIL < 1.5x)`,
      expectedValue: effFloor,
      actualValue: effLiqCovX,
      variance: effLiqCovX - effFloor,
      unit: "X",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `LIQUIDITY COVERAGE BREACH: Liquid Assets cover only ${effLiqCovX.toFixed(2)}x annual spending + calls (< 1.5x floor)!`
        : isWarn
          ? `WATCH: Liquid Buffer Coverage (${effLiqCovX.toFixed(2)}x) is below ${minLiquidCoverageX.toFixed(1)}x policy reserve.`
          : `PASS: Liquid Buffer covers ${effLiqCovX.toFixed(2)}x annual spending + capital calls (>= ${minLiquidCoverageX.toFixed(1)}x).`,
      refs: collectRefs("liquidCoverageX", "liquidAssets", "annualSpending", "annualCapitalCalls"),
    });
  }

  // ── 5. ASSET CLASS & LIQUIDITY TIER ALLOCATION SCHEDULE ──
  let bookTotalMv: number | undefined;
  let bookTotalActualWeightPct: number | undefined;
  let bookTotalUnfunded: number | undefined;

  if (assetClasses.length > 0) {
    const seen = new Set<string>();
    const dupes: string[] = [];
    const dupeRefs: SwfCellRef[] = [];
    const tableIds = new Set<number>();
    const primaryTableIdx = assetClasses[0]?.tableIdx ?? 0;
    let sumMv = 0;
    let sumAw = 0;
    let sumUnf = 0;
    let hasMv = false;
    let hasAw = false;
    let hasUnf = false;

    for (let i = 0; i < assetClasses.length; i++) {
      const row = assetClasses[i]!;
      const rSheet = row.refs?.marketValue?.sheet ?? row.refs?.actualWeightPct?.sheet ?? primarySheet;
      const tIdx = row.tableIdx ?? 0;
      tableIds.add(tIdx);
      const key = `${rSheet.toLowerCase()}#${tIdx}:${row.assetClass.toLowerCase().replace(/\s+/g, " ")}`;
      if (seen.has(key)) {
        dupes.push(row.assetClass);
        const rr = row.refs?.marketValue ?? row.refs?.actualWeightPct;
        if (rr) dupeRefs.push(rr);
      }
      seen.add(key);

      if (row.marketValue !== undefined && row.marketValue < 0) {
        addCheck({
          id: `SWF-ALLOC-NEG-MV-${i + 1}`,
          kind: "SWF_ALLOC_BOOK",
          sheetName: rSheet,
          category: "Asset Class & Liquidity Schedule",
          title: `Asset Class "${row.assetClass}" Market Value Cannot Be Negative`,
          expectedValue: 0,
          actualValue: row.marketValue,
          variance: row.marketValue,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `"${row.assetClass}" Market Value (${formatSwfMoney(row.marketValue, currency)}) is negative.`,
          refs: row.refs?.marketValue ? [row.refs.marketValue] : [],
        });
      }
      if (row.unfundedCommitments !== undefined && row.unfundedCommitments < 0) {
        addCheck({
          id: `SWF-ALLOC-NEG-UNF-${i + 1}`,
          kind: "SWF_ALLOC_BOOK",
          sheetName: rSheet,
          category: "Asset Class & Liquidity Schedule",
          title: `Asset Class "${row.assetClass}" Unfunded Commitments Cannot Be Negative`,
          expectedValue: 0,
          actualValue: row.unfundedCommitments,
          variance: row.unfundedCommitments,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `"${row.assetClass}" Unfunded Commitments (${formatSwfMoney(row.unfundedCommitments, currency)}) is negative.`,
          refs: row.refs?.unfundedCommitments ? [row.refs.unfundedCommitments] : [],
        });
      }
      // RT147-19: Reject negative policy/actual weights on non-overlay/non-leverage sleeves!
      const isOverlaySleeve = /\b(?:overlay|short|hedge|leverage|borrow|cash[\s-]*offset|financing)\b/i.test(row.assetClass);
      if (!isOverlaySleeve && row.actualWeightPct !== undefined && row.actualWeightPct < 0) {
        addCheck({
          id: `SWF-ALLOC-NEG-WT-${i + 1}`,
          kind: "SWF_ALLOC_BOOK",
          sheetName: rSheet,
          category: "Asset Class & Liquidity Schedule",
          title: `Asset Class "${row.assetClass}" Actual Weight Cannot Be Negative`,
          expectedValue: 0,
          actualValue: row.actualWeightPct,
          variance: row.actualWeightPct,
          unit: "PCT",
          currency,
          status: "FAIL",
          detail: `"${row.assetClass}" Actual Weight (${row.actualWeightPct.toFixed(2)}%) is negative.`,
          refs: row.refs?.actualWeightPct ? [row.refs.actualWeightPct] : [],
        });
      }
      if (!isOverlaySleeve && row.targetWeightPct !== undefined && row.targetWeightPct < 0) {
        addCheck({
          id: `SWF-ALLOC-NEG-TGT-WT-${i + 1}`,
          kind: "SWF_ALLOC_BOOK",
          sheetName: rSheet,
          category: "Asset Class & Liquidity Schedule",
          title: `Asset Class "${row.assetClass}" Target Weight Cannot Be Negative`,
          expectedValue: 0,
          actualValue: row.targetWeightPct,
          variance: row.targetWeightPct,
          unit: "PCT",
          currency,
          status: "FAIL",
          detail: `"${row.assetClass}" Target Weight (${row.targetWeightPct.toFixed(2)}%) is negative.`,
          refs: row.refs?.targetWeightPct ? [row.refs.targetWeightPct] : [],
        });
      }
      if (row.targetWeightPct !== undefined && row.actualWeightPct !== undefined && Math.abs(row.actualWeightPct - row.targetWeightPct) > 10.0) {
        addCheck({
          id: `SWF-ALLOC-DRIFT-${i + 1}`,
          kind: "SWF_ALLOC_BOOK",
          sheetName: rSheet,
          category: "Asset Class & Liquidity Schedule",
          title: `Policy Allocation Drift Watch — "${row.assetClass}" (> 10% from Target)`,
          expectedValue: row.targetWeightPct,
          actualValue: row.actualWeightPct,
          variance: row.actualWeightPct - row.targetWeightPct,
          unit: "PCT",
          currency,
          status: "WARNING",
          detail: `"${row.assetClass}" Actual Weight (${row.actualWeightPct.toFixed(1)}%) drifted > 10% from Policy Target (${row.targetWeightPct.toFixed(1)}%).`,
          refs: [row.refs?.actualWeightPct, row.refs?.targetWeightPct].filter((r): r is SwfCellRef => r !== undefined),
        });
      }

      if (tIdx === primaryTableIdx) {
        if (row.marketValue !== undefined) { sumMv += row.marketValue; hasMv = true; }
        if (row.actualWeightPct !== undefined) { sumAw += row.actualWeightPct; hasAw = true; }
        if (row.unfundedCommitments !== undefined) { sumUnf += row.unfundedCommitments; hasUnf = true; }
      }
    }

    if (tableIds.size > 1) {
      warnings.push(`Detected ${tableIds.size} separate asset-class schedules; headline totals reflect the primary schedule only to avoid double-counting.`);
    }
    if (dupes.length > 0) {
      addCheck({
        id: "SWF-ALLOC-DUPES",
        kind: "SWF_ALLOC_BOOK",
        sheetName: dupeRefs[0]?.sheet ?? primarySheet,
        category: "Asset Class & Liquidity Schedule",
        title: "Duplicate Asset Class Names Detected",
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Duplicate asset-class entries (${dupes.join(", ")}) risk double-counting endowment NAV & illiquidity.`,
        refs: dupeRefs,
      });
    }

    if (hasMv) bookTotalMv = sumMv;
    if (hasAw) bookTotalActualWeightPct = sumAw;
    if (hasUnf) bookTotalUnfunded = sumUnf;

    for (let ti = 0; ti < allocFootings.length; ti++) {
      const af = allocFootings[ti]!;
      const slice = assetClasses.slice(af.start, af.end);
      const idSuf = allocFootings.length > 1 ? `-${ti + 1}` : "";
      if (af.marketValue) {
        const sM = slice.reduce((a, r) => a + (r.marketValue ?? 0), 0);
        const variance = sM - af.marketValue.value;
        const mTol = hasExplicitMat ? moneyTol : Math.max(1e-3, Math.max(Math.abs(sM), Math.abs(af.marketValue.value)) * 0.001);
        addCheck({
          id: `SWF-ALLOC-FOOT-MV${idSuf}`,
          kind: "SWF_ALLOC_BOOK",
          sheetName: af.marketValue.ref.sheet,
          category: "Asset Class & Liquidity Schedule",
          title: `Asset Allocation Schedule Market Value Footing${allocFootings.length > 1 ? ` (${af.sheet})` : ""}`,
          expectedValue: sM,
          actualValue: af.marketValue.value,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= mTol ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} asset classes (${formatSwfMoney(sM, currency)}) vs Reported Total (${formatSwfMoney(af.marketValue.value, currency)}).`,
          refs: [af.marketValue.ref],
        });
      }
      if (af.targetWeightPct && slice.some((r) => r.targetWeightPct !== undefined)) {
        const sTw = slice.reduce((a, r) => a + (r.targetWeightPct ?? 0), 0);
        const variance = sTw - af.targetWeightPct.value;
        addCheck({
          id: `SWF-ALLOC-FOOT-TGT-WT${idSuf}`,
          kind: "SWF_ALLOC_BOOK",
          sheetName: af.targetWeightPct.ref.sheet,
          category: "Asset Class & Liquidity Schedule",
          title: `Asset Allocation Policy Target Weight Footing (= 100%)${allocFootings.length > 1 ? ` (${af.sheet})` : ""}`,
          expectedValue: sTw,
          actualValue: af.targetWeightPct.value,
          variance,
          unit: "PCT",
          currency,
          status: Math.abs(variance) <= 0.5 && Math.abs(sTw - 100) <= 1.0 ? "PASS" : "FAIL",
          detail: `Sum of policy target weights (${sTw.toFixed(2)}%) vs Reported Total (${af.targetWeightPct.value.toFixed(2)}%).`,
          refs: [af.targetWeightPct.ref],
        });
      }
      if (af.actualWeightPct) {
        const sW = slice.reduce((a, r) => a + (r.actualWeightPct ?? 0), 0);
        const variance = sW - af.actualWeightPct.value;
        addCheck({
          id: `SWF-ALLOC-FOOT-WT${idSuf}`,
          kind: "SWF_ALLOC_BOOK",
          sheetName: af.actualWeightPct.ref.sheet,
          category: "Asset Class & Liquidity Schedule",
          title: `Asset Allocation Actual Weight Footing (= 100%)${allocFootings.length > 1 ? ` (${af.sheet})` : ""}`,
          expectedValue: sW,
          actualValue: af.actualWeightPct.value,
          variance,
          unit: "PCT",
          currency,
          status: Math.abs(variance) <= 0.5 && Math.abs(sW - 100) <= 1.0 ? "PASS" : "FAIL",
          detail: `Sum of actual weights (${sW.toFixed(2)}%) vs Reported Total (${af.actualWeightPct.value.toFixed(2)}%).`,
          refs: [af.actualWeightPct.ref],
        });
      }
      if (af.unfundedCommitments && slice.some((r) => r.unfundedCommitments !== undefined)) {
        const sU = slice.reduce((a, r) => a + (r.unfundedCommitments ?? 0), 0);
        const variance = sU - af.unfundedCommitments.value;
        const uTol = hasExplicitMat ? moneyTol : Math.max(1e-3, Math.max(Math.abs(sU), Math.abs(af.unfundedCommitments.value)) * 0.001);
        addCheck({
          id: `SWF-ALLOC-FOOT-UNF${idSuf}`,
          kind: "SWF_ALLOC_BOOK",
          sheetName: af.unfundedCommitments.ref.sheet,
          category: "Asset Class & Liquidity Schedule",
          title: `Asset Allocation Unfunded Commitments Footing${allocFootings.length > 1 ? ` (${af.sheet})` : ""}`,
          expectedValue: sU,
          actualValue: af.unfundedCommitments.value,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= uTol ? "PASS" : "FAIL",
          detail: `Sum of unfunded commitments (${formatSwfMoney(sU, currency)}) vs Reported Total (${formatSwfMoney(af.unfundedCommitments.value, currency)}).`,
          refs: [af.unfundedCommitments.ref],
        });
      }
    }

    if (tableIds.size === 1 && hasMv && endingNav !== undefined) {
      const variance = sumMv - endingNav;
      addCheck({
        id: "SWF-ALLOC-TO-NAV",
        kind: "SWF_ALLOC_BOOK",
        sheetName: getRef("endingNav")?.sheet ?? primarySheet,
        category: "Asset Class & Liquidity Schedule",
        title: "Asset Allocation Book Reconciliation to Headline Ending NAV",
        expectedValue: endingNav,
        actualValue: sumMv,
        variance,
        unit: "MONEY",
        currency,
        status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
        detail: `Allocation Schedule Total (${formatSwfMoney(sumMv, currency)}) vs Headline Ending NAV (${formatSwfMoney(endingNav, currency)}).`,
        refs: collectRefs("endingNav"),
      });
    }
    if (tableIds.size === 1 && hasUnf && unfundedCommitments !== undefined) {
      const variance = sumUnf - unfundedCommitments;
      addCheck({
        id: "SWF-ALLOC-TO-UNFUNDED",
        kind: "SWF_ALLOC_BOOK",
        sheetName: getRef("unfundedCommitments")?.sheet ?? primarySheet,
        category: "Asset Class & Liquidity Schedule",
        title: "Asset Allocation Unfunded Reconciliation to Headline Unfunded Commitments",
        expectedValue: unfundedCommitments,
        actualValue: sumUnf,
        variance,
        unit: "MONEY",
        currency,
        status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
        detail: `Schedule Unfunded (${formatSwfMoney(sumUnf, currency)}) vs Headline Unfunded (${formatSwfMoney(unfundedCommitments, currency)}).`,
        refs: collectRefs("unfundedCommitments"),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const totalChecks = checks.length;

  let swfScore = 100;
  if (totalChecks === 0) {
    swfScore = 0;
  } else {
    const failPenalty = failCount * Math.max(12, Math.round(65 / Math.max(totalChecks, 1)));
    const warnPenalty = warningCount * 4;
    swfScore = Math.max(0, Math.min(100, 100 - failPenalty - warnPenalty));
    // RT147-07: Material integrity breaks cap grade at <= 55 (D/F) — never A!
    const hasCritical = checks.some(
      (c) =>
        c.status === "FAIL" &&
        (c.id === "SWF-SPEND-RATE-GATE" ||
          c.id === "SWF-INTERGEN-EQUITY-GATE" ||
          c.id === "SWF-ILLIQ-BUDGET-GATE" ||
          c.id === "SWF-UNFUNDED-LIQ-GATE" ||
          c.id === "SWF-LIQ-COV-GATE" ||
          c.id === "SWF-NAV-NONPOS" ||
          c.id === "SWF-BEG-NAV-NONPOS" ||
          c.id === "SWF-NAV-ROLLFORWARD" ||
          c.id === "SWF-SPEND-NEG" ||
          c.id === "SWF-COLLAR-INVERTED" ||
          c.id === "SWF-LIQ-NEG" ||
          c.id === "SWF-ILLIQ-NEG" ||
          c.id === "SWF-UNFUNDED-NEG" ||
          c.id === "SWF-ADMIN-FEE-NEG" ||
          c.id === "SWF-ALLOC-DUPES" ||
          c.kind === "SWF_EVAL_ERROR"),
    );
    if (hasCritical) swfScore = Math.min(swfScore, 55);
  }

  const swfGrade: EndowmentSpendingMetrics["swfGrade"] =
    swfScore >= 95 ? "A+" : swfScore >= 88 ? "A" : swfScore >= 80 ? "B+" : swfScore >= 70 ? "B" : swfScore >= 58 ? "C" : swfScore >= 45 ? "D" : "F";
  const overallStatus: EndowmentSpendingAuditReport["overallStatus"] =
    totalChecks === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  // RT147-03: Never leak unrelated assetClasses or emit silent empty warnings on INCOMPLETE!
  if (totalChecks === 0) {
    if (warnings.length === 0) {
      warnings.push("Insufficient verifiable SWF / Endowment Spending Policy proofs detected (0 checks evaluated).");
    }
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        currency,
        assetClassCount: 0,
        swfScore: 0,
        swfGrade: "F",
      },
      checks: [],
      assetClasses: [],
      warnings,
    };
  }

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
      beginningNav,
      netInvestmentReturn,
      newGiftsContributions,
      annualSpending,
      endingNav,
      trailingAvgNav,
      effectiveSpendingRatePct: effSpendRatePct,
      operatingBudget,
      budgetDependencePct: effBudgetDepPct,
      priorYearSpending,
      smoothingWeightPct,
      policyTargetSpendingPct,
      spendingFloorPct,
      spendingCeilingPct,
      nominalReturnPct,
      cpiInflationPct,
      adminFeePct,
      requiredNominalHurdlePct,
      realReturnPct: effRealRetPct,
      netRealCorpusGrowthPct: effNetRealGrowthPct,
      liquidAssets,
      illiquidAssets,
      illiquidAllocationPct: effIlliqPct,
      unfundedCommitments,
      unfundedToLiquidPct: effUnfToLiqPct,
      annualCapitalCalls,
      annualPrivateDistributions,
      netPrivateCashFlow: effNetPrivCf,
      liquidCoverageX: effLiqCovX,
      assetClassCount: assetClasses.length,
      bookTotalMv,
      bookTotalActualWeightPct,
      bookTotalUnfunded,
      swfScore,
      swfGrade,
    },
    checks,
    assetClasses,
    warnings,
  };
}

function escMdInline(s: string | undefined): string {
  return String(s ?? "")
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/`/g, "'")
    .replace(/[<>]/g, "")
    .replace(/([[\]|])/g, "\\$1")
    .replace(/\s+/g, " ")
    .trim();
}

function escMdCell(s: string | undefined): string {
  return escMdInline(s);
}

export function renderEndowmentSpendingMarkdown(
  report: EndowmentSpendingAuditReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const fm = (v?: number) => formatSwfMoney(v, m.currency);
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fx = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");

  const lines: string[] = [
    `# Crossfoot Institutional Sovereign Wealth Fund (SWF) & Endowment Spending Policy Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${escMdInline(report.version)} (Enterprise Super-Engine #35 · HISTORIC 1,700 Canonical Functions!)`,
    `- **Source:** \`${escMdInline(report.sourceName)}\` (${report.sourceKind.toUpperCase()})`,
    ...(engagement?.clientName ? [`- **Endowment / SWF:** ${escMdInline(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Fiscal Year / Period:** ${escMdInline(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${escMdInline(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${escMdInline(engagement.reviewer)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.swfScore}/100 (${m.swfGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive Endowment Spending, Real Purchasing Power & Illiquidity Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| Beginning NAV / Ending NAV / Trailing Avg NAV | ${fm(m.beginningNav)} / ${fm(m.endingNav)} / ${fm(m.trailingAvgNav)} |`,
    `| Annual Spending / Effective Spending Rate | ${fm(m.annualSpending)} / ${fp(m.effectiveSpendingRatePct)} |`,
    `| Yale/Tobin Smoothing Weight / Target Rate / Collar | ${fp(m.smoothingWeightPct)} / ${fp(m.policyTargetSpendingPct)} / [${fp(m.spendingFloorPct)}..${fp(m.spendingCeilingPct)}] |`,
    `| Nominal Return / CPI / Real Return / Net Real Growth | ${fp(m.nominalReturnPct)} / ${fp(m.cpiInflationPct)} / ${fp(m.realReturnPct)} / ${fp(m.netRealCorpusGrowthPct)} |`,
    `| Liquid / Illiquid Assets & Illiquid Allocation | ${fm(m.liquidAssets)} / ${fm(m.illiquidAssets)} (${fp(m.illiquidAllocationPct)}) |`,
    `| Unfunded Commitments / Overhang / Liquid Coverage | ${fm(m.unfundedCommitments)} / ${fp(m.unfundedToLiquidPct)} / ${fx(m.liquidCoverageX)} |`,
    "",
  ];

  if (report.assetClasses.length > 0) {
    lines.push("## Asset Class & Liquidity Tier Allocation Schedule", "");
    lines.push("| Asset Class | Liquidity Tier | Market Value | Target Wt (%) | Actual Wt (%) | Unfunded |");
    lines.push("|---|---|---:|---:|---:|---:|");
    for (const r of report.assetClasses) {
      lines.push(
        `| ${escMdCell(r.assetClass)} | ${escMdCell(r.liquidityTier ?? "—")} | ${fm(r.marketValue)} | ${fp(r.targetWeightPct)} | ${fp(r.actualWeightPct)} | ${fm(r.unfundedCommitments)} |`,
      );
    }
    lines.push(
      `| **Total** | — | **${fm(m.bookTotalMv)}** | — | **${fp(m.bookTotalActualWeightPct)}** | **${fm(m.bookTotalUnfunded)}** |`,
      "",
    );
  }

  lines.push("## Deterministic Spending Policy, Real Return & Illiquidity Proofs", "");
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
    "*Automated deterministic tie-out by Crossfoot (100% local, zero-upload). Not investment or fiduciary policy advice.*",
  );
  return lines.join("\n");
}
