/**
 * Crossfoot v15.6.0 — Enterprise Platform Super-Engine #34 (1,690 CANONICAL FUNCTIONS!):
 * Institutional Private Credit & Venture Debt (Venture Term Loan, Warrant Coverage Dilution,
 * End-of-Term [EOT] Exit Fee & Effective Yield, Cash Runway / Months-to-Zero,
 * Minimum Liquidity & ARR Multiple Covenants, Facility Tranche Draw Milestone Schedule)
 *
 * Deterministic, zero-upload verification of Venture Debt Term Sheets, Growth Credit Facilities
 * (SVB / Hercules / TriplePoint / Horizon / Runway Growth underwriting standards), Warrant
 * Dilution Math, Cash Runway & Tranche Draw Milestones:
 *  1. Facility Sizing, Utilization & LTV / ARR Leverage Proofs:
 *     Total Debt Facility Commitment = Drawn Principal + Undrawn Availability;
 *     Utilization (%) = Drawn Principal / Total Commitment × 100;
 *     Loan-to-Enterprise-Value (LTV %) = Drawn Principal / Post-Money EV × 100 (Watch > maxLtvPct [25%], FAIL > 40%);
 *     Debt-to-ARR Multiple (x) = Drawn Principal / ARR (Watch > maxDebtToArrX [1.25x], FAIL > 2.0x);
 *     Debt-to-Last-Equity-Round (%) = Drawn Principal / Last Equity Round Size × 100 (Watch > 35%, FAIL > 60%)
 *  2. Pricing, End-of-Term (EOT) Final Payment Fee & Effective All-In Yield Proofs:
 *     Cash Coupon (%) = Base Rate (SOFR/Prime) + Cash Margin (%) (respecting Base Rate Floor if reported);
 *     End-of-Term (EOT) Exit Fee ($) = Drawn Principal × EOT Fee Rate (%);
 *     Effective All-In Yield / IRR (%) ≈ Cash Coupon + PIK Rate + (Origination/OID % + EOT Fee %) / Tenor (yrs);
 *     Interest-Only (IO) Period <= Total Term & Amortization Period = Total Term − IO Period;
 *     Monthly IO Interest Payment = Drawn Principal × Cash Coupon / 12 & Monthly Amortizing Principal = Drawn / Amort Months
 *  3. Warrant Coverage, Warrant Shares & Fully-Diluted Equity Dilution Proofs:
 *     Warrant Value ($) = Facility Commitment (or Drawn Principal) × Warrant Coverage (%);
 *     Warrant Shares = Warrant Value ($) / Warrant Exercise (Strike) Price;
 *     Fully-Diluted Warrant Dilution (%) = Warrant Shares / Fully Diluted Shares × 100
 *       (Watch > maxWarrantDilutionPct [2.5%], FAIL > 5.0%!)
 *  4. Cash Runway, Net Burn & Venture Debt Financial Covenants:
 *     Cash Runway (Months) = Unrestricted Cash / Monthly Net Burn (Watch < minRunwayMonths [12m], FAIL < 6m!);
 *     Minimum Cash / Liquidity Covenant Headroom = Unrestricted Cash − Min Cash Covenant (FAIL < 0 BREACH!);
 *     Minimum ARR Covenant Headroom = ARR − Min ARR Covenant (FAIL < 0 BREACH!);
 *     Liquidity-to-Debt Coverage (Unrestricted Cash / Drawn Principal; Watch < 0.75x, FAIL < 0.35x)
 *  5. Facility Tranche Draw Milestone Schedule:
 *     Per-tranche Drawn + Undrawn = Commitment, non-negative bounds, duplicate tranche guard (per sheet#tableIdx),
 *     per-table Total Commitment/Drawn/Undrawn footings & headline reconciliation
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

export interface VdebtCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type VdebtCheckKind =
  | "VDEBT_EVAL_ERROR"
  | "VDEBT_SIZING_LTV"
  | "VDEBT_PRICING_EOT"
  | "VDEBT_WARRANT_DILUTION"
  | "VDEBT_RUNWAY_COVENANT"
  | "VDEBT_TRANCHE_BOOK";

export interface VdebtAuditCheck {
  id: string;
  kind: VdebtCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "X" | "MONTHS" | "SHARES";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: VdebtCellRef[];
}

export interface VdebtTrancheRow {
  trancheName: string;
  row: number;
  tableIdx?: number;
  milestone?: string;
  commitment?: number;
  drawn?: number;
  undrawn?: number;
  status?: string;
  refs?: Partial<Record<"commitment" | "drawn" | "undrawn", VdebtCellRef>>;
}

export interface VentureDebtMetrics {
  currency: string;
  // Sizing & Leverage
  totalCommitment?: number;
  drawnPrincipal?: number;
  undrawnAvailability?: number;
  utilizationPct?: number;
  enterpriseValue?: number;
  ltvPct?: number;
  arr?: number;
  debtToArrX?: number;
  lastEquityRound?: number;
  debtToLastRoundPct?: number;
  // Pricing, EOT & Amortization
  baseRatePct?: number;
  baseRateFloorPct?: number;
  cashMarginPct?: number;
  cashCouponPct?: number;
  pikRatePct?: number;
  originationFeePct?: number;
  eotFeePct?: number;
  eotFeeAmount?: number;
  effectiveYieldPct?: number;
  termMonths?: number;
  ioMonths?: number;
  amortMonths?: number;
  monthlyIoInterest?: number;
  monthlyAmortPrincipal?: number;
  // Warrants & Dilution
  warrantCoveragePct?: number;
  warrantValue?: number;
  warrantStrikePrice?: number;
  warrantShares?: number;
  fullyDilutedShares?: number;
  warrantDilutionPct?: number;
  // Runway & Covenants
  unrestrictedCash?: number;
  monthlyNetBurn?: number;
  cashRunwayMonths?: number;
  minCashCovenant?: number;
  minArrCovenant?: number;
  cashToDebtX?: number;
  // Tranche Book
  trancheCount: number;
  trancheTotalCommitment?: number;
  trancheTotalDrawn?: number;
  trancheTotalUndrawn?: number;
  // Score
  vdebtScore: number;
  vdebtGrade: "A+" | "A" | "B+" | "B" | "C" | "D" | "F";
}

export interface VentureDebtAuditOptions {
  maxLtvPct?: number; // Default 25% (non-overridable FAIL > 40%), range [5, 60]
  maxDebtToArrX?: number; // Default 1.25x (non-overridable FAIL > 2.0x), range [0.25, 4.0]
  minRunwayMonths?: number; // Default 12 months (non-overridable FAIL < 6m), range [3, 36]
  maxWarrantDilutionPct?: number; // Default 2.5% (non-overridable FAIL > 5.0%), range [0.25, 15]
  currency?: string;
  materiality?: number;
}

export interface VentureDebtAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "none";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: VentureDebtMetrics;
  checks: VdebtAuditCheck[];
  tranches: VdebtTrancheRow[];
  warnings: string[];
}

type FieldKey =
  | "totalCommitment"
  | "drawnPrincipal"
  | "undrawnAvailability"
  | "utilizationPct"
  | "enterpriseValue"
  | "ltvPct"
  | "arr"
  | "debtToArrX"
  | "lastEquityRound"
  | "debtToLastRoundPct"
  | "baseRatePct"
  | "baseRateFloorPct"
  | "cashMarginPct"
  | "cashCouponPct"
  | "pikRatePct"
  | "originationFeePct"
  | "eotFeePct"
  | "eotFeeAmount"
  | "effectiveYieldPct"
  | "termMonths"
  | "ioMonths"
  | "amortMonths"
  | "monthlyIoInterest"
  | "monthlyAmortPrincipal"
  | "warrantCoveragePct"
  | "warrantValue"
  | "warrantStrikePrice"
  | "warrantShares"
  | "fullyDilutedShares"
  | "warrantDilutionPct"
  | "unrestrictedCash"
  | "monthlyNetBurn"
  | "cashRunwayMonths"
  | "minCashCovenant"
  | "minArrCovenant"
  | "cashToDebtX";

interface ExtractedField {
  value: number;
  ref: VdebtCellRef;
  score: number;
}

const MONETARY_FIELDS = new Set<FieldKey>([
  "totalCommitment",
  "drawnPrincipal",
  "undrawnAvailability",
  "enterpriseValue",
  "arr",
  "lastEquityRound",
  "eotFeeAmount",
  "monthlyIoInterest",
  "monthlyAmortPrincipal",
  "warrantValue",
  "unrestrictedCash",
  "monthlyNetBurn",
  "minCashCovenant",
  "minArrCovenant",
]);

const PCT_FIELDS = new Set<FieldKey>([
  "utilizationPct",
  "ltvPct",
  "debtToLastRoundPct",
  "baseRatePct",
  "baseRateFloorPct",
  "cashMarginPct",
  "cashCouponPct",
  "pikRatePct",
  "originationFeePct",
  "eotFeePct",
  "effectiveYieldPct",
  "warrantCoveragePct",
  "warrantDilutionPct",
]);

const RATIO_X_FIELDS = new Set<FieldKey>(["debtToArrX", "cashToDebtX"]);
const MONTHS_FIELDS = new Set<FieldKey>(["termMonths", "ioMonths", "amortMonths", "cashRunwayMonths"]);
const SHARE_FIELDS = new Set<FieldKey>(["warrantShares", "fullyDilutedShares"]);
const UNSCALED_PRICE_FIELDS = new Set<FieldKey>(["warrantStrikePrice"]);

const CORE_UNAMBIGUOUS_VDEBT_ANCHORS: FieldKey[] = [
  "totalCommitment",
  "drawnPrincipal",
  "eotFeePct",
  "eotFeeAmount",
  "effectiveYieldPct",
  "warrantCoveragePct",
  "warrantValue",
  "warrantShares",
  "warrantDilutionPct",
  "ioMonths",
  "cashRunwayMonths",
  "minCashCovenant",
  "minArrCovenant",
  "debtToArrX",
  "debtToLastRoundPct",
];

const EXPLICIT_VDEBT_SHEET_RE =
  /(?:venture[\s_-]*debt|vdebt|growth[\s_-]*debt|growth[\s_-]*credit|term[\s_-]*loan|tranche|warrant|runway|credit[\s_-]*facility)/i;

const MONETARY_ANTI_FOR_PCT =
  /^(?!.*(?:%|\bpct\b|\bpercent|\brate\b|\byield\b|\birr\b)).*(?:\$|€|£|¥|\b(?:usd|eur|gbp|dollars?|amount)\b|\(\s*(?:\$|€|£|usd|eur|gbp)?\s*(?:in\s+)?(?:mm|mn|bn|m|b|k|millions?|billions?|thousands?)\s*\))/i;

interface FieldPatternSpec {
  key: FieldKey;
  patterns: RegExp[];
  anti?: RegExp;
}

// Specific derived/ratio/fee/covenant fields strictly precede broad principal/ARR/cash lines!
const FIELD_PATTERNS: FieldPatternSpec[] = [
  // Covenants (must precede unrestrictedCash & arr!)
  {
    key: "minCashCovenant",
    patterns: [
      /\bmin(?:imum)?\s+(?:unrestricted\s+)?(?:cash|liquidity)\s+(?:covenant|floor|requirement|threshold)\b/i,
      /\b(?:cash|liquidity)\s+covenant\s+(?:floor|min(?:imum)?|threshold)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio\b|months?|headroom|cushion)/i,
  },
  {
    key: "minArrCovenant",
    patterns: [
      /\bmin(?:imum)?\s+(?:annual\s+recurring\s+revenue|arr)\s+(?:covenant|floor|requirement|threshold)\b/i,
      /\barr\s+covenant\s+(?:floor|min(?:imum)?|threshold)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio\b|multiple|headroom|cushion)/i,
  },
  // Ratios & Multiples (must precede arr, enterpriseValue, drawnPrincipal!)
  {
    key: "debtToArrX",
    patterns: [
      /\b(?:venture\s+)?debt[\s/-]*to[\s/-]*arr(?:\s+multiple)?\b/i,
      /\bdebt\s*\/\s*arr\b/i,
      /\barr\s+leverage\s+multiple\b/i,
    ],
    anti: /\bcovenant\b/i,
  },
  {
    key: "cashToDebtX",
    patterns: [
      /\b(?:cash|liquidity)[\s/-]*to[\s/-]*debt(?:\s+(?:ratio|coverage|multiple))?\b/i,
      /\bcash\s*\/\s*(?:drawn\s+)?debt\b/i,
    ],
  },
  {
    key: "ltvPct",
    patterns: [
      /\bloan[\s-]*to[\s-]*(?:enterprise\s+)?value(?:\s*\(ltv\))?\b/i,
      /\bltv\s*(?:\(%?\)|ratio|%|pct)?\b/i,
      /\bdebt[\s/-]*to[\s/-]*(?:post[\s-]*money\s+)?(?:ev|enterprise\s+value|valuation)\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "debtToLastRoundPct",
    patterns: [
      /\bdebt[\s/-]*to[\s/-]*(?:last|prior|recent)[\s/-]+(?:equity[\s/-]+)?round\b/i,
      /\b(?:facility|loan)[\s/-]+%?\s*of[\s/-]+(?:last|prior)[\s/-]+(?:equity[\s/-]+)?round\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "utilizationPct",
    patterns: [
      /\b(?:facility|commitment|tranche|debt)\s+utilization(?:\s+rate)?\b/i,
      /\b(?:drawn|funded)\s+(?:utilization|percentage|%)\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  // Warrants & Dilution (specific fields first)
  {
    key: "warrantDilutionPct",
    patterns: [
      /\b(?:fully[\s-]*diluted\s+)?warrant\s+(?:equity\s+)?dilution\b/i,
      /\b(?:fd\s+)?dilution\s+from\s+warrants?\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "warrantCoveragePct",
    patterns: [/\bwarrant\s+coverage(?:\s+rate|\s+ratio|\s*\(%?\))?\b/i],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "warrantStrikePrice",
    patterns: [
      /\bwarrant\s+(?:exercise|strike)\s+price\b/i,
      /\b(?:exercise|strike)\s+price\s+per\s+warrant\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|shares\b)/i,
  },
  {
    key: "warrantShares",
    patterns: [
      /\b(?:total\s+)?warrant\s+shares(?:\s+issued|\s+granted)?\b/i,
      /\bshares\s+underlying\s+warrants?\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|price\b|value\b|dilution\b)/i,
  },
  {
    key: "warrantValue",
    patterns: [
      /\bwarrant\s+(?:dollar\s+|notional\s+|coverage\s+)?value\b/i,
      /\bwarrant\s+notional(?:\s+amount)?\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|shares\b|price\b|dilution\b)/i,
  },
  {
    key: "fullyDilutedShares",
    patterns: [
      /\bfully[\s-]*diluted\s+(?:share\s+count|shares|equity\s+shares)\b/i,
      /\btotal\s+fd\s+shares\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|price\b|warrant\b)/i,
  },
  // Pricing, EOT Exit Fee & Amortization
  {
    key: "eotFeeAmount",
    patterns: [
      /\b(?:end[\s-]*of[\s-]*term(?:\s*\(eot\))?|eot|final\s+payment)\s+(?:exit\s+)?fee(?:\s+(?:amount|dollar|\$)|\s*\(\$[^)]*\))?\b/i,
      /\bfinal\s+payment\s+(?:fee\s+)?amount\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b|bps\b)/i,
  },
  {
    key: "eotFeePct",
    patterns: [
      /\b(?:end[\s-]*of[\s-]*term(?:\s*\(eot\))?|eot|final\s+payment)\s+(?:exit\s+)?fee(?:\s+rate|\s*\(%?\))?\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "effectiveYieldPct",
    patterns: [
      /\beffective\s+(?:all[\s-]*in\s+)?(?:yield|interest\s+rate|cost\s+of\s+debt|irr)\b/i,
      /\ball[\s-]*in\s+(?:effective\s+)?(?:yield|debt\s+irr|cost\s+of\s+debt)\b/i,
      /\bventure\s+debt\s+(?:effective\s+)?(?:yield|xirr|irr)\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "baseRateFloorPct",
    patterns: [
      /\b(?:base\s+rate|sofr|prime)\s+floor\b/i,
      /\binterest\s+rate\s+floor\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "baseRatePct",
    patterns: [
      /\b(?:reference|benchmark|base)\s+rate(?:\s*\((?:sofr|prime)[^)]*\))?\b/i,
      /\b(?:wsj\s+prime|sofr)\s+rate\b/i,
    ],
    anti: /\bfloor\b/i,
  },
  {
    key: "cashMarginPct",
    patterns: [
      /\b(?:cash\s+|applicable\s+|loan\s+|interest\s+|credit\s+)?(?:margin|spread)(?:\s+over\s+(?:sofr|prime|base))?\b/i,
    ],
    // RT146-07: Reject P&L / unit-economics margins (FCF, Cash Flow, Contribution, Gross, EBITDA, etc.)
    anti: /\b(?:gross|ebitda|ebit|operating|net|profit|free\s+cash\s+flow|fcf|cash\s+flow|contribution|saas|segment|product|unit|pre[\s-]*tax|after[\s-]*tax|adj(?:usted)?)\s+margin\b/i,
  },
  {
    key: "cashCouponPct",
    patterns: [
      /\b(?:cash\s+)?(?:coupon|interest)\s+rate\b/i,
      /\bcontractual\s+(?:cash\s+)?interest\s+rate\b/i,
    ],
    anti: /\b(?:effective|all[\s-]*in|pik|floor|base|sofr|prime)\b/i,
  },
  {
    key: "pikRatePct",
    patterns: [/\bpik\s+(?:interest\s+)?rate\b/i, /\bpaid[\s-]*in[\s-]*kind\s+rate\b/i],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "originationFeePct",
    patterns: [
      /\b(?:origination|upfront|closing|oid|facility)\s+fee(?:\s+rate|\s*\(%?\))?\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "ioMonths",
    patterns: [
      /\binterest[\s-]*only\s+(?:period|term|months|window)\b/i,
      /\bio\s+(?:period|term|months)\b/i,
    ],
    anti: /(?:\$|€|£|payment|amount|%|pct)/i,
  },
  {
    key: "amortMonths",
    patterns: [
      /\bamortization\s+(?:period|term|months)\b/i,
      /\bamortizing\s+(?:period|months)\b/i,
    ],
    anti: /(?:\$|€|£|payment|amount|%|pct)/i,
  },
  {
    key: "termMonths",
    patterns: [
      /\b(?:total\s+)?(?:facility|loan)\s+(?:term|tenor|maturity)\b/i,
      /\btenor\s*\((?:months|mos|yrs|years)\)/i,
    ],
    anti: /\b(?:end[\s-]*of[\s-]*term|interest[\s-]*only|amort)/i,
  },
  {
    key: "monthlyIoInterest",
    patterns: [
      /\bmonthly\s+(?:io|interest[\s-]*only)\s+(?:interest\s+)?payment\b/i,
      /\bmonthly\s+cash\s+interest(?:\s+payment)?\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b)/i,
  },
  {
    key: "monthlyAmortPrincipal",
    patterns: [
      /\bmonthly\s+amortiz(?:ing|ation)\s+principal(?:\s+payment)?\b/i,
      /\bmonthly\s+principal\s+(?:repayment|amortization)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b)/i,
  },
  // Runway & Burn
  {
    key: "cashRunwayMonths",
    patterns: [
      /\b(?:cash|liquidity)\s+runway\b/i,
      /\bmonths[\s-]*to[\s-]*zero\b/i,
      /\brunway\s*\((?:months|mos)\)/i,
    ],
    anti: /(?:\$|€|£|%|pct)/i,
  },
  {
    key: "monthlyNetBurn",
    patterns: [
      /\bmonthly\s+(?:net\s+)?(?:cash\s+)?burn(?:\s+rate)?\b/i,
      /\bnet\s+burn\s+per\s+month\b/i,
    ],
    // RT146-01: Never match substring "Month" inside "Monthly Net Burn" — only exclude runway/months-to-zero!
    anti: /(?:\(%?\)|%|pct\b|\bmonths[\s-]*to[\s-]*zero\b|\brunway\b|\(\s*months?\s*\))/i,
  },
  {
    key: "unrestrictedCash",
    patterns: [
      /\bunrestricted\s+cash(?:\s*(?:&|and)\s*(?:cash\s+)?equivalents?)?\b/i,
      /\bcash\s*(?:&|and)\s*(?:cash\s+)?equivalents?\b/i,
      /\bending\s+cash\s+balance\b/i,
    ],
    anti: /\b(?:covenant|min(?:imum)?|floor|burn|runway|coupon|interest|margin|ratio|%|pct|multiple|debt)\b/i,
  },
  // Broad Sizing, EV, ARR & Equity Round (placed LAST with strict anti guards!)
  {
    key: "undrawnAvailability",
    patterns: [
      /\bundrawn\s+(?:facility\s+|tranche\s+)?(?:availability|commitment|capacity|principal)\b/i,
      /\bavailable\s+undrawn\s+(?:debt|commitment|tranches?)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio\b)/i,
  },
  {
    key: "drawnPrincipal",
    patterns: [
      /\b(?:drawn|funded)\s+(?:term\s+loan\s+|debt\s+|facility\s+)?(?:principal|balance|amount)\b/i,
      /\bventure\s+debt\s+(?:drawn|outstanding|principal|balance)\b/i,
      /\bterm\s+loan\s+(?:drawn|outstanding|principal)\b/i,
    ],
    anti: /\b(?:undrawn|utilization|ratio|%|pct|ltv|arr|round|fee|eot|warrant|yield|rate|payment|cash|covenant)\b/i,
  },
  {
    key: "totalCommitment",
    patterns: [
      /\b(?:total\s+)?(?:venture\s+debt\s+|debt\s+|credit\s+)?facility\s+(?:commitment|size)\b/i,
      /\btotal\s+(?:debt\s+|term\s+loan\s+)?commitment\b/i,
    ],
    anti: /\b(?:undrawn|drawn|utilization|ratio|%|pct|fee|warrant|rate)\b/i,
  },
  {
    key: "enterpriseValue",
    patterns: [
      /\b(?:post[\s-]*money\s+)?(?:enterprise\s+value|valuation)\b/i,
      /\bpost[\s-]*money\s+ev\b/i,
    ],
    anti: /\b(?:ltv|ratio|%|pct|multiple|debt[\s/-]*to|warrant|pre[\s-]*money)\b/i,
  },
  {
    key: "lastEquityRound",
    patterns: [
      /\b(?:last|prior|most\s+recent)\s+(?:priced\s+)?equity\s+round(?:\s+size|\s+proceeds)?\b/i,
      /\bseries\s+[a-f]\s+(?:equity\s+)?round\s+size\b/i,
    ],
    anti: /\b(?:debt[\s/-]*to|%|pct|ratio)\b/i,
  },
  {
    key: "arr",
    patterns: [
      /\bannual\s+recurring\s+revenue(?:\s*\(arr\))?\b/i,
      /\b(?:current\s+|ending\s+|run[\s-]*rate\s+)?arr\b/i,
    ],
    anti: /\b(?:covenant|min(?:imum)?|floor|debt[\s/-]*to|multiple|leverage|ratio|%|pct|growth|net\s+new)\b/i,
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
  isYearsUnit: boolean;
}

function getParsedCellVal(cell: XlsxCellModel | undefined, isMonthsField = false): CellNumericParse | undefined {
  if (!cell) return undefined;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, hasExplicitScale: false, isPercent: false, isBps: false, isZeroDash: false, isYearsUnit: false };
  }
  if (typeof v === "string") {
    const trimmed = v.trim();
    if (!trimmed) return undefined;
    if (/^(?:[-—–]+|n\/a)$/i.test(trimmed)) {
      return { value: 0, hasExplicitScale: false, isPercent: false, isBps: false, isZeroDash: true, isYearsUnit: false };
    }
    // RT146-05: Handle month shorthands like "48m" / "18m" / "24.5m" BEFORE parseFinancialNumber interprets trailing "m" as millions!
    if (isMonthsField) {
      const mShort = trimmed.match(/^([+-]?\d+(?:\.\d+)?)\s*(?:m|mo|mos?\.?|months?)$/i);
      if (mShort) {
        return { value: Number(mShort[1]), hasExplicitScale: false, isPercent: false, isBps: false, isZeroDash: false, isYearsUnit: false };
      }
    }
    const isBps = /\bbps\b|\bbasis\s*points?\b/i.test(trimmed);
    const isYearsUnit = /\b(?:yrs?|years?)\b/i.test(trimmed);
    const stripped = trimmed
      .replace(/\s*(?:bps|basis\s*points?|months?|mos?\.?|yrs?|years?|shares?|x)\s*$/i, "")
      .trim();
    const p = parseFinancialNumber(stripped);
    if (!p) return undefined;
    return {
      value: Number(p.valueMicro) / 1_000_000,
      hasExplicitScale: p.scaleMultiplier > 1n,
      isPercent: Boolean(p.isPercent || /%/.test(trimmed)),
      isBps,
      isZeroDash: Boolean(p.isZeroDash),
      isYearsUnit,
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

function detectCurrency(
  xlsx?: XlsxWorkbookModel,
  pdf?: PdfExtractionResult,
  override?: string,
): string {
  if (override) return override.toUpperCase();
  if (xlsx) {
    for (const s of xlsx.sheets) {
      if (/^_crossfoot_/i.test(s.name)) continue;
      for (const cell of s.cells.values()) {
        if (cell.row <= 6 && typeof cell.cachedValue === "string") {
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
  const l = label.toLowerCase();
  const ccy = "(?:[\\$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|jpy|hkd|sgd|sek|nok|dkk|inr|cny|krw|brl|mxn|zar|twd|pln|aed|sar)";
  // RT146-03: Only override sheetBannerScale down to 1 when explicitly labeled actual/units/exact/dollars (NEVER on bare "($)" inside a "($ in millions)" sheet!)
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

function detectShareScaleMultiplier(label: string): number {
  const l = label.toLowerCase();
  if (/\(\s*(?:in\s+)?(?:millions?|mm|mn|m)\s*\)/i.test(l)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|k|000s?)\s*\)/i.test(l)) return 1e3;
  return 1;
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

const TRANCHE_SUBTOTAL_SKIP_RE = /^(?:sub[\s-]*total|subtotal)(?:\s*[\-–—:]\s*.*|\s+.*)?$/i;

const TRANCHE_TOTAL_STOP_RE =
  /^(?:total(?:\s+(?:facility|tranches?|commitments?|drawn|undrawn|venture|debt|credit|all|funded|unfunded|available|size|balance|amount|schedule|loans?))*|grand\s*total|sum(?:\s+of\s+tranches)?)(?:\s*\([^)]*\))?$/i;

interface TrancheTableFooting {
  sheet: string;
  tableIdx: number;
  start: number;
  end: number;
  commitment?: ExtractedField;
  drawn?: ExtractedField;
  undrawn?: ExtractedField;
}

function parseSheetFieldsAndTranches(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  tranches: VdebtTrancheRow[],
  trancheFootings: TrancheTableFooting[],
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

  const trancheRowSet = new Set<number>();

  // Detect Tranche Draw Milestone tables
  let rScan = 1;
  while (rScan <= maxRow) {
    const cand: {
      name?: number;
      milestone?: number;
      commit?: number;
      drawn?: number;
      undrawn?: number;
      status?: number;
    } = {};
    for (let c = 1; c <= maxCol; c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${rScan}`);
      if (typeof cell?.cachedValue !== "string") continue;
      const h = normalizeLabel(cell.cachedValue);
      if (!h) continue;
      if (cand.name === undefined && /\b(?:tranche|facility\s+tranche|draw\s+tranche|t[1-9])\b/i.test(h) && !/\b(?:commitment|drawn|undrawn|status|milestone)\b/i.test(h)) {
        cand.name = c;
      } else if (cand.milestone === undefined && /\b(?:milestone|condition|draw\s+trigger|hurdle|availability\s+window)\b/i.test(h)) {
        cand.milestone = c;
      } else if (cand.commit === undefined && /\b(?:commitment|tranche\s+size|facility\s+size|committed)\b/i.test(h) && !/\b(?:undrawn)\b/i.test(h)) {
        cand.commit = c;
      } else if (cand.drawn === undefined && /\b(?:drawn|funded|outstanding|disbursed)\b/i.test(h) && !/\b(?:undrawn|unfunded)\b/i.test(h)) {
        cand.drawn = c;
      } else if (cand.undrawn === undefined && /\b(?:undrawn|unfunded|available|remaining)\b/i.test(h)) {
        cand.undrawn = c;
      } else if (cand.status === undefined && /\b(?:status|draw\s+status|state)\b/i.test(h)) {
        cand.status = c;
      }
    }

    if (cand.name !== undefined && cand.commit !== undefined && (cand.drawn !== undefined || cand.undrawn !== undefined)) {
      trancheRowSet.add(rScan);
      const curTableIdx = tableCounter.next++;
      const start = tranches.length;
      const getHdr = (ci?: number) => (ci !== undefined ? String(sheet.cells.get(`${colIndexToLetter(ci)}${rScan}`)?.cachedValue ?? "") : "");
      const cScale = detectRowScaleMultiplier(getHdr(cand.commit), bannerScale);
      const dScale = detectRowScaleMultiplier(getHdr(cand.drawn), bannerScale);
      const uScale = detectRowScaleMultiplier(getHdr(cand.undrawn), bannerScale);

      let totC: ExtractedField | undefined;
      let totD: ExtractedField | undefined;
      let totU: ExtractedField | undefined;

      let r = rScan + 1;
      for (; r <= maxRow; r++) {
        const nameCell = sheet.cells.get(`${colIndexToLetter(cand.name)}${r}`);
        const rawName = typeof nameCell?.cachedValue === "string" ? normalizeLabel(nameCell.cachedValue) : "";
        if (!rawName) {
          const hasAny =
            (cand.commit !== undefined && getParsedCellVal(sheet.cells.get(`${colIndexToLetter(cand.commit)}${r}`))) ||
            (cand.drawn !== undefined && getParsedCellVal(sheet.cells.get(`${colIndexToLetter(cand.drawn)}${r}`)));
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
          const scale = p.hasExplicitScale ? 1 : detectRowScaleMultiplier(rawName, colScale);
          return { val: p.value * scale, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
        };

        if (TRANCHE_SUBTOTAL_SKIP_RE.test(rawName)) {
          trancheRowSet.add(r);
          continue;
        }
        if (TRANCHE_TOTAL_STOP_RE.test(rawName)) {
          trancheRowSet.add(r);
          const cv = readMoney(cand.commit, cScale);
          const dv = readMoney(cand.drawn, dScale);
          const uv = readMoney(cand.undrawn, uScale);
          if (cv.val !== undefined && cv.ref) totC = { value: cv.val, ref: cv.ref, score: 10 };
          if (dv.val !== undefined && dv.ref) totD = { value: dv.val, ref: dv.ref, score: 10 };
          if (uv.val !== undefined && uv.ref) totU = { value: uv.val, ref: uv.ref, score: 10 };
          break;
        }
        trancheRowSet.add(r);

        const cv = readMoney(cand.commit, cScale);
        const dv = readMoney(cand.drawn, dScale);
        const uv = readMoney(cand.undrawn, uScale);
        const msCell = cand.milestone !== undefined ? sheet.cells.get(`${colIndexToLetter(cand.milestone)}${r}`) : undefined;
        const stCell = cand.status !== undefined ? sheet.cells.get(`${colIndexToLetter(cand.status)}${r}`) : undefined;
        const milestone = typeof msCell?.cachedValue === "string" ? normalizeLabel(msCell.cachedValue) : undefined;
        const status = typeof stCell?.cachedValue === "string" ? normalizeLabel(stCell.cachedValue) : undefined;

        if (cv.val !== undefined || dv.val !== undefined || uv.val !== undefined) {
          const refs: VdebtTrancheRow["refs"] = {};
          if (cv.ref) refs.commitment = cv.ref;
          if (dv.ref) refs.drawn = dv.ref;
          if (uv.ref) refs.undrawn = uv.ref;
          tranches.push({
            trancheName: rawName,
            row: r,
            tableIdx: curTableIdx,
            milestone,
            commitment: cv.val,
            drawn: dv.val,
            undrawn: uv.val,
            status,
            refs,
          });
        }
      }
      if (tranches.length > start && (totC || totD || totU)) {
        trancheFootings.push({
          sheet: sheet.name,
          tableIdx: curTableIdx,
          start,
          end: tranches.length,
          commitment: totC,
          drawn: totD,
          undrawn: totU,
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
    if (trancheRowSet.has(r)) continue;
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
    if (trancheRowSet.has(r)) continue;
    for (let c = 1; c <= Math.min(6, maxCol); c++) {
      const lblCell = sheet.cells.get(`${colIndexToLetter(c)}${r}`);
      if (typeof lblCell?.cachedValue !== "string") continue;
      const label = normalizeLabel(lblCell.cachedValue);
      const key = matchFieldKey(label);
      if (!key) continue;

      let valCell: XlsxCellModel | undefined;
      let valAddr = "";
      let parsedVal: CellNumericParse | undefined;

      const isMoKey = MONTHS_FIELDS.has(key);
      if (preferredPeriodCol !== undefined && preferredPeriodCol > c) {
        const pAddr = `${colIndexToLetter(preferredPeriodCol)}${r}`;
        const pCell = sheet.cells.get(pAddr);
        const pParsed = getParsedCellVal(pCell, isMoKey);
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
          const p = getParsedCellVal(cand, isMoKey);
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
            if (!/^(?:\$|€|£|%|bps|months?|mos?\.?|yrs?|years?|x|\$m|\$b|\$bn|\$mm|usd|eur|gbp|jpy)$/i.test(cand.cachedValue.trim())) break;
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
        // RT146-08: Unformatted dollar fee like "Origination Fee = 0.5" on a ($ in millions) sheet must NOT be misread as 50%!
        if (
          (key === "originationFeePct" || key === "eotFeePct" || key === "warrantCoveragePct") &&
          bannerScale > 1 &&
          !/(?:%|\bpct\b|\bpercent|\brate\b|\bbps\b)/i.test(label)
        ) {
          continue;
        }
      }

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
        finalVal = parsedVal.isBps ? parsedVal.value / 100 : normalizePctValue(parsedVal.value, valCell.numFmt, label, parsedVal.isPercent);
      } else if (MONETARY_FIELDS.has(key)) {
        const scale = parsedVal.hasExplicitScale ? 1 : detectRowScaleMultiplier(label, colHeaderScale);
        finalVal = parsedVal.value * scale;
      } else if (SHARE_FIELDS.has(key)) {
        const sScale = parsedVal.hasExplicitScale ? 1 : detectShareScaleMultiplier(label);
        finalVal = parsedVal.value * sScale;
      } else if (MONTHS_FIELDS.has(key)) {
        if (parsedVal.isYearsUnit || /\(\s*(?:yrs?|years?)\s*\)/i.test(label)) {
          finalVal = parsedVal.value * 12;
        }
      } else if (UNSCALED_PRICE_FIELDS.has(key) || RATIO_X_FIELDS.has(key)) {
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

function parsePdfVdebt(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  tranches: VdebtTrancheRow[],
  trancheFootings: TrancheTableFooting[],
  tableCounter: { next: number },
): void {
  // RT146-04: Never blindly force a table with no banner (actual dollars) to inherit another table's $M scale!
  for (const tbl of pdf.tables) {
    const pageLabel = `Page ${tbl.page}`;
    const tblScale = Math.max(
      Number(tbl.bannerScale) || 1,
      Number(detectScaleBanner(`${tbl.title} ${tbl.bannerText ?? ""}`)) || 1,
      detectRowScaleMultiplier(`${tbl.title} ${tbl.bannerText ?? ""}`, 1),
    );
    const hdrs = tbl.headers.map((h) => normalizeLabel(h));
    const allCols = tbl.rows.flatMap((r) => r.cells.map((c) => c.colIndex));
    const minCol = allCols.length > 0 ? Math.min(...allCols) : 0;
    const firstIsLabel = hdrs.length > 0 && /\b(?:tranche|facility|metric|parameter|item|line\s*item)\b/i.test(hdrs[0]!);
    const offset = firstIsLabel && minCol === 0 ? -1 : 0;

    let cCol = -1;
    let dCol = -1;
    let uCol = -1;
    const numIdx = new Map<string, number>();
    let seq = minCol;
    for (let hi = 0; hi < hdrs.length; hi++) {
      const h = hdrs[hi]!;
      const isTextHdr = (hi === 0 && firstIsLabel) || /\b(?:milestone|condition|hurdle|status|state|notes?)\b/i.test(h);
      const ci = hi + offset;
      if (ci >= 0) {
        if (cCol < 0 && /\b(?:commitment|tranche\s+size|committed)\b/i.test(h) && !/\bundrawn\b/i.test(h)) cCol = ci;
        else if (dCol < 0 && /\b(?:drawn|funded|outstanding)\b/i.test(h) && !/\bundrawn\b/i.test(h)) dCol = ci;
        else if (uCol < 0 && /\b(?:undrawn|unfunded|available)\b/i.test(h)) uCol = ci;
      }
      if (!isTextHdr) {
        if (!numIdx.has("c") && /\b(?:commitment|tranche\s+size|committed)\b/i.test(h) && !/\bundrawn\b/i.test(h)) numIdx.set("c", seq);
        else if (!numIdx.has("d") && /\b(?:drawn|funded|outstanding)\b/i.test(h) && !/\bundrawn\b/i.test(h)) numIdx.set("d", seq);
        else if (!numIdx.has("u") && /\b(?:undrawn|unfunded|available)\b/i.test(h)) numIdx.set("u", seq);
        seq++;
      }
    }
    const maxColSeen = allCols.length > 0 ? Math.max(...allCols) : -1;
    if (maxColSeen >= 0 && Math.max(cCol, dCol, uCol) > maxColSeen) {
      cCol = numIdx.get("c") ?? cCol;
      dCol = numIdx.get("d") ?? dCol;
      uCol = numIdx.get("u") ?? uCol;
    }

    if (cCol >= 0 && (dCol >= 0 || uCol >= 0)) {
      const curIdx = tableCounter.next++;
      const start = tranches.length;
      let totC: ExtractedField | undefined;
      let totD: ExtractedField | undefined;
      let totU: ExtractedField | undefined;
      for (const r of tbl.rows) {
        const name = normalizeLabel(r.label);
        if (!name || TRANCHE_SUBTOTAL_SKIP_RE.test(name)) continue;
        const byCol = new Map(r.cells.map((c) => [c.colIndex, c]));
        const findByHdr = (re: RegExp, antiRe: RegExp | undefined, fb: number) => {
          const byH = r.cells.find((c) => c.colHeader && re.test(normalizeLabel(c.colHeader)) && (!antiRe || !antiRe.test(normalizeLabel(c.colHeader))));
          return byH ?? (fb >= 0 ? byCol.get(fb) : undefined);
        };
        const cC = findByHdr(/\b(?:commitment|tranche\s+size|committed)\b/i, /\bundrawn\b/i, cCol);
        const dC = findByHdr(/\b(?:drawn|funded|outstanding)\b/i, /\bundrawn\b/i, dCol);
        const uC = findByHdr(/\b(?:undrawn|unfunded|available)\b/i, undefined, uCol);
        const cv = cC ? (cC.parsed.isZeroDash ? 0 : pdfCellMonetaryValue(cC, name, tblScale)) : undefined;
        const dv = dC ? (dC.parsed.isZeroDash ? 0 : pdfCellMonetaryValue(dC, name, tblScale)) : undefined;
        const uv = uC ? (uC.parsed.isZeroDash ? 0 : pdfCellMonetaryValue(uC, name, tblScale)) : undefined;
        const refBase: VdebtCellRef = { sheet: pageLabel, address: `${tbl.id}:R${r.rowIndex + 1}`, label: name, sourceKind: "pdf" };
        if (TRANCHE_TOTAL_STOP_RE.test(name)) {
          if (cv !== undefined) totC = { value: cv, ref: refBase, score: 10 };
          if (dv !== undefined) totD = { value: dv, ref: refBase, score: 10 };
          if (uv !== undefined) totU = { value: uv, ref: refBase, score: 10 };
          break;
        }
        if (cv !== undefined || dv !== undefined || uv !== undefined) {
          tranches.push({
            trancheName: name,
            row: r.rowIndex + 1,
            tableIdx: curIdx,
            commitment: cv,
            drawn: dv,
            undrawn: uv,
            refs: {
              ...(cv !== undefined ? { commitment: refBase } : {}),
              ...(dv !== undefined ? { drawn: refBase } : {}),
              ...(uv !== undefined ? { undrawn: refBase } : {}),
            },
          });
        }
      }
      if (tranches.length > start && (totC || totD || totU)) {
        trancheFootings.push({ sheet: pageLabel, tableIdx: curIdx, start, end: tranches.length, commitment: totC, drawn: totD, undrawn: totU });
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
      if (!cell || !cell.parsed) continue;
      const rawNum = MONETARY_FIELDS.has(key)
        ? (cell.parsed.isZeroDash ? 0 : Number(cell.parsed.valueMicro) / 1_000_000)
        : pdfCellUnscaledValue(cell);
      if (!Number.isFinite(rawNum)) continue;
      const rawIsBps = Boolean(cell.parsed.isBps || /\bbps\b|\bbasis\s*points?\b/i.test(cell.rawText));
      if (MONETARY_FIELDS.has(key) && (cell.parsed.isPercent || /%/.test(cell.rawText) || rawIsBps)) continue;
      if (PCT_FIELDS.has(key) && !cell.parsed.isPercent && !/%/.test(cell.rawText) && cell.parsed.scaleMultiplier > 1n && cell.scaleSource !== "banner") continue;
      if (
        (key === "originationFeePct" || key === "eotFeePct" || key === "warrantCoveragePct") &&
        tblScale > 1 &&
        !cell.parsed.isPercent &&
        !/%/.test(cell.rawText) &&
        !/(?:%|\bpct\b|\bpercent|\brate\b|\bbps\b)/i.test(lbl)
      ) {
        continue;
      }

      let finalVal = rawNum;
      if (PCT_FIELDS.has(key)) {
        finalVal = rawIsBps ? rawNum / 100 : normalizePctValue(rawNum, undefined, lbl, Boolean(cell.parsed.isPercent || /%/.test(cell.rawText)));
      } else if (MONETARY_FIELDS.has(key)) {
        finalVal = pdfCellMonetaryValue(cell, lbl, tblScale);
      } else if (SHARE_FIELDS.has(key)) {
        finalVal = cell.parsed.scaleMultiplier > 1n && cell.scaleSource !== "banner" ? Number(cell.parsed.valueMicro) / 1_000_000 : rawNum * detectShareScaleMultiplier(lbl);
      } else if (MONTHS_FIELDS.has(key)) {
        const mShort = cell.rawText.trim().match(/^([+-]?\d+(?:\.\d+)?)\s*(?:m|mo|mos?\.?|months?)$/i);
        if (mShort) finalVal = Number(mShort[1]);
        else if (/\b(?:yrs?|years?)\b/i.test(cell.rawText) || /\(\s*(?:yrs?|years?)\s*\)/i.test(lbl)) finalVal = rawNum * 12;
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
    } else if (SHARE_FIELDS.has(key)) {
      finalVal = nc.parsed.scaleMultiplier > 1n ? Number(nc.parsed.valueMicro) / 1_000_000 : rawNum * detectShareScaleMultiplier(lbl);
    } else if (MONTHS_FIELDS.has(key) && (/\b(?:yrs?|years?)\b/i.test(nc.rawText) || /\(\s*(?:yrs?|years?)\s*\)/i.test(lbl))) {
      finalVal = rawNum * 12;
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

export function formatVdebtMoney(value: number | undefined, currency = "USD"): string {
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

export function runVentureDebtAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: VentureDebtAuditOptions = {},
): VentureDebtAuditReport {
  const maxLtvPct = safeOpt(options.maxLtvPct, 25, 5, 60);
  const maxDebtToArrX = safeOpt(options.maxDebtToArrX, 1.25, 0.25, 4.0);
  const minRunwayMonths = safeOpt(options.minRunwayMonths, 12, 3, 36);
  const maxWarrantDilutionPct = safeOpt(options.maxWarrantDilutionPct, 2.5, 0.25, 15);

  let sourceKind: "xlsx" | "pdf" | "none" = input.xlsxModel ? "xlsx" : input.pdfModel ? "pdf" : "none";
  let sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "No source";
  let currency = detectCurrency(input.xlsxModel, input.pdfModel, options.currency);
  const warnings: string[] = [];
  const checks: VdebtAuditCheck[] = [];
  const fields = new Map<FieldKey, ExtractedField>();
  const tranches: VdebtTrancheRow[] = [];
  const trancheFootings: TrancheTableFooting[] = [];
  const tableCounter = { next: 0 };

  let explicitSheetsCount = 0;
  if (input.xlsxModel) {
    const sheets = input.xlsxModel.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    const explicitSheets = sheets.filter((s) => EXPLICIT_VDEBT_SHEET_RE.test(s.name));
    explicitSheetsCount = explicitSheets.length;
    const sheetsToScanErrors = explicitSheets.length > 0 ? explicitSheets : sheets;

    // RT146-13: Parse tranches per sheet and merge in sorted priority order so the explicit Venture Debt sheet always gets primaryTableIdx!
    const parsedSheets = sheets.map((s) => {
      const sFields = new Map<FieldKey, ExtractedField>();
      const sTranches: VdebtTrancheRow[] = [];
      const sFootings: TrancheTableFooting[] = [];
      parseSheetFieldsAndTranches(s, sFields, sTranches, sFootings, tableCounter, EXPLICIT_VDEBT_SHEET_RE.test(s.name));
      let sCore = 0;
      for (const k of CORE_UNAMBIGUOUS_VDEBT_ANCHORS) if (sFields.has(k)) sCore++;
      const sRank = parsePeriodSortRank(s.name) ?? 0;
      return { sheet: s, sFields, sTranches, sFootings, sCore, sRank, isExplicit: EXPLICIT_VDEBT_SHEET_RE.test(s.name) };
    });
    parsedSheets.sort((a, b) => {
      if ((b.isExplicit ? 1 : 0) !== (a.isExplicit ? 1 : 0)) return (b.isExplicit ? 1 : 0) - (a.isExplicit ? 1 : 0);
      if (b.sRank !== a.sRank) return b.sRank - a.sRank;
      return b.sCore - a.sCore;
    });
    const primaryRank = parsedSheets[0]?.sRank ?? 0;
    for (const ps of parsedSheets) {
      if (primaryRank > 0 && ps.sRank > 0 && ps.sRank !== primaryRank) continue;
      for (const [k, v] of ps.sFields.entries()) {
        if (!fields.has(k)) fields.set(k, v);
      }
      const offsetStart = tranches.length;
      tranches.push(...ps.sTranches);
      for (const f of ps.sFootings) {
        trancheFootings.push({ ...f, start: f.start + offsetStart, end: f.end + offsetStart });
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
              id: `VDEBT-ERR-${errIdx}`,
              kind: "VDEBT_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency,
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. Venture debt sizing, warrant dilution & runway covenants cannot be certified with broken formulas.`,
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
    for (const k of CORE_UNAMBIGUOUS_VDEBT_ANCHORS) if (map.has(k)) n++;
    return n;
  };
  let coreAnchorCount = countCoreAnchors();

  if (input.pdfModel && (!input.xlsxModel || (coreAnchorCount < 2 && tranches.length === 0))) {
    const pdfFields = new Map<FieldKey, ExtractedField>();
    const pdfTranches: VdebtTrancheRow[] = [];
    const pdfFootings: TrancheTableFooting[] = [];
    const pdfCounter = { next: 0 };
    parsePdfVdebt(input.pdfModel, pdfFields, pdfTranches, pdfFootings, pdfCounter);
    const pdfCoreCount = countCoreAnchors(pdfFields);
    if (pdfCoreCount >= 2 || pdfTranches.length > 0 || !input.xlsxModel) {
      fields.clear();
      for (const [k, v] of pdfFields.entries()) fields.set(k, v);
      tranches.length = 0;
      tranches.push(...pdfTranches);
      trancheFootings.length = 0;
      trancheFootings.push(...pdfFootings);
      if (pdfCoreCount >= 2 || pdfTranches.length > 0) checks.length = 0;
      coreAnchorCount = pdfCoreCount;
      if (coreAnchorCount >= 2 || tranches.length > 0) {
        sourceKind = "pdf";
        sourceName = input.pdfModel.fileName;
        currency = detectCurrency(undefined, input.pdfModel, options.currency);
      }
    }
  }

  const getVal = (k: FieldKey): number | undefined => fields.get(k)?.value;
  const getRef = (k: FieldKey): VdebtCellRef | undefined => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): VdebtCellRef[] =>
    keys.map((k) => getRef(k)).filter((r): r is VdebtCellRef => r !== undefined);

  // RT146-15: Require at least one venture-debt-distinctive anchor (or explicit Venture Debt sheet / tranche schedule) so generic corporate bond schedules return INCOMPLETE!
  const hasDistinctiveVdebtAnchor =
    explicitSheetsCount > 0 ||
    tranches.length >= 2 ||
    fields.has("warrantCoveragePct") ||
    fields.has("warrantValue") ||
    fields.has("warrantShares") ||
    fields.has("warrantDilutionPct") ||
    fields.has("cashRunwayMonths") ||
    fields.has("debtToArrX") ||
    fields.has("debtToLastRoundPct") ||
    fields.has("minArrCovenant") ||
    fields.has("ioMonths") ||
    fields.has("eotFeePct") ||
    fields.has("eotFeeAmount") ||
    (fields.has("totalCommitment") && fields.has("drawnPrincipal"));

  if (!hasDistinctiveVdebtAnchor || (coreAnchorCount < 2 && !(tranches.length > 0 && coreAnchorCount >= 1) && tranches.length < 2)) {
    warnings.push(
      "Insufficient Private Credit / Venture Debt anchors detected (need >= 2 among Facility Commitment, Drawn Principal, EOT Exit Fee, Effective Yield, Warrant Coverage/Shares/Dilution, IO Period, Cash Runway, Min Cash/ARR Covenants, Debt/ARR, or a Tranche Draw Milestone schedule).",
    );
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
        trancheCount: 0,
        vdebtScore: 0,
        vdebtGrade: "F",
      },
      checks: keptChecks,
      tranches: [],
      warnings,
    };
  }

  const scaleBase = Math.max(
    Math.abs(getVal("totalCommitment") ?? 0),
    Math.abs(getVal("drawnPrincipal") ?? 0),
    Math.abs(getVal("arr") ?? 0),
    Math.abs(getVal("unrestrictedCash") ?? 0),
    1,
  );
  const moneyTol =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : Math.max(500, scaleBase * 0.001);

  const addCheck = (chk: Omit<VdebtAuditCheck, "severity"> & { severity?: "GREEN" | "AMBER" | "RED" }) => {
    const severity: "GREEN" | "AMBER" | "RED" =
      chk.severity ?? (chk.status === "PASS" ? "GREEN" : chk.status === "WARNING" ? "AMBER" : "RED");
    checks.push({ ...chk, severity });
  };

  const totalCommitment = getVal("totalCommitment");
  const drawnPrincipal = getVal("drawnPrincipal");
  const undrawnAvailability = getVal("undrawnAvailability");
  const utilizationPct = getVal("utilizationPct");
  const enterpriseValue = getVal("enterpriseValue");
  const ltvPct = getVal("ltvPct");
  const arr = getVal("arr");
  const debtToArrX = getVal("debtToArrX");
  const lastEquityRound = getVal("lastEquityRound");
  const debtToLastRoundPct = getVal("debtToLastRoundPct");
  const baseRatePct = getVal("baseRatePct");
  const baseRateFloorPct = getVal("baseRateFloorPct");
  const cashMarginPct = getVal("cashMarginPct");
  const cashCouponPct = getVal("cashCouponPct");
  const pikRatePct = getVal("pikRatePct");
  const originationFeePct = getVal("originationFeePct");
  const eotFeePct = getVal("eotFeePct");
  const eotFeeAmount = getVal("eotFeeAmount");
  const effectiveYieldPct = getVal("effectiveYieldPct");
  const termMonths = getVal("termMonths");
  const ioMonths = getVal("ioMonths");
  const amortMonths = getVal("amortMonths");
  const monthlyIoInterest = getVal("monthlyIoInterest");
  const monthlyAmortPrincipal = getVal("monthlyAmortPrincipal");
  const warrantCoveragePct = getVal("warrantCoveragePct");
  const warrantValue = getVal("warrantValue");
  const warrantStrikePrice = getVal("warrantStrikePrice");
  const warrantShares = getVal("warrantShares");
  const fullyDilutedShares = getVal("fullyDilutedShares");
  const warrantDilutionPct = getVal("warrantDilutionPct");
  const unrestrictedCash = getVal("unrestrictedCash");
  const monthlyNetBurn = getVal("monthlyNetBurn");
  const cashRunwayMonths = getVal("cashRunwayMonths");
  const minCashCovenant = getVal("minCashCovenant");
  const minArrCovenant = getVal("minArrCovenant");
  const cashToDebtX = getVal("cashToDebtX");

  const primarySheet =
    getRef("totalCommitment")?.sheet ??
    getRef("drawnPrincipal")?.sheet ??
    getRef("warrantCoveragePct")?.sheet ??
    tranches[0]?.refs?.commitment?.sheet ??
    "Venture_Debt";

  // ── 1. FACILITY SIZING, UTILIZATION & LTV / ARR LEVERAGE PROOFS ──
  if (totalCommitment !== undefined && totalCommitment <= 0) {
    addCheck({
      id: "VDEBT-COMMIT-NONPOS",
      kind: "VDEBT_SIZING_LTV",
      sheetName: getRef("totalCommitment")?.sheet ?? primarySheet,
      category: "Facility Sizing & Leverage",
      title: "Total Facility Commitment Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: totalCommitment,
      variance: totalCommitment,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Facility Commitment (${formatVdebtMoney(totalCommitment, currency)}) is <= 0.`,
      refs: collectRefs("totalCommitment"),
    });
  }
  if (drawnPrincipal !== undefined && drawnPrincipal < 0) {
    addCheck({
      id: "VDEBT-DRAWN-NEG",
      kind: "VDEBT_SIZING_LTV",
      sheetName: getRef("drawnPrincipal")?.sheet ?? primarySheet,
      category: "Facility Sizing & Leverage",
      title: "Drawn Principal Cannot Be Negative",
      expectedValue: 0,
      actualValue: drawnPrincipal,
      variance: drawnPrincipal,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Drawn Principal (${formatVdebtMoney(drawnPrincipal, currency)}) is negative.`,
      refs: collectRefs("drawnPrincipal"),
    });
  }
  if (undrawnAvailability !== undefined && undrawnAvailability < 0) {
    addCheck({
      id: "VDEBT-UNDRAWN-NEG",
      kind: "VDEBT_SIZING_LTV",
      sheetName: getRef("undrawnAvailability")?.sheet ?? primarySheet,
      category: "Facility Sizing & Leverage",
      title: "Undrawn Availability Cannot Be Negative",
      expectedValue: 0,
      actualValue: undrawnAvailability,
      variance: undrawnAvailability,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Undrawn Availability (${formatVdebtMoney(undrawnAvailability, currency)}) is negative — over-draw breach!`,
      refs: collectRefs("undrawnAvailability"),
    });
  }
  if (totalCommitment !== undefined && drawnPrincipal !== undefined && undrawnAvailability !== undefined) {
    const expCommit = drawnPrincipal + undrawnAvailability;
    const variance = totalCommitment - expCommit;
    addCheck({
      id: "VDEBT-COMMIT-BRIDGE",
      kind: "VDEBT_SIZING_LTV",
      sheetName: getRef("totalCommitment")?.sheet ?? primarySheet,
      category: "Facility Sizing & Leverage",
      title: "Facility Commitment Bridge (Drawn Principal + Undrawn Availability = Total Commitment)",
      expectedValue: expCommit,
      actualValue: totalCommitment,
      variance,
      unit: "MONEY",
      currency,
      status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
      detail: `Drawn (${formatVdebtMoney(drawnPrincipal, currency)}) + Undrawn (${formatVdebtMoney(undrawnAvailability, currency)}) = ${formatVdebtMoney(expCommit, currency)} vs Total Commitment ${formatVdebtMoney(totalCommitment, currency)}.`,
      refs: collectRefs("drawnPrincipal", "undrawnAvailability", "totalCommitment"),
    });
  }

  let effUtilPct = utilizationPct;
  if (totalCommitment !== undefined && totalCommitment > 0 && drawnPrincipal !== undefined) {
    const expUtil = (drawnPrincipal / totalCommitment) * 100;
    effUtilPct = effUtilPct ?? expUtil;
    if (utilizationPct !== undefined) {
      const variance = utilizationPct - expUtil;
      addCheck({
        id: "VDEBT-UTIL-PROOF",
        kind: "VDEBT_SIZING_LTV",
        sheetName: getRef("utilizationPct")?.sheet ?? primarySheet,
        category: "Facility Sizing & Leverage",
        title: "Facility Utilization Proof (Drawn Principal / Total Commitment)",
        expectedValue: expUtil,
        actualValue: utilizationPct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.2 ? "PASS" : "FAIL",
        detail: `Drawn / Commitment = ${expUtil.toFixed(2)}% vs Reported ${utilizationPct.toFixed(2)}%.`,
        refs: collectRefs("drawnPrincipal", "totalCommitment", "utilizationPct"),
      });
    }
  }

  if (enterpriseValue !== undefined && enterpriseValue <= 0) {
    addCheck({
      id: "VDEBT-EV-NONPOS",
      kind: "VDEBT_SIZING_LTV",
      sheetName: getRef("enterpriseValue")?.sheet ?? primarySheet,
      category: "Facility Sizing & Leverage",
      title: "Post-Money Enterprise Value Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: enterpriseValue,
      variance: enterpriseValue,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Enterprise Value (${formatVdebtMoney(enterpriseValue, currency)}) is <= 0 — LTV ratio cannot be certified.`,
      refs: collectRefs("enterpriseValue"),
    });
  }
  const debtSizingBasis = drawnPrincipal ?? totalCommitment;
  const usedDebtBases = new Set<"drawn" | "commitment">();
  let effLtvPct = ltvPct;
  if (debtSizingBasis !== undefined && enterpriseValue !== undefined && enterpriseValue > 0) {
    const expLtvDrawn = drawnPrincipal !== undefined ? (drawnPrincipal / enterpriseValue) * 100 : undefined;
    const expLtvCommit = totalCommitment !== undefined ? (totalCommitment / enterpriseValue) * 100 : undefined;
    let bestExpLtv: number;
    if (ltvPct !== undefined && expLtvDrawn !== undefined && expLtvCommit !== undefined) {
      if (Math.abs(ltvPct - expLtvCommit) < Math.abs(ltvPct - expLtvDrawn)) {
        bestExpLtv = expLtvCommit;
        if (Math.abs(expLtvCommit - expLtvDrawn) > 0.5) usedDebtBases.add("commitment");
      } else {
        bestExpLtv = expLtvDrawn;
        if (Math.abs(expLtvCommit - expLtvDrawn) > 0.5) usedDebtBases.add("drawn");
      }
    } else {
      bestExpLtv = (expLtvDrawn ?? expLtvCommit)!;
    }
    effLtvPct = effLtvPct ?? bestExpLtv;
    if (ltvPct !== undefined) {
      const variance = ltvPct - bestExpLtv;
      addCheck({
        id: "VDEBT-LTV-PROOF",
        kind: "VDEBT_SIZING_LTV",
        sheetName: getRef("ltvPct")?.sheet ?? primarySheet,
        category: "Facility Sizing & Leverage",
        title: "Loan-to-Enterprise-Value (LTV %) Proof (Debt / Post-Money EV)",
        expectedValue: bestExpLtv,
        actualValue: ltvPct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.25 ? "PASS" : "FAIL",
        detail: `Debt / Post-Money EV = ${bestExpLtv.toFixed(2)}% vs Reported ${ltvPct.toFixed(2)}%.`,
        refs: collectRefs("drawnPrincipal", "totalCommitment", "enterpriseValue", "ltvPct"),
      });
    }
  }
  if (effLtvPct !== undefined) {
    const isFail = effLtvPct > 40 || effLtvPct < 0;
    const isWarn = !isFail && effLtvPct > maxLtvPct;
    const effCap = effLtvPct > 40 ? Math.min(maxLtvPct, 40) : effLtvPct < 0 ? 0 : maxLtvPct;
    addCheck({
      id: "VDEBT-LTV-GATE",
      kind: "VDEBT_SIZING_LTV",
      sheetName: getRef("ltvPct")?.sheet ?? getRef("enterpriseValue")?.sheet ?? primarySheet,
      category: "Facility Sizing & Leverage",
      title: `Venture Debt LTV Underwriting Gate (<= ${maxLtvPct.toFixed(0)}%, non-overridable FAIL > 40%)`,
      expectedValue: effCap,
      actualValue: effLtvPct,
      variance: effLtvPct - effCap,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `LTV BREACH: Venture Debt LTV (${effLtvPct.toFixed(2)}%) exceeds 40% institutional equity-cushion ceiling!`
        : isWarn
          ? `WATCH: Venture Debt LTV (${effLtvPct.toFixed(2)}%) exceeds ${maxLtvPct.toFixed(0)}% target.`
          : `PASS: Venture Debt LTV (${effLtvPct.toFixed(2)}%) maintains strong equity cushion (<= ${maxLtvPct.toFixed(0)}%).`,
      refs: collectRefs("ltvPct", "drawnPrincipal", "enterpriseValue"),
    });
  }

  if (arr !== undefined && arr <= 0) {
    addCheck({
      id: "VDEBT-ARR-NONPOS",
      kind: "VDEBT_SIZING_LTV",
      sheetName: getRef("arr")?.sheet ?? primarySheet,
      category: "Facility Sizing & Leverage",
      title: "Annual Recurring Revenue (ARR) Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: arr,
      variance: arr,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Reported ARR (${formatVdebtMoney(arr, currency)}) is <= 0.`,
      refs: collectRefs("arr"),
    });
  }
  let effDebtToArrX = debtToArrX;
  if (debtSizingBasis !== undefined && arr !== undefined && arr > 0) {
    const expDrawnX = drawnPrincipal !== undefined ? drawnPrincipal / arr : undefined;
    const expCommitX = totalCommitment !== undefined ? totalCommitment / arr : undefined;
    let bestExpX: number;
    if (debtToArrX !== undefined && expDrawnX !== undefined && expCommitX !== undefined) {
      if (Math.abs(debtToArrX - expCommitX) < Math.abs(debtToArrX - expDrawnX)) {
        bestExpX = expCommitX;
        if (Math.abs(expCommitX - expDrawnX) > 0.05) usedDebtBases.add("commitment");
      } else {
        bestExpX = expDrawnX;
        if (Math.abs(expCommitX - expDrawnX) > 0.05) usedDebtBases.add("drawn");
      }
    } else {
      bestExpX = (expDrawnX ?? expCommitX)!;
    }
    effDebtToArrX = effDebtToArrX ?? bestExpX;
    if (debtToArrX !== undefined) {
      const variance = debtToArrX - bestExpX;
      addCheck({
        id: "VDEBT-DEBT-ARR-PROOF",
        kind: "VDEBT_SIZING_LTV",
        sheetName: getRef("debtToArrX")?.sheet ?? primarySheet,
        category: "Facility Sizing & Leverage",
        title: "Debt-to-ARR Multiple Proof (Debt / ARR)",
        expectedValue: bestExpX,
        actualValue: debtToArrX,
        variance,
        unit: "X",
        currency,
        status: Math.abs(variance) <= 0.03 ? "PASS" : "FAIL",
        detail: `Debt / ARR = ${bestExpX.toFixed(2)}x vs Reported ${debtToArrX.toFixed(2)}x.`,
        refs: collectRefs("drawnPrincipal", "totalCommitment", "arr", "debtToArrX"),
      });
    }
  }
  if (effDebtToArrX !== undefined) {
    const isFail = effDebtToArrX > 2.0 || effDebtToArrX < 0;
    const isWarn = !isFail && effDebtToArrX > maxDebtToArrX;
    const effCap = effDebtToArrX > 2.0 ? Math.min(maxDebtToArrX, 2.0) : effDebtToArrX < 0 ? 0 : maxDebtToArrX;
    addCheck({
      id: "VDEBT-DEBT-ARR-GATE",
      kind: "VDEBT_SIZING_LTV",
      sheetName: getRef("debtToArrX")?.sheet ?? getRef("arr")?.sheet ?? primarySheet,
      category: "Facility Sizing & Leverage",
      title: `Debt-to-ARR Leverage Gate (<= ${maxDebtToArrX.toFixed(2)}x, non-overridable FAIL > 2.00x)`,
      expectedValue: effCap,
      actualValue: effDebtToArrX,
      variance: effDebtToArrX - effCap,
      unit: "X",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `ARR LEVERAGE BREACH: Debt/ARR (${effDebtToArrX.toFixed(2)}x) exceeds 2.00x institutional venture-debt ceiling!`
        : isWarn
          ? `WATCH: Debt/ARR (${effDebtToArrX.toFixed(2)}x) exceeds ${maxDebtToArrX.toFixed(2)}x guideline.`
          : `PASS: Debt/ARR (${effDebtToArrX.toFixed(2)}x) is well within ${maxDebtToArrX.toFixed(2)}x underwriting limit.`,
      refs: collectRefs("debtToArrX", "drawnPrincipal", "arr"),
    });
  }

  let effDebtToRoundPct = debtToLastRoundPct;
  if (debtSizingBasis !== undefined && lastEquityRound !== undefined && lastEquityRound > 0) {
    const expRoundDrawn = drawnPrincipal !== undefined ? (drawnPrincipal / lastEquityRound) * 100 : undefined;
    const expRoundCommit = totalCommitment !== undefined ? (totalCommitment / lastEquityRound) * 100 : undefined;
    const expPct =
      debtToLastRoundPct !== undefined && expRoundDrawn !== undefined && expRoundCommit !== undefined
        ? Math.abs(debtToLastRoundPct - expRoundCommit) < Math.abs(debtToLastRoundPct - expRoundDrawn)
          ? expRoundCommit
          : expRoundDrawn
        : (expRoundDrawn ?? expRoundCommit)!;
    if (debtToLastRoundPct !== undefined && expRoundDrawn !== undefined && expRoundCommit !== undefined && Math.abs(expRoundCommit - expRoundDrawn) > 0.5) {
      usedDebtBases.add(expPct === expRoundCommit ? "commitment" : "drawn");
    }
    effDebtToRoundPct = effDebtToRoundPct ?? expPct;
    if (debtToLastRoundPct !== undefined) {
      const variance = debtToLastRoundPct - expPct;
      addCheck({
        id: "VDEBT-LAST-ROUND-PROOF",
        kind: "VDEBT_SIZING_LTV",
        sheetName: getRef("debtToLastRoundPct")?.sheet ?? primarySheet,
        category: "Facility Sizing & Leverage",
        title: "Debt-to-Last-Equity-Round Ratio Proof (Debt / Last Priced Round)",
        expectedValue: expPct,
        actualValue: debtToLastRoundPct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.3 ? "PASS" : "FAIL",
        detail: `Debt / Last Equity Round = ${expPct.toFixed(2)}% vs Reported ${debtToLastRoundPct.toFixed(2)}%.`,
        refs: collectRefs("drawnPrincipal", "totalCommitment", "lastEquityRound", "debtToLastRoundPct"),
      });
    }
  }
  if (usedDebtBases.size > 1) {
    warnings.push("Mixed debt sizing basis detected across headline ratios (both Drawn Principal and Total Facility Commitment bases were used); standardize on a single basis for IC reporting.");
  }
  if (effDebtToRoundPct !== undefined && (effDebtToRoundPct > 35 || effDebtToRoundPct < 0)) {
    const isFail = effDebtToRoundPct > 60 || effDebtToRoundPct < 0;
    addCheck({
      id: "VDEBT-LAST-ROUND-GATE",
      kind: "VDEBT_SIZING_LTV",
      sheetName: getRef("debtToLastRoundPct")?.sheet ?? getRef("lastEquityRound")?.sheet ?? primarySheet,
      category: "Facility Sizing & Leverage",
      title: "SVB / Hercules Sizing Discipline (Debt <= 35% of Last Equity Round, FAIL > 60%)",
      expectedValue: isFail ? 60 : 35,
      actualValue: effDebtToRoundPct,
      variance: effDebtToRoundPct - (isFail ? 60 : 35),
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : "WARNING",
      detail: `Debt-to-Last-Equity-Round (${effDebtToRoundPct.toFixed(2)}%) exceeds standard venture debt sizing discipline.`,
      refs: collectRefs("debtToLastRoundPct", "lastEquityRound", "drawnPrincipal"),
    });
  }

  // ── 2. PRICING, EOT FINAL PAYMENT FEE & EFFECTIVE YIELD PROOFS ──
  // RT146-10: Explicit non-negativity guards across all pricing, fee, amortization & covenant fields!
  const negRateChecks: Array<[FieldKey, string, string]> = [
    ["baseRatePct", "VDEBT-BASE-RATE-NEG", "Base Rate (%)"],
    ["baseRateFloorPct", "VDEBT-BASE-FLOOR-NEG", "Base Rate Floor (%)"],
    ["cashMarginPct", "VDEBT-MARGIN-NEG", "Cash Credit Margin (%)"],
    ["cashCouponPct", "VDEBT-COUPON-NEG", "Cash Coupon Rate (%)"],
    ["pikRatePct", "VDEBT-PIK-NEG", "PIK Interest Rate (%)"],
    ["originationFeePct", "VDEBT-ORIG-FEE-NEG", "Origination / OID Fee (%)"],
    ["eotFeePct", "VDEBT-EOT-PCT-NEG", "End-of-Term (EOT) Exit Fee Rate (%)"],
    ["effectiveYieldPct", "VDEBT-EFF-YIELD-NEG", "Effective All-In Yield (%)"],
  ];
  for (const [fk, cid, label] of negRateChecks) {
    const val = getVal(fk);
    if (val !== undefined && val < 0) {
      addCheck({
        id: cid,
        kind: "VDEBT_PRICING_EOT",
        sheetName: getRef(fk)?.sheet ?? primarySheet,
        category: "Pricing, EOT Fee & Effective Yield",
        title: `${label} Cannot Be Negative`,
        expectedValue: 0,
        actualValue: val,
        variance: val,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `${label} (${val.toFixed(2)}%) is negative.`,
        refs: collectRefs(fk),
      });
    }
  }
  if (amortMonths !== undefined && amortMonths < 0) {
    addCheck({
      id: "VDEBT-AMORT-NEG",
      kind: "VDEBT_PRICING_EOT",
      sheetName: getRef("amortMonths")?.sheet ?? primarySheet,
      category: "Pricing, EOT Fee & Effective Yield",
      title: "Amortization Period (Months) Cannot Be Negative",
      expectedValue: 0,
      actualValue: amortMonths,
      variance: amortMonths,
      unit: "MONTHS",
      currency,
      status: "FAIL",
      detail: `Amortization Period (${amortMonths.toFixed(1)} mos) is negative.`,
      refs: collectRefs("amortMonths"),
    });
  }

  if (baseRatePct !== undefined && cashMarginPct !== undefined && cashCouponPct !== undefined) {
    const effBase = baseRateFloorPct !== undefined ? Math.max(baseRatePct, baseRateFloorPct) : baseRatePct;
    const expCoupon = effBase + cashMarginPct;
    const variance = cashCouponPct - expCoupon;
    addCheck({
      id: "VDEBT-COUPON-BRIDGE",
      kind: "VDEBT_PRICING_EOT",
      sheetName: getRef("cashCouponPct")?.sheet ?? primarySheet,
      category: "Pricing, EOT Fee & Effective Yield",
      title: "Floating Cash Coupon Proof (max(Base Rate, Floor) + Cash Margin)",
      expectedValue: expCoupon,
      actualValue: cashCouponPct,
      variance,
      unit: "PCT",
      currency,
      status: Math.abs(variance) <= 0.1 ? "PASS" : "FAIL",
      detail: `Effective Base (${effBase.toFixed(2)}%) + Margin (${cashMarginPct.toFixed(2)}%) = ${expCoupon.toFixed(2)}% vs Reported Cash Coupon ${cashCouponPct.toFixed(2)}%.`,
      refs: collectRefs("baseRatePct", "baseRateFloorPct", "cashMarginPct", "cashCouponPct"),
    });
  }

  if (eotFeePct !== undefined && eotFeeAmount !== undefined && (drawnPrincipal !== undefined || totalCommitment !== undefined)) {
    const expEotDrawn = drawnPrincipal !== undefined ? drawnPrincipal * (eotFeePct / 100) : undefined;
    const expEotCommit = totalCommitment !== undefined ? totalCommitment * (eotFeePct / 100) : undefined;
    const bestEot =
      expEotDrawn !== undefined && expEotCommit !== undefined
        ? Math.abs(eotFeeAmount - expEotCommit) < Math.abs(eotFeeAmount - expEotDrawn)
          ? expEotCommit
          : expEotDrawn
        : (expEotDrawn ?? expEotCommit)!;
    const variance = eotFeeAmount - bestEot;
    const eotTol = Math.max(moneyTol, Math.abs(bestEot) * 0.01);
    addCheck({
      id: "VDEBT-EOT-FEE-PROOF",
      kind: "VDEBT_PRICING_EOT",
      sheetName: getRef("eotFeeAmount")?.sheet ?? primarySheet,
      category: "Pricing, EOT Fee & Effective Yield",
      title: "End-of-Term (EOT) Final Payment Fee Proof (Principal × EOT Fee %)",
      expectedValue: bestEot,
      actualValue: eotFeeAmount,
      variance,
      unit: "MONEY",
      currency,
      status: Math.abs(variance) <= eotTol ? "PASS" : "FAIL",
      detail: `Expected EOT Exit Fee (${eotFeePct.toFixed(2)}%) = ${formatVdebtMoney(bestEot, currency)} vs Reported ${formatVdebtMoney(eotFeeAmount, currency)}.`,
      refs: collectRefs("drawnPrincipal", "totalCommitment", "eotFeePct", "eotFeeAmount"),
    });
  }

  if (termMonths !== undefined && termMonths <= 0) {
    addCheck({
      id: "VDEBT-TERM-NONPOS",
      kind: "VDEBT_PRICING_EOT",
      sheetName: getRef("termMonths")?.sheet ?? primarySheet,
      category: "Pricing, EOT Fee & Effective Yield",
      title: "Facility Term (Months) Must Be Strictly Positive",
      expectedValue: 12,
      actualValue: termMonths,
      variance: termMonths,
      unit: "MONTHS",
      currency,
      status: "FAIL",
      detail: `Facility Term (${termMonths.toFixed(1)} mos) is <= 0.`,
      refs: collectRefs("termMonths"),
    });
  }
  if (ioMonths !== undefined && termMonths !== undefined && termMonths > 0) {
    const passIo = ioMonths >= 0 && ioMonths <= termMonths;
    addCheck({
      id: "VDEBT-IO-LE-TERM",
      kind: "VDEBT_PRICING_EOT",
      sheetName: getRef("ioMonths")?.sheet ?? primarySheet,
      category: "Pricing, EOT Fee & Effective Yield",
      title: "Interest-Only (IO) Period Bounds (0 <= IO Period <= Total Term)",
      expectedValue: termMonths,
      actualValue: ioMonths,
      variance: ioMonths - termMonths,
      unit: "MONTHS",
      currency,
      status: passIo ? "PASS" : "FAIL",
      detail: passIo
        ? `PASS: IO Period (${ioMonths.toFixed(1)} mos) <= Total Term (${termMonths.toFixed(1)} mos).`
        : `VIOLATION: IO Period (${ioMonths.toFixed(1)} mos) exceeds Total Term (${termMonths.toFixed(1)} mos) or is negative!`,
      refs: collectRefs("ioMonths", "termMonths"),
    });
    if (amortMonths !== undefined) {
      const expAmort = termMonths - ioMonths;
      const variance = amortMonths - expAmort;
      addCheck({
        id: "VDEBT-AMORT-PERIOD-BRIDGE",
        kind: "VDEBT_PRICING_EOT",
        sheetName: getRef("amortMonths")?.sheet ?? primarySheet,
        category: "Pricing, EOT Fee & Effective Yield",
        title: "Amortization Schedule Bridge (Total Term − IO Period = Amortization Months)",
        expectedValue: expAmort,
        actualValue: amortMonths,
        variance,
        unit: "MONTHS",
        currency,
        status: Math.abs(variance) <= 0.1 ? "PASS" : "FAIL",
        detail: `Total Term (${termMonths.toFixed(1)}m) − IO (${ioMonths.toFixed(1)}m) = ${expAmort.toFixed(1)}m vs Reported Amortization ${amortMonths.toFixed(1)}m.`,
        refs: collectRefs("termMonths", "ioMonths", "amortMonths"),
      });
    }
  }

  if (effectiveYieldPct !== undefined && cashCouponPct !== undefined && termMonths !== undefined && termMonths > 0) {
    const yrs = termMonths / 12;
    const pik = Math.max(0, pikRatePct ?? 0);
    const upfront = Math.max(0, originationFeePct ?? 0);
    const eot = Math.max(0, eotFeePct ?? 0);
    // Simple annualization over full term AND over weighted-average life (WAL = (IO + 0.5*Amort)/12)
    const expYieldFull = cashCouponPct + pik + (upfront + eot) / yrs;
    const walYrs =
      ioMonths !== undefined && ioMonths >= 0 && ioMonths < termMonths
        ? Math.max(0.5, (ioMonths + 0.5 * (termMonths - ioMonths)) / 12)
        : yrs;
    const expYieldWal = cashCouponPct + pik + (upfront + eot) / walYrs;
    const loYield = Math.min(expYieldFull, expYieldWal);
    const hiYield = Math.max(expYieldFull, expYieldWal);
    // RT146-10: Tight institutional band [lo - 0.35%, hi + 0.75%] so omitted EOT/origination fees are caught!
    const inBand = effectiveYieldPct >= loYield - 0.35 && effectiveYieldPct <= hiYield + 0.75;
    const closest = Math.abs(effectiveYieldPct - expYieldWal) < Math.abs(effectiveYieldPct - expYieldFull) ? expYieldWal : expYieldFull;
    addCheck({
      id: "VDEBT-EFF-YIELD-PROOF",
      kind: "VDEBT_PRICING_EOT",
      sheetName: getRef("effectiveYieldPct")?.sheet ?? primarySheet,
      category: "Pricing, EOT Fee & Effective Yield",
      title: "All-In Effective Debt Yield Proof (Cash Coupon + PIK + Amortized Upfront & EOT Fees)",
      expectedValue: closest,
      actualValue: effectiveYieldPct,
      variance: effectiveYieldPct - closest,
      unit: "PCT",
      currency,
      status: inBand ? "PASS" : "FAIL",
      detail: `Implied All-In Yield band [${loYield.toFixed(2)}%, ${hiYield.toFixed(2)}%] (full-term / WAL) vs Reported Effective Yield ${effectiveYieldPct.toFixed(2)}%.`,
      refs: collectRefs("cashCouponPct", "pikRatePct", "originationFeePct", "eotFeePct", "termMonths", "ioMonths", "effectiveYieldPct"),
    });
  }

  // RT146-12: Validate debt-service proofs for drawnPrincipal >= 0 (including 0-drawn facilities reporting bogus non-zero payments!)
  if (drawnPrincipal !== undefined && drawnPrincipal >= 0 && cashCouponPct !== undefined && monthlyIoInterest !== undefined) {
    const expIoInt = (drawnPrincipal * (cashCouponPct / 100)) / 12;
    const variance = monthlyIoInterest - expIoInt;
    const pmtTol = Math.max(250, Math.abs(expIoInt) * 0.02);
    addCheck({
      id: "VDEBT-MONTHLY-IO-PROOF",
      kind: "VDEBT_PRICING_EOT",
      sheetName: getRef("monthlyIoInterest")?.sheet ?? primarySheet,
      category: "Pricing, EOT Fee & Effective Yield",
      title: "Monthly Interest-Only Payment Proof (Drawn Principal × Cash Coupon / 12)",
      expectedValue: expIoInt,
      actualValue: monthlyIoInterest,
      variance,
      unit: "MONEY",
      currency,
      status: Math.abs(variance) <= pmtTol ? "PASS" : "FAIL",
      detail: `Expected Monthly IO Interest = ${formatVdebtMoney(expIoInt, currency)} vs Reported ${formatVdebtMoney(monthlyIoInterest, currency)}.`,
      refs: collectRefs("drawnPrincipal", "cashCouponPct", "monthlyIoInterest"),
    });
  }

  const effAmortMonths = amortMonths ?? (termMonths !== undefined && ioMonths !== undefined ? termMonths - ioMonths : undefined);
  if (drawnPrincipal !== undefined && drawnPrincipal >= 0 && effAmortMonths !== undefined && effAmortMonths > 0 && monthlyAmortPrincipal !== undefined) {
    const expPrin = drawnPrincipal / effAmortMonths;
    const variance = monthlyAmortPrincipal - expPrin;
    const pmtTol = Math.max(250, Math.abs(expPrin) * 0.02);
    addCheck({
      id: "VDEBT-MONTHLY-AMORT-PROOF",
      kind: "VDEBT_PRICING_EOT",
      sheetName: getRef("monthlyAmortPrincipal")?.sheet ?? primarySheet,
      category: "Pricing, EOT Fee & Effective Yield",
      title: "Monthly Amortizing Principal Payment Proof (Drawn Principal / Amortization Months)",
      expectedValue: expPrin,
      actualValue: monthlyAmortPrincipal,
      variance,
      unit: "MONEY",
      currency,
      status: Math.abs(variance) <= pmtTol ? "PASS" : "FAIL",
      detail: `Expected Monthly Amortizing Principal = ${formatVdebtMoney(expPrin, currency)} vs Reported ${formatVdebtMoney(monthlyAmortPrincipal, currency)}.`,
      refs: collectRefs("drawnPrincipal", "amortMonths", "monthlyAmortPrincipal"),
    });
  }

  // ── 3. WARRANT COVERAGE, WARRANT SHARES & EQUITY DILUTION PROOFS ──
  if (warrantCoveragePct !== undefined && (warrantCoveragePct < 0 || warrantCoveragePct > 25)) {
    addCheck({
      id: "VDEBT-WARRANT-COV-BOUNDS",
      kind: "VDEBT_WARRANT_DILUTION",
      sheetName: getRef("warrantCoveragePct")?.sheet ?? primarySheet,
      category: "Warrant Coverage & Equity Dilution",
      title: "Warrant Coverage Sanity Gate [0%..25%]",
      expectedValue: warrantCoveragePct < 0 ? 0 : 25,
      actualValue: warrantCoveragePct,
      variance: warrantCoveragePct - (warrantCoveragePct < 0 ? 0 : 25),
      unit: "PCT",
      currency,
      status: "FAIL",
      detail: `Reported Warrant Coverage (${warrantCoveragePct.toFixed(2)}%) is outside institutional venture-debt bounds [0%, 25%].`,
      refs: collectRefs("warrantCoveragePct"),
    });
  }

  let effWarrantVal = warrantValue;
  if (warrantCoveragePct !== undefined && (totalCommitment !== undefined || drawnPrincipal !== undefined)) {
    const expWCommit = totalCommitment !== undefined ? totalCommitment * (warrantCoveragePct / 100) : undefined;
    const expWDrawn = drawnPrincipal !== undefined ? drawnPrincipal * (warrantCoveragePct / 100) : undefined;
    const bestW =
      warrantValue !== undefined && expWCommit !== undefined && expWDrawn !== undefined
        ? Math.abs(warrantValue - expWDrawn) < Math.abs(warrantValue - expWCommit)
          ? expWDrawn
          : expWCommit
        : (expWCommit ?? expWDrawn)!;
    effWarrantVal = effWarrantVal ?? bestW;
    if (warrantValue !== undefined) {
      const variance = warrantValue - bestW;
      const wTol = Math.max(moneyTol, Math.abs(bestW) * 0.01);
      addCheck({
        id: "VDEBT-WARRANT-VALUE-PROOF",
        kind: "VDEBT_WARRANT_DILUTION",
        sheetName: getRef("warrantValue")?.sheet ?? primarySheet,
        category: "Warrant Coverage & Equity Dilution",
        title: "Warrant Dollar Value Proof (Facility Basis × Warrant Coverage %)",
        expectedValue: bestW,
        actualValue: warrantValue,
        variance,
        unit: "MONEY",
        currency,
        status: Math.abs(variance) <= wTol ? "PASS" : "FAIL",
        detail: `Expected Warrant Value (${warrantCoveragePct.toFixed(2)}%) = ${formatVdebtMoney(bestW, currency)} vs Reported ${formatVdebtMoney(warrantValue, currency)}.`,
        refs: collectRefs("totalCommitment", "drawnPrincipal", "warrantCoveragePct", "warrantValue"),
      });
    }
  }

  if (warrantStrikePrice !== undefined && warrantStrikePrice <= 0) {
    addCheck({
      id: "VDEBT-STRIKE-NONPOS",
      kind: "VDEBT_WARRANT_DILUTION",
      sheetName: getRef("warrantStrikePrice")?.sheet ?? primarySheet,
      category: "Warrant Coverage & Equity Dilution",
      title: "Warrant Exercise (Strike) Price Must Be Strictly Positive",
      expectedValue: 0.01,
      actualValue: warrantStrikePrice,
      variance: warrantStrikePrice,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Warrant Strike Price (${formatVdebtMoney(warrantStrikePrice, currency)}) is <= 0.`,
      refs: collectRefs("warrantStrikePrice"),
    });
  }

  let effWarrantShares = warrantShares;
  if (effWarrantVal !== undefined && warrantStrikePrice !== undefined && warrantStrikePrice > 0) {
    const expShares = effWarrantVal / warrantStrikePrice;
    effWarrantShares = effWarrantShares ?? expShares;
    if (warrantShares !== undefined) {
      const variance = warrantShares - expShares;
      const shTol = Math.max(10, Math.abs(expShares) * 0.005);
      addCheck({
        id: "VDEBT-WARRANT-SHARES-PROOF",
        kind: "VDEBT_WARRANT_DILUTION",
        sheetName: getRef("warrantShares")?.sheet ?? primarySheet,
        category: "Warrant Coverage & Equity Dilution",
        title: "Warrant Shares Proof (Warrant Dollar Value / Warrant Strike Price)",
        expectedValue: expShares,
        actualValue: warrantShares,
        variance,
        unit: "SHARES",
        currency,
        status: Math.abs(variance) <= shTol ? "PASS" : "FAIL",
        detail: `Warrant Value (${formatVdebtMoney(effWarrantVal, currency)}) / Strike (${formatVdebtMoney(warrantStrikePrice, currency)}) = ${Math.round(expShares).toLocaleString("en-US")} shares vs Reported ${Math.round(warrantShares).toLocaleString("en-US")}.`,
        refs: collectRefs("warrantValue", "warrantStrikePrice", "warrantShares"),
      });
    }
  }

  if (fullyDilutedShares !== undefined && fullyDilutedShares <= 0) {
    addCheck({
      id: "VDEBT-FD-SHARES-NONPOS",
      kind: "VDEBT_WARRANT_DILUTION",
      sheetName: getRef("fullyDilutedShares")?.sheet ?? primarySheet,
      category: "Warrant Coverage & Equity Dilution",
      title: "Fully Diluted Shares Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: fullyDilutedShares,
      variance: fullyDilutedShares,
      unit: "SHARES",
      currency,
      status: "FAIL",
      detail: `Fully Diluted Share Count (${fullyDilutedShares}) is <= 0.`,
      refs: collectRefs("fullyDilutedShares"),
    });
  }

  let effDilutionPct = warrantDilutionPct;
  if (effWarrantShares !== undefined && fullyDilutedShares !== undefined && fullyDilutedShares > 0) {
    const expPre = (effWarrantShares / fullyDilutedShares) * 100;
    const expPost = (effWarrantShares / (fullyDilutedShares + effWarrantShares)) * 100;
    const bestDil =
      warrantDilutionPct !== undefined
        ? Math.abs(warrantDilutionPct - expPost) < Math.abs(warrantDilutionPct - expPre)
          ? expPost
          : expPre
        : expPre;
    effDilutionPct = effDilutionPct ?? bestDil;
    if (warrantDilutionPct !== undefined) {
      const variance = warrantDilutionPct - bestDil;
      addCheck({
        id: "VDEBT-WARRANT-DILUTION-PROOF",
        kind: "VDEBT_WARRANT_DILUTION",
        sheetName: getRef("warrantDilutionPct")?.sheet ?? primarySheet,
        category: "Warrant Coverage & Equity Dilution",
        title: "Fully-Diluted Warrant Dilution Proof (Warrant Shares / Fully Diluted Shares)",
        expectedValue: bestDil,
        actualValue: warrantDilutionPct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.05 ? "PASS" : "FAIL",
        detail: `Warrant Dilution = ${bestDil.toFixed(3)}% vs Reported ${warrantDilutionPct.toFixed(3)}%.`,
        refs: collectRefs("warrantShares", "fullyDilutedShares", "warrantDilutionPct"),
      });
    }
  }
  if (effDilutionPct !== undefined) {
    const isFail = effDilutionPct > 5.0 || effDilutionPct < 0;
    const isWarn = !isFail && effDilutionPct > maxWarrantDilutionPct;
    const effCap = effDilutionPct > 5.0 ? Math.min(maxWarrantDilutionPct, 5.0) : effDilutionPct < 0 ? 0 : maxWarrantDilutionPct;
    addCheck({
      id: "VDEBT-WARRANT-DILUTION-GATE",
      kind: "VDEBT_WARRANT_DILUTION",
      sheetName: getRef("warrantDilutionPct")?.sheet ?? getRef("warrantShares")?.sheet ?? primarySheet,
      category: "Warrant Coverage & Equity Dilution",
      title: `Warrant Equity Dilution Discipline Gate (<= ${maxWarrantDilutionPct.toFixed(2)}%, non-overridable FAIL > 5.00%)`,
      expectedValue: effCap,
      actualValue: effDilutionPct,
      variance: effDilutionPct - effCap,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `EXCESSIVE DILUTION BREACH: Warrant Dilution (${effDilutionPct.toFixed(2)}%) exceeds 5.00% cap!`
        : isWarn
          ? `WATCH: Warrant Dilution (${effDilutionPct.toFixed(2)}%) exceeds ${maxWarrantDilutionPct.toFixed(2)}% target.`
          : `PASS: Warrant Dilution (${effDilutionPct.toFixed(2)}%) is within institutional ${maxWarrantDilutionPct.toFixed(2)}% threshold.`,
      refs: collectRefs("warrantDilutionPct", "warrantShares", "fullyDilutedShares"),
    });
  }

  // ── 4. CASH RUNWAY, NET BURN & FINANCIAL COVENANTS ──
  if (minCashCovenant !== undefined && minCashCovenant < 0) {
    addCheck({
      id: "VDEBT-MIN-CASH-NEG",
      kind: "VDEBT_RUNWAY_COVENANT",
      sheetName: getRef("minCashCovenant")?.sheet ?? primarySheet,
      category: "Cash Runway & Covenants",
      title: "Minimum Cash Covenant Floor Cannot Be Negative",
      expectedValue: 0,
      actualValue: minCashCovenant,
      variance: minCashCovenant,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Minimum Cash Covenant (${formatVdebtMoney(minCashCovenant, currency)}) is negative.`,
      refs: collectRefs("minCashCovenant"),
    });
  }
  if (minArrCovenant !== undefined && minArrCovenant < 0) {
    addCheck({
      id: "VDEBT-MIN-ARR-NEG",
      kind: "VDEBT_RUNWAY_COVENANT",
      sheetName: getRef("minArrCovenant")?.sheet ?? primarySheet,
      category: "Cash Runway & Covenants",
      title: "Minimum ARR Covenant Floor Cannot Be Negative",
      expectedValue: 0,
      actualValue: minArrCovenant,
      variance: minArrCovenant,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Minimum ARR Covenant (${formatVdebtMoney(minArrCovenant, currency)}) is negative.`,
      refs: collectRefs("minArrCovenant"),
    });
  }
  if (unrestrictedCash !== undefined && unrestrictedCash < 0) {
    addCheck({
      id: "VDEBT-CASH-NEG",
      kind: "VDEBT_RUNWAY_COVENANT",
      sheetName: getRef("unrestrictedCash")?.sheet ?? primarySheet,
      category: "Cash Runway & Covenants",
      title: "Unrestricted Cash Balance Cannot Be Negative",
      expectedValue: 0,
      actualValue: unrestrictedCash,
      variance: unrestrictedCash,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Unrestricted Cash (${formatVdebtMoney(unrestrictedCash, currency)}) is negative!`,
      refs: collectRefs("unrestrictedCash"),
    });
  }

  // RT146-09: Distinguish cash-flow-positive/breakeven borrowers (monthlyNetBurn <= 0) from cash-burning borrowers!
  let effRunwayMonths = cashRunwayMonths;
  let isCashFlowPositive = false;
  if (monthlyNetBurn !== undefined && monthlyNetBurn <= 0) {
    // Only interpret negative monthlyNetBurn as outflow-signed burn if an explicit finite positive runway is reported matching Cash / |burn|
    const matchesOutflowBurn =
      unrestrictedCash !== undefined &&
      unrestrictedCash >= 0 &&
      monthlyNetBurn < 0 &&
      cashRunwayMonths !== undefined &&
      cashRunwayMonths > 0 &&
      Math.abs(cashRunwayMonths - unrestrictedCash / Math.abs(monthlyNetBurn)) <= Math.max(0.5, (unrestrictedCash / Math.abs(monthlyNetBurn)) * 0.15);
    if (!matchesOutflowBurn) {
      isCashFlowPositive = true;
      warnings.push(`Borrower is cash-flow positive / breakeven (Monthly Net Burn = ${formatVdebtMoney(monthlyNetBurn, currency)}); finite months-to-zero runway distress gate is not applicable.`);
    }
  }
  const burnMag = !isCashFlowPositive && monthlyNetBurn !== undefined ? Math.abs(monthlyNetBurn) : undefined;
  if (unrestrictedCash !== undefined && unrestrictedCash >= 0 && burnMag !== undefined && burnMag > 0) {
    const expRunway = unrestrictedCash / burnMag;
    effRunwayMonths = effRunwayMonths ?? expRunway;
    if (cashRunwayMonths !== undefined) {
      const variance = cashRunwayMonths - expRunway;
      addCheck({
        id: "VDEBT-RUNWAY-PROOF",
        kind: "VDEBT_RUNWAY_COVENANT",
        sheetName: getRef("cashRunwayMonths")?.sheet ?? primarySheet,
        category: "Cash Runway & Covenants",
        title: "Cash Runway Proof (Unrestricted Cash / Monthly Net Burn)",
        expectedValue: expRunway,
        actualValue: cashRunwayMonths,
        variance,
        unit: "MONTHS",
        currency,
        status: Math.abs(variance) <= 0.25 ? "PASS" : "FAIL",
        detail: `Unrestricted Cash (${formatVdebtMoney(unrestrictedCash, currency)}) / Burn (${formatVdebtMoney(burnMag, currency)}/mo) = ${expRunway.toFixed(1)} mos vs Reported ${cashRunwayMonths.toFixed(1)} mos.`,
        refs: collectRefs("unrestrictedCash", "monthlyNetBurn", "cashRunwayMonths"),
      });
    }
  }
  if (!isCashFlowPositive && effRunwayMonths !== undefined) {
    const isFail = effRunwayMonths < 6;
    const isWarn = !isFail && effRunwayMonths < minRunwayMonths;
    const effFloor = isFail ? Math.max(minRunwayMonths, 6) : minRunwayMonths;
    addCheck({
      id: "VDEBT-RUNWAY-GATE",
      kind: "VDEBT_RUNWAY_COVENANT",
      sheetName: getRef("cashRunwayMonths")?.sheet ?? getRef("unrestrictedCash")?.sheet ?? primarySheet,
      category: "Cash Runway & Covenants",
      title: `Cash Runway / Months-to-Zero Gate (>= ${minRunwayMonths.toFixed(0)} mos, non-overridable FAIL < 6 mos)`,
      expectedValue: effFloor,
      actualValue: effRunwayMonths,
      variance: effRunwayMonths - effFloor,
      unit: "MONTHS",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `RUNWAY DISTRESS BREACH: Cash Runway (${effRunwayMonths.toFixed(1)} mos) < 6 months — acute MAC / going-concern default risk!`
        : isWarn
          ? `WATCH: Cash Runway (${effRunwayMonths.toFixed(1)} mos) is below ${minRunwayMonths.toFixed(0)}-month refinancing cushion.`
          : `PASS: Cash Runway (${effRunwayMonths.toFixed(1)} mos) provides strong >= ${minRunwayMonths.toFixed(0)}-month liquidity buffer.`,
      refs: collectRefs("cashRunwayMonths", "unrestrictedCash", "monthlyNetBurn"),
    });
  }

  if (unrestrictedCash !== undefined && minCashCovenant !== undefined) {
    const headroom = unrestrictedCash - minCashCovenant;
    const isFail = headroom < -moneyTol;
    const isWarn = !isFail && minCashCovenant > 0 && headroom < minCashCovenant * 0.2;
    addCheck({
      id: "VDEBT-MIN-CASH-COV",
      kind: "VDEBT_RUNWAY_COVENANT",
      sheetName: getRef("minCashCovenant")?.sheet ?? primarySheet,
      category: "Cash Runway & Covenants",
      title: "Minimum Liquidity / Cash Covenant Compliance (Unrestricted Cash >= Covenant Floor)",
      expectedValue: minCashCovenant,
      actualValue: unrestrictedCash,
      variance: headroom,
      unit: "MONEY",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `COVENANT BREACH: Unrestricted Cash (${formatVdebtMoney(unrestrictedCash, currency)}) fell below Minimum Cash Covenant (${formatVdebtMoney(minCashCovenant, currency)})!`
        : isWarn
          ? `WATCH: Cash covenant headroom is tight (${formatVdebtMoney(headroom, currency)}, < 20% cushion).`
          : `PASS: Unrestricted Cash (${formatVdebtMoney(unrestrictedCash, currency)}) exceeds Minimum Cash Covenant (${formatVdebtMoney(minCashCovenant, currency)}) by ${formatVdebtMoney(headroom, currency)}.`,
      refs: collectRefs("unrestrictedCash", "minCashCovenant"),
    });
  }

  if (arr !== undefined && minArrCovenant !== undefined) {
    const headroom = arr - minArrCovenant;
    const isFail = headroom < -moneyTol;
    const isWarn = !isFail && minArrCovenant > 0 && headroom < minArrCovenant * 0.1;
    addCheck({
      id: "VDEBT-MIN-ARR-COV",
      kind: "VDEBT_RUNWAY_COVENANT",
      sheetName: getRef("minArrCovenant")?.sheet ?? primarySheet,
      category: "Cash Runway & Covenants",
      title: "Minimum ARR Financial Covenant Compliance (ARR >= Covenant Floor)",
      expectedValue: minArrCovenant,
      actualValue: arr,
      variance: headroom,
      unit: "MONEY",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `ARR COVENANT BREACH: ARR (${formatVdebtMoney(arr, currency)}) is below Minimum ARR Covenant (${formatVdebtMoney(minArrCovenant, currency)})!`
        : isWarn
          ? `WATCH: ARR covenant headroom is tight (${formatVdebtMoney(headroom, currency)}, < 10% cushion).`
          : `PASS: ARR (${formatVdebtMoney(arr, currency)}) clears Minimum ARR Covenant (${formatVdebtMoney(minArrCovenant, currency)}) by ${formatVdebtMoney(headroom, currency)}.`,
      refs: collectRefs("arr", "minArrCovenant"),
    });
  }

  let effCashToDebtX = cashToDebtX;
  if (unrestrictedCash !== undefined && drawnPrincipal !== undefined && drawnPrincipal > 0) {
    const expCov = unrestrictedCash / drawnPrincipal;
    effCashToDebtX = effCashToDebtX ?? expCov;
    if (cashToDebtX !== undefined) {
      const variance = cashToDebtX - expCov;
      addCheck({
        id: "VDEBT-CASH-DEBT-PROOF",
        kind: "VDEBT_RUNWAY_COVENANT",
        sheetName: getRef("cashToDebtX")?.sheet ?? primarySheet,
        category: "Cash Runway & Covenants",
        title: "Cash-to-Debt Liquidity Coverage Proof (Unrestricted Cash / Drawn Principal)",
        expectedValue: expCov,
        actualValue: cashToDebtX,
        variance,
        unit: "X",
        currency,
        status: Math.abs(variance) <= 0.03 ? "PASS" : "FAIL",
        detail: `Unrestricted Cash / Drawn Principal = ${expCov.toFixed(2)}x vs Reported ${cashToDebtX.toFixed(2)}x.`,
        refs: collectRefs("unrestrictedCash", "drawnPrincipal", "cashToDebtX"),
      });
    }
  }
  if (effCashToDebtX !== undefined && effCashToDebtX < 0.75) {
    const isFail = effCashToDebtX < 0.35;
    addCheck({
      id: "VDEBT-CASH-DEBT-GATE",
      kind: "VDEBT_RUNWAY_COVENANT",
      sheetName: getRef("cashToDebtX")?.sheet ?? getRef("unrestrictedCash")?.sheet ?? primarySheet,
      category: "Cash Runway & Covenants",
      title: "Cash-to-Debt Coverage Gate (>= 0.75x, FAIL < 0.35x)",
      expectedValue: isFail ? 0.35 : 0.75,
      actualValue: effCashToDebtX,
      variance: effCashToDebtX - (isFail ? 0.35 : 0.75),
      unit: "X",
      currency,
      status: isFail ? "FAIL" : "WARNING",
      detail: `Cash-to-Debt Coverage (${effCashToDebtX.toFixed(2)}x) signals heightened refinancing risk.`,
      refs: collectRefs("cashToDebtX", "unrestrictedCash", "drawnPrincipal"),
    });
  }

  // ── 5. FACILITY TRANCHE DRAW MILESTONE SCHEDULE ──
  let trancheTotalCommitment: number | undefined;
  let trancheTotalDrawn: number | undefined;
  let trancheTotalUndrawn: number | undefined;

  if (tranches.length > 0) {
    const seen = new Set<string>();
    const dupes: string[] = [];
    const dupeRefs: VdebtCellRef[] = [];
    const tableIds = new Set<number>();
    const primaryTableIdx = tranches[0]?.tableIdx ?? 0;
    let sumC = 0;
    let sumD = 0;
    let sumU = 0;
    let hasC = false;
    let hasD = false;
    let hasU = false;

    for (let i = 0; i < tranches.length; i++) {
      const tr = tranches[i]!;
      const tSheet = tr.refs?.commitment?.sheet ?? tr.refs?.drawn?.sheet ?? primarySheet;
      const tIdx = tr.tableIdx ?? 0;
      tableIds.add(tIdx);
      const key = `${tSheet.toLowerCase()}#${tIdx}:${tr.trancheName.toLowerCase().replace(/\s+/g, " ")}`;
      if (seen.has(key)) {
        dupes.push(tr.trancheName);
        const rr = tr.refs?.commitment ?? tr.refs?.drawn;
        if (rr) dupeRefs.push(rr);
      }
      seen.add(key);

      if (tr.commitment !== undefined && tr.commitment <= 0) {
        addCheck({
          id: `VDEBT-TRANCHE-NONPOS-${i + 1}`,
          kind: "VDEBT_TRANCHE_BOOK",
          sheetName: tSheet,
          category: "Facility Tranche Draw Schedule",
          title: `Tranche "${tr.trancheName}" Commitment Must Be Strictly Positive`,
          expectedValue: 1,
          actualValue: tr.commitment,
          variance: tr.commitment,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Tranche "${tr.trancheName}" Commitment (${formatVdebtMoney(tr.commitment, currency)}) is <= 0.`,
          refs: tr.refs?.commitment ? [tr.refs.commitment] : [],
        });
      }
      if (tr.drawn !== undefined && tr.drawn < 0) {
        addCheck({
          id: `VDEBT-TRANCHE-NEG-DRAWN-${i + 1}`,
          kind: "VDEBT_TRANCHE_BOOK",
          sheetName: tSheet,
          category: "Facility Tranche Draw Schedule",
          title: `Tranche "${tr.trancheName}" Drawn Principal Cannot Be Negative`,
          expectedValue: 0,
          actualValue: tr.drawn,
          variance: tr.drawn,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Tranche "${tr.trancheName}" Drawn amount (${formatVdebtMoney(tr.drawn, currency)}) is negative.`,
          refs: tr.refs?.drawn ? [tr.refs.drawn] : [],
        });
      }
      if (tr.undrawn !== undefined && tr.undrawn < 0) {
        addCheck({
          id: `VDEBT-TRANCHE-NEG-UNDRAWN-${i + 1}`,
          kind: "VDEBT_TRANCHE_BOOK",
          sheetName: tSheet,
          category: "Facility Tranche Draw Schedule",
          title: `Tranche "${tr.trancheName}" Undrawn Availability Cannot Be Negative`,
          expectedValue: 0,
          actualValue: tr.undrawn,
          variance: tr.undrawn,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Tranche "${tr.trancheName}" Undrawn amount (${formatVdebtMoney(tr.undrawn, currency)}) is negative.`,
          refs: tr.refs?.undrawn ? [tr.refs.undrawn] : [],
        });
      }
      if (tr.commitment !== undefined && tr.drawn !== undefined && tr.undrawn !== undefined) {
        const expSum = tr.drawn + tr.undrawn;
        const variance = tr.commitment - expSum;
        if (Math.abs(variance) > moneyTol) {
          addCheck({
            id: `VDEBT-TRANCHE-BRIDGE-${i + 1}`,
            kind: "VDEBT_TRANCHE_BOOK",
            sheetName: tSheet,
            category: "Facility Tranche Draw Schedule",
            title: `Tranche "${tr.trancheName}" Bridge (Drawn + Undrawn = Commitment)`,
            expectedValue: expSum,
            actualValue: tr.commitment,
            variance,
            unit: "MONEY",
            currency,
            status: "FAIL",
            detail: `Tranche "${tr.trancheName}": Drawn (${formatVdebtMoney(tr.drawn, currency)}) + Undrawn (${formatVdebtMoney(tr.undrawn, currency)}) = ${formatVdebtMoney(expSum, currency)} != Commitment ${formatVdebtMoney(tr.commitment, currency)}.`,
            refs: [tr.refs?.commitment, tr.refs?.drawn, tr.refs?.undrawn].filter((r): r is VdebtCellRef => r !== undefined),
          });
        }
      }

      if (tIdx === primaryTableIdx) {
        if (tr.commitment !== undefined) { sumC += tr.commitment; hasC = true; }
        if (tr.drawn !== undefined) { sumD += tr.drawn; hasD = true; }
        if (tr.undrawn !== undefined) { sumU += tr.undrawn; hasU = true; }
      }
    }

    if (tableIds.size > 1) {
      warnings.push(`Detected ${tableIds.size} separate tranche schedules; headline tranche totals reflect the primary schedule only to avoid double-counting.`);
    }
    if (dupes.length > 0) {
      addCheck({
        id: "VDEBT-TRANCHE-DUPES",
        kind: "VDEBT_TRANCHE_BOOK",
        sheetName: dupeRefs[0]?.sheet ?? primarySheet,
        category: "Facility Tranche Draw Schedule",
        title: "Duplicate Facility Tranche Names Detected",
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Duplicate tranche rows (${dupes.join(", ")}) risk double-counting facility capacity.`,
        refs: dupeRefs,
      });
    }

    if (hasC) trancheTotalCommitment = sumC;
    if (hasD) trancheTotalDrawn = sumD;
    if (hasU) trancheTotalUndrawn = sumU;

    const hasExplicitMat = options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0;
    for (let ti = 0; ti < trancheFootings.length; ti++) {
      const tf = trancheFootings[ti]!;
      const slice = tranches.slice(tf.start, tf.end);
      const idSuf = trancheFootings.length > 1 ? `-${ti + 1}` : "";
      if (tf.commitment) {
        const sC = slice.reduce((a, t) => a + (t.commitment ?? 0), 0);
        const variance = sC - tf.commitment.value;
        const cTol = hasExplicitMat ? moneyTol : Math.max(1e-3, Math.max(Math.abs(sC), Math.abs(tf.commitment.value)) * 0.001);
        addCheck({
          id: `VDEBT-TRANCHE-FOOT-COMMIT${idSuf}`,
          kind: "VDEBT_TRANCHE_BOOK",
          sheetName: tf.commitment.ref.sheet,
          category: "Facility Tranche Draw Schedule",
          title: `Tranche Schedule Total Commitment Footing${trancheFootings.length > 1 ? ` (${tf.sheet})` : ""}`,
          expectedValue: sC,
          actualValue: tf.commitment.value,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= cTol ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} tranche commitments (${formatVdebtMoney(sC, currency)}) vs Reported Total (${formatVdebtMoney(tf.commitment.value, currency)}).`,
          refs: [tf.commitment.ref],
        });
      }
      if (tf.drawn) {
        const sD = slice.reduce((a, t) => a + (t.drawn ?? 0), 0);
        const variance = sD - tf.drawn.value;
        const dTol = hasExplicitMat ? moneyTol : Math.max(1e-3, Math.max(Math.abs(sD), Math.abs(tf.drawn.value)) * 0.001);
        addCheck({
          id: `VDEBT-TRANCHE-FOOT-DRAWN${idSuf}`,
          kind: "VDEBT_TRANCHE_BOOK",
          sheetName: tf.drawn.ref.sheet,
          category: "Facility Tranche Draw Schedule",
          title: `Tranche Schedule Total Drawn Footing${trancheFootings.length > 1 ? ` (${tf.sheet})` : ""}`,
          expectedValue: sD,
          actualValue: tf.drawn.value,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= dTol ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} drawn tranches (${formatVdebtMoney(sD, currency)}) vs Reported Total (${formatVdebtMoney(tf.drawn.value, currency)}).`,
          refs: [tf.drawn.ref],
        });
      }
      if (tf.undrawn) {
        const sU = slice.reduce((a, t) => a + (t.undrawn ?? 0), 0);
        const variance = sU - tf.undrawn.value;
        const uTol = hasExplicitMat ? moneyTol : Math.max(1e-3, Math.max(Math.abs(sU), Math.abs(tf.undrawn.value)) * 0.001);
        addCheck({
          id: `VDEBT-TRANCHE-FOOT-UNDRAWN${idSuf}`,
          kind: "VDEBT_TRANCHE_BOOK",
          sheetName: tf.undrawn.ref.sheet,
          category: "Facility Tranche Draw Schedule",
          title: `Tranche Schedule Total Undrawn Footing${trancheFootings.length > 1 ? ` (${tf.sheet})` : ""}`,
          expectedValue: sU,
          actualValue: tf.undrawn.value,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= uTol ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} undrawn tranches (${formatVdebtMoney(sU, currency)}) vs Reported Total (${formatVdebtMoney(tf.undrawn.value, currency)}).`,
          refs: [tf.undrawn.ref],
        });
      }
    }

    if (tableIds.size === 1 && hasC && totalCommitment !== undefined) {
      const variance = sumC - totalCommitment;
      addCheck({
        id: "VDEBT-TRANCHE-TO-COMMIT",
        kind: "VDEBT_TRANCHE_BOOK",
        sheetName: getRef("totalCommitment")?.sheet ?? primarySheet,
        category: "Facility Tranche Draw Schedule",
        title: "Tranche Schedule Commitment Reconciliation to Headline Facility Commitment",
        expectedValue: totalCommitment,
        actualValue: sumC,
        variance,
        unit: "MONEY",
        currency,
        status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
        detail: `Tranche Schedule Total (${formatVdebtMoney(sumC, currency)}) vs Headline Facility Commitment (${formatVdebtMoney(totalCommitment, currency)}).`,
        refs: collectRefs("totalCommitment"),
      });
    }
    if (tableIds.size === 1 && hasD && drawnPrincipal !== undefined) {
      const variance = sumD - drawnPrincipal;
      addCheck({
        id: "VDEBT-TRANCHE-TO-DRAWN",
        kind: "VDEBT_TRANCHE_BOOK",
        sheetName: getRef("drawnPrincipal")?.sheet ?? primarySheet,
        category: "Facility Tranche Draw Schedule",
        title: "Tranche Schedule Drawn Reconciliation to Headline Drawn Principal",
        expectedValue: drawnPrincipal,
        actualValue: sumD,
        variance,
        unit: "MONEY",
        currency,
        status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
        detail: `Tranche Schedule Drawn (${formatVdebtMoney(sumD, currency)}) vs Headline Drawn Principal (${formatVdebtMoney(drawnPrincipal, currency)}).`,
        refs: collectRefs("drawnPrincipal"),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const totalChecks = checks.length;

  let vdebtScore = 100;
  if (totalChecks === 0) {
    vdebtScore = 0;
  } else {
    const failPenalty = failCount * Math.max(12, Math.round(65 / Math.max(totalChecks, 1)));
    const warnPenalty = warningCount * 4;
    vdebtScore = Math.max(0, Math.min(100, 100 - failPenalty - warnPenalty));
    const hasCritical = checks.some(
      (c) =>
        c.status === "FAIL" &&
        (c.id === "VDEBT-MIN-CASH-COV" ||
          c.id === "VDEBT-MIN-ARR-COV" ||
          c.id === "VDEBT-RUNWAY-GATE" ||
          c.id === "VDEBT-LTV-GATE" ||
          c.id === "VDEBT-DEBT-ARR-GATE" ||
          c.id === "VDEBT-WARRANT-DILUTION-GATE" ||
          c.id === "VDEBT-IO-LE-TERM" ||
          c.id === "VDEBT-CASH-DEBT-GATE" ||
          c.kind === "VDEBT_EVAL_ERROR"),
    );
    if (hasCritical) vdebtScore = Math.min(vdebtScore, 55);
  }

  const vdebtGrade: VentureDebtMetrics["vdebtGrade"] =
    vdebtScore >= 95 ? "A+" : vdebtScore >= 88 ? "A" : vdebtScore >= 80 ? "B+" : vdebtScore >= 70 ? "B" : vdebtScore >= 58 ? "C" : vdebtScore >= 45 ? "D" : "F";
  const overallStatus: VentureDebtAuditReport["overallStatus"] =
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
      totalCommitment,
      drawnPrincipal,
      undrawnAvailability,
      utilizationPct: effUtilPct,
      enterpriseValue,
      ltvPct: effLtvPct,
      arr,
      debtToArrX: effDebtToArrX,
      lastEquityRound,
      debtToLastRoundPct: effDebtToRoundPct,
      baseRatePct,
      baseRateFloorPct,
      cashMarginPct,
      cashCouponPct,
      pikRatePct,
      originationFeePct,
      eotFeePct,
      eotFeeAmount,
      effectiveYieldPct,
      termMonths,
      ioMonths,
      amortMonths: effAmortMonths,
      monthlyIoInterest,
      monthlyAmortPrincipal,
      warrantCoveragePct,
      warrantValue: effWarrantVal,
      warrantStrikePrice,
      warrantShares: effWarrantShares,
      fullyDilutedShares,
      warrantDilutionPct: effDilutionPct,
      unrestrictedCash,
      monthlyNetBurn,
      cashRunwayMonths: effRunwayMonths,
      minCashCovenant,
      minArrCovenant,
      cashToDebtX: effCashToDebtX,
      trancheCount: tranches.length,
      trancheTotalCommitment,
      trancheTotalDrawn,
      trancheTotalUndrawn,
      vdebtScore,
      vdebtGrade,
    },
    checks,
    tranches,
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

export function renderVentureDebtMarkdown(
  report: VentureDebtAuditReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const fm = (v?: number) => formatVdebtMoney(v, m.currency);
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fx = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");

  const lines: string[] = [
    `# Crossfoot Institutional Private Credit & Venture Debt Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${escMdInline(report.version)} (Enterprise Super-Engine #34 · 1,690 Canonical Functions)`,
    `- **Source:** \`${escMdInline(report.sourceName)}\` (${report.sourceKind.toUpperCase()})`,
    ...(engagement?.clientName ? [`- **Borrower / Sponsor:** ${escMdInline(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Reporting Period:** ${escMdInline(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${escMdInline(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${escMdInline(engagement.reviewer)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.vdebtScore}/100 (${m.vdebtGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive Venture Debt Facility, Warrant Dilution & Runway Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| Total Commitment / Drawn / Undrawn | ${fm(m.totalCommitment)} / ${fm(m.drawnPrincipal)} / ${fm(m.undrawnAvailability)} (${fp(m.utilizationPct)}) |`,
    `| Post-Money EV / LTV (%) / Debt-to-ARR | ${fm(m.enterpriseValue)} / ${fp(m.ltvPct)} / ${fx(m.debtToArrX)} |`,
    `| Cash Coupon / EOT Exit Fee / Effective Yield | ${fp(m.cashCouponPct)} / ${fp(m.eotFeePct)} (${fm(m.eotFeeAmount)}) / ${fp(m.effectiveYieldPct)} |`,
    `| Term / IO Period / Amortization | ${m.termMonths !== undefined ? `${m.termMonths.toFixed(0)}m` : "—"} / ${m.ioMonths !== undefined ? `${m.ioMonths.toFixed(0)}m` : "—"} / ${m.amortMonths !== undefined ? `${m.amortMonths.toFixed(0)}m` : "—"} |`,
    `| Warrant Coverage / Value / FD Dilution | ${fp(m.warrantCoveragePct)} / ${fm(m.warrantValue)} / ${fp(m.warrantDilutionPct)} |`,
    `| Unrestricted Cash / Monthly Burn / Runway | ${fm(m.unrestrictedCash)} / ${fm(m.monthlyNetBurn)} / ${m.cashRunwayMonths !== undefined ? `${m.cashRunwayMonths.toFixed(1)} mos` : "—"} |`,
    `| Min Cash Covenant / Min ARR Covenant | ${fm(m.minCashCovenant)} / ${fm(m.minArrCovenant)} |`,
    "",
  ];

  if (report.tranches.length > 0) {
    lines.push("## Facility Tranche Draw Milestone Schedule", "");
    lines.push("| Tranche | Milestone / Condition | Commitment | Drawn | Undrawn | Status |");
    lines.push("|---|---|---:|---:|---:|---|");
    for (const tr of report.tranches) {
      lines.push(
        `| ${escMdCell(tr.trancheName)} | ${escMdCell(tr.milestone ?? "—")} | ${fm(tr.commitment)} | ${fm(tr.drawn)} | ${fm(tr.undrawn)} | ${escMdCell(tr.status ?? "—")} |`,
      );
    }
    lines.push(
      `| **Total** | — | **${fm(m.trancheTotalCommitment)}** | **${fm(m.trancheTotalDrawn)}** | **${fm(m.trancheTotalUndrawn)}** | — |`,
      "",
    );
  }

  lines.push("## Deterministic Venture Debt Sizing, Pricing, Warrant & Covenant Proofs", "");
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
    "*Automated deterministic tie-out by Crossfoot (100% local, zero-upload). Not legal, tax, or credit underwriting advice.*",
  );
  return lines.join("\n");
}
