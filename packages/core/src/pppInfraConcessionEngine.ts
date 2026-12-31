/**
 * Crossfoot Institutional Infrastructure Debt & Public-Private Partnership (PPP / P3) Availability-Payment Concession Engine
 * (LANDMARK v16.0.0 — Enterprise Super-Engine #38 · 1,730 Canonical Functions!)
 *
 * Deterministic, zero-LLM audit of Availability-Payment PPP / P3 Concessions, Project Bonds, TIFIA/PAB
 * Infrastructure Debt, Trustee Certificates & Concession Cash Flow Waterfalls:
 *   1. Availability Payment & Performance Deductions (`PPP_AVAILABILITY_REVENUE`):
 *      - Gross Unitary Charge / Max Availability Payment − Performance Deductions = Net Availability Payment
 *      - Deduction Rate Proof (|Deductions| / Gross Availability × 100) + Concession Default Gate (<= 2.0%, FAIL > 5.0%)
 *      - Availability Uptime Gate (>= 98.0%, FAIL < 95.0%)
 *      - CFADS Proof (Net Availability Payment − O&M − SPV Admin − Lifecycle Major Maintenance)
 *   2. Senior Debt Coverages, LLCR / PLCR & Concession Tail (`PPP_DEBT_COVERAGES`):
 *      - Annual Debt Service = Senior Interest Expense + Scheduled Principal Amortization
 *      - ADSCR (CFADS / Annual Debt Service) + Distribution Lock-Up / Default Gate (>= 1.20x, non-overridable FAIL < 1.05x)
 *      - LLCR (NPV CFADS Loan Life / Senior Debt) + Gate (>= 1.25x, non-overridable FAIL < 1.10x)
 *      - PLCR (NPV CFADS Project Life / Senior Debt) + Gate (>= 1.35x, FAIL < 1.15x) + Structural Invariant PLCR >= LLCR
 *      - Concession Tail Proof (Remaining Concession Years − Remaining Debt Tenor) + Tail Gate (>= 3.0 yrs, FAIL < 1.0 yr)
 *      - Debt Gearing Proof (Senior Debt / Total Project CapEx) + Ceiling Gate (<= 90.0%, FAIL > 95.0%)
 *   3. Reserve Accounts & Handback Maintenance (`PPP_RESERVES_HANDBACK`):
 *      - DSRA Funding Ratio (DSRA Balance / DSRA Target × 100, >= 100% PASS, FAIL < 50%)
 *      - MMRA / Lifecycle Reserve Funding Ratio (MMRA Balance / MMRA Target × 100, >= 100% PASS, FAIL < 50%)
 *      - Handback Reserve Adequacy (Handback Reserve / Handback Obligation × 100, >= 80% PASS, FAIL < 50%)
 *      - Construction Cost Overrun Gate (Actual CapEx vs Budgeted CapEx: WATCH > 5%, FAIL > 15%)
 *   4. Multi-Year Concession Cash Flow & Debt Waterfall Schedule (`PPP_CONCESSION_SCHEDULE`):
 *      - Period-by-period waterfall parsing (Period, Availability Payment, Deductions, O&M/Lifecycle, CFADS, Debt Service, ADSCR, Senior Debt)
 *      - Per-period ADSCR proof, minimum ADSCR gate across entire debt life, schedule footing & headline reconciliation
 *   5. Fail-Closed Formula Integrity Gate (`PPP_EVAL_ERROR`) on active contributing sheets.
 */

import { CROSSFOOT_VERSION, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export type PppInfraCheckKind =
  | "PPP_AVAILABILITY_REVENUE"
  | "PPP_DEBT_COVERAGES"
  | "PPP_RESERVES_HANDBACK"
  | "PPP_CONCESSION_SCHEDULE"
  | "PPP_EVAL_ERROR";

export type PppInfraCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface PppInfraCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind: "xlsx" | "pdf";
}

export interface PppInfraAuditCheck {
  id: string;
  kind: PppInfraCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "YEARS" | "COUNT";
  currency: string;
  status: PppInfraCheckStatus;
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: PppInfraCellRef[];
}

export interface PppConcessionPeriodRow {
  periodLabel: string;
  row: number;
  tableIdx: number;
  availabilityPayment?: number;
  deductions?: number;
  omLifecycle?: number;
  cfads?: number;
  debtService?: number;
  adscrX?: number;
  seniorDebtBalance?: number;
  refs: {
    availabilityPayment?: PppInfraCellRef;
    cfads?: PppInfraCellRef;
    debtService?: PppInfraCellRef;
    adscrX?: PppInfraCellRef;
  };
}

export interface PppInfraMetrics {
  currency: string;
  grossAvailabilityPayment?: number;
  performanceDeductions?: number;
  netAvailabilityPayment?: number;
  deductionRatePct?: number;
  availabilityPct?: number;
  omCosts?: number;
  spvAdminCosts?: number;
  lifecycleMajorMaint?: number;
  cfads?: number;
  seniorInterestExpense?: number;
  scheduledPrincipalAmort?: number;
  annualDebtService?: number;
  adscrX?: number;
  seniorDebtOutstanding?: number;
  npvCfadsLoanLife?: number;
  npvCfadsProjectLife?: number;
  llcrX?: number;
  plcrX?: number;
  remainingConcessionYears?: number;
  remainingDebtTenorYears?: number;
  concessionTailYears?: number;
  totalProjectCapex?: number;
  actualCapex?: number;
  debtGearingPct?: number;
  dsraBalance?: number;
  dsraTarget?: number;
  dsraFundingRatioPct?: number;
  mmraBalance?: number;
  mmraTarget?: number;
  mmraFundingRatioPct?: number;
  handbackReserveBalance?: number;
  handbackObligation?: number;
  handbackFundingPct?: number;
  schedulePeriodCount: number;
  minScheduleAdscrX?: number;
  scheduleTotalCfads?: number;
  scheduleTotalDebtService?: number;
  pppScore: number;
  pppGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface PppInfraAuditOptions {
  currency?: string;
  materiality?: number;
  minAdscrX?: number; // default 1.20x (non-overridable FAIL < 1.05x)
  minLlcrX?: number; // default 1.25x (non-overridable FAIL < 1.10x)
  minTailYears?: number; // default 3.0 yrs (non-overridable FAIL < 1.0 yr)
  maxDeductionPct?: number; // default 2.0% (non-overridable FAIL > 5.0%)
  minDsraPct?: number; // default 100.0% (non-overridable FAIL < 50.0%)
}

export interface PppInfraAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "combined";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: PppInfraMetrics;
  checks: PppInfraAuditCheck[];
  periods: PppConcessionPeriodRow[];
  warnings: string[];
}

export interface PppInfraAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  sourceName?: string;
  options?: PppInfraAuditOptions;
}

type FieldKey =
  | "grossAvailabilityPayment"
  | "performanceDeductions"
  | "netAvailabilityPayment"
  | "deductionRatePct"
  | "availabilityPct"
  | "omCosts"
  | "spvAdminCosts"
  | "lifecycleMajorMaint"
  | "cfads"
  | "seniorInterestExpense"
  | "scheduledPrincipalAmort"
  | "annualDebtService"
  | "adscrX"
  | "seniorDebtOutstanding"
  | "npvCfadsLoanLife"
  | "npvCfadsProjectLife"
  | "llcrX"
  | "plcrX"
  | "remainingConcessionYears"
  | "remainingDebtTenorYears"
  | "concessionTailYears"
  | "totalProjectCapex"
  | "actualCapex"
  | "debtGearingPct"
  | "dsraBalance"
  | "dsraTarget"
  | "dsraFundingRatioPct"
  | "mmraBalance"
  | "mmraTarget"
  | "mmraFundingRatioPct"
  | "handbackReserveBalance"
  | "handbackObligation"
  | "handbackFundingPct";

interface ExtractedField {
  value: number;
  ref: PppInfraCellRef;
  score: number;
}

const PCT_FIELDS = new Set<FieldKey>([
  "deductionRatePct",
  "availabilityPct",
  "debtGearingPct",
  "dsraFundingRatioPct",
  "mmraFundingRatioPct",
  "handbackFundingPct",
]);

const MULT_FIELDS = new Set<FieldKey>(["adscrX", "llcrX", "plcrX"]);
const YEARS_FIELDS = new Set<FieldKey>(["remainingConcessionYears", "remainingDebtTenorYears", "concessionTailYears"]);
const NON_MONEY_FIELDS = new Set<FieldKey>([...PCT_FIELDS, ...MULT_FIELDS, ...YEARS_FIELDS]);

const DISTINCTIVE_PPP_ANCHORS: FieldKey[] = [
  "grossAvailabilityPayment",
  "netAvailabilityPayment",
  "performanceDeductions",
  "deductionRatePct",
  "availabilityPct",
  "adscrX",
  "llcrX",
  "plcrX",
  "concessionTailYears",
  "remainingConcessionYears",
  "dsraBalance",
  "mmraBalance",
  "handbackReserveBalance",
];

const CORE_PPP_ANCHORS: FieldKey[] = [
  ...DISTINCTIVE_PPP_ANCHORS,
  "cfads",
  "annualDebtService",
  "seniorDebtOutstanding",
  "npvCfadsLoanLife",
  "npvCfadsProjectLife",
  "dsraTarget",
  "mmraTarget",
  "handbackObligation",
  "debtGearingPct",
];

// RT150-08: Strict punctuation-safe domain exclusion (including merchant wind/solar/power plants without availability payments!) & synchronized EXPLICIT_PPP_SHEET_RE!
const NON_PPP_EXCLUSION_RE =
  /(?:^|[\s_\-(/,:])(?:eetc|aircraft|aviation|railcar|cmbs|rmbs|clo|mortgage|reit|office|retail|multifamily|hotel|saas|arr|cap[\s_-]*table|lbo|factoring|forfaiting|endowment|swf|pension|basel|reinsurance|merchant\s+power|wind\s*(?:&|and)\s*solar|solar\s+farm|wind\s+farm|power\s+plant)(?:$|[\s_\-)/,:;])/i;

const EXPLICIT_PPP_SHEET_RE =
  /^(?!.*(?:^|[\s_-])(?:eetc|aircraft|aviation|railcar|cmbs|rmbs|clo|mortgage|reit|office|retail|multifamily|hotel|saas|arr|cap[\s_-]*table|lbo|factoring|forfaiting|endowment|swf|pension|basel|reinsurance)(?:$|[\s_-])).*(?:(?:^|[\s_-])ppp(?:$|[\s_-])|(?:^|[\s_-])p3[\s_-]*(?:concession|infra|debt|summary|model|waterfall)|availability[\s_-]*payment|concession[\s_-]*(?:summary|model|debt|waterfall|cash[\s_-]*flow)|infra(?:structure)?[\s_-]*(?:debt|concession|ppp|p3|bond|project)|unitary[\s_-]*charge|tifia|pab[\s_-]*concession)/i;

const KNOWN_ISO_CCY_SRC =
  "USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|CNY|HKD|SGD|INR|KRW|SEK|NOK|DKK|BRL|MXN|ZAR|TWD|PLN|AED|SAR";

const MONETARY_ANTI_FOR_PCT = new RegExp(
  `^(?!.*(?:%|\\bpct\\b|\\bpercent)).*(?:\\$|€|£|¥|₹|\\b(?:${KNOWN_ISO_CCY_SRC}|dollars?|amount|balance|value|principal|size|payment|charge|target|obligation)\\b|\\(\\s*(?:\\$|€|£|¥|₹|${KNOWN_ISO_CCY_SRC})?\\s*(?:in\\s+)?(?:mm|mn|bn|m|b|k|millions?|billions?|thousands?)\\s*\\))`,
  "i",
);

const MONETARY_ANTI_FOR_NON_MONEY = new RegExp(
  `(?:\\$|€|£|¥|₹|\\b(?:${KNOWN_ISO_CCY_SRC}|mm|mn|bn|amount|balance|value|principal|size|payment|charge|cost|expense|revenue)\\b)`,
  "i",
);

interface FieldPatternSpec {
  key: FieldKey;
  patterns: RegExp[];
  anti?: RegExp;
}

const FIELD_PATTERNS: FieldPatternSpec[] = [
  // Percentages, Multiples & Tenor Years FIRST (RT150-09 & RT150-22: no trailing \b after parens!)
  {
    key: "deductionRatePct",
    patterns: [
      /\b(?:availability|performance)\s+deductions?\s*(?:rate\b|ratio\b|pct\b|%|\(%?\))(?=$|[\s:,;/–-])/i,
      /\bdeductions?\s*(?:as\s+)?%?\s*of\s+(?:gross\s+)?(?:availability|unitary)\b/i,
    ],
    anti: new RegExp(`\\b(?:max|cap|limit|threshold|default|trigger)\\b|${MONETARY_ANTI_FOR_PCT.source}`, "i"),
  },
  {
    key: "availabilityPct",
    patterns: [
      /\b(?:asset|facility|concession|project|ppp|p3|service)\s+availability\s*(?:score\b|rate\b|pct\b|%|\(%?\))(?=$|[\s:,;/–-])/i,
      /\bavailability\s+uptime(?:\s*\(%?\))?(?=$|[\s:,;/–-])/i,
    ],
    anti: new RegExp(`\\b(?:min|floor|threshold|payment|deduction|borrowing|facility\\s+limit|credit|revolver|liquidity)\\b|${MONETARY_ANTI_FOR_PCT.source}`, "i"),
  },
  {
    key: "debtGearingPct",
    patterns: [
      /\b(?:senior\s+)?(?:debt|project)\s+gearing\b/i,
      /\bdebt[\s-]*to[\s-]*(?:total\s+)?(?:capital(?:ization)?|capex|cost)\b/i,
    ],
    anti: new RegExp(`\\b(?:max|cap|limit|ceiling)\\b|${MONETARY_ANTI_FOR_PCT.source}`, "i"),
  },
  {
    key: "dsraFundingRatioPct",
    patterns: [/\bdsra\s+(?:funding\s+)?(?:ratio\b|pct\b|coverage\b|%|\(%?\))(?=$|[\s:,;/–-])/i],
    anti: new RegExp(`\\b(?:min|target\\s+months|balance|amount)\\b|${MONETARY_ANTI_FOR_PCT.source}`, "i"),
  },
  {
    key: "mmraFundingRatioPct",
    patterns: [/\b(?:mmra|major\s+maint(?:enance)?\s+reserve|lifecycle\s+reserve)\s+(?:funding\s+)?(?:ratio\b|pct\b|coverage\b|%|\(%?\))(?=$|[\s:,;/–-])/i],
    anti: new RegExp(`\\b(?:min|balance|amount)\\b|${MONETARY_ANTI_FOR_PCT.source}`, "i"),
  },
  {
    key: "handbackFundingPct",
    patterns: [/\bhandback\s+(?:reserve\s+)?(?:funding|coverage)\s*(?:ratio\b|pct\b|%|\(%?\))?(?=$|[\s:,;/–-])/i],
    anti: new RegExp(`\\b(?:min|balance|amount|obligation)\\b|${MONETARY_ANTI_FOR_PCT.source}`, "i"),
  },
  {
    key: "adscrX",
    patterns: [
      /\b(?:annual\s+)?(?:ppp|p3|concession|project|senior)?\s*adscr\b/i,
      /\b(?:annual|senior)\s+debt\s+service\s+coverage\s+ratio\b/i,
      /\b(?:ppp|p3|concession)\s+dscr\b/i,
    ],
    anti: new RegExp(`\\b(?:min|minimum|lock[\\s-]*up|default|covenant|trigger|target|floor|pro\\s*forma|stress|downside|projected)\\b|%|\\bpct\\b|${MONETARY_ANTI_FOR_NON_MONEY.source}`, "i"),
  },
  {
    key: "llcrX",
    patterns: [/\b(?:senior\s+)?(?:loan\s+life\s+coverage\s+ratio|llcr)\b/i],
    anti: new RegExp(`\\b(?:min|minimum|lock[\s-]*up|default|covenant|trigger|target|floor|pro\\s*forma|stress|downside)\\b|%|\\bpct\\b|${MONETARY_ANTI_FOR_NON_MONEY.source}`, "i"),
  },
  {
    key: "plcrX",
    patterns: [/\b(?:senior\s+)?(?:project\s+life\s+coverage\s+ratio|plcr)\b/i],
    anti: new RegExp(`\\b(?:min|minimum|lock[\s-]*up|default|covenant|trigger|target|floor|pro\\s*forma|stress|downside)\\b|%|\\bpct\\b|${MONETARY_ANTI_FOR_NON_MONEY.source}`, "i"),
  },
  {
    key: "concessionTailYears",
    patterns: [/\bconcession\s+tail\s*(?:\((?:yrs?|years?)\)|years?|yrs?)?\b/i, /\bdebt[\s-]*to[\s-]*concession\s+tail\b/i],
    anti: new RegExp(`\\b(?:min|minimum|required|floor)\\b|%|\\bpct\\b|${MONETARY_ANTI_FOR_NON_MONEY.source}`, "i"),
  },
  {
    key: "remainingConcessionYears",
    patterns: [/\bremaining\s+concession\s+(?:life|term|tenor|period)\b/i, /\bconcession\s+(?:life|term)\s+remaining\b/i],
    anti: new RegExp(`\\b(?:debt|loan|bond|tail)\\b|%|\\bpct\\b|${MONETARY_ANTI_FOR_NON_MONEY.source}`, "i"),
  },
  {
    key: "remainingDebtTenorYears",
    patterns: [/\bremaining\s+(?:senior\s+)?(?:debt|loan|bond)\s+(?:tenor|term|maturity|life)\b/i, /\bsenior\s+debt\s+tenor\b/i],
    anti: new RegExp(`\\b(?:concession|tail)\\b|%|\\bpct\\b|${MONETARY_ANTI_FOR_NON_MONEY.source}`, "i"),
  },
  // Monetary Lines
  {
    key: "grossAvailabilityPayment",
    patterns: [
      /\b(?:gross|maximum|base|contracted)\s+(?:annual\s+)?availability\s+payments?\b/i,
      /\bgross\s+(?:annual\s+)?unitary\s+charge\b/i,
      /\bmaximum\s+unitary\s+charge\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b|deduction|net\s+availability)/i,
  },
  {
    key: "performanceDeductions",
    patterns: [
      /\b(?:availability\s*(?:&|and|\/)?\s*)?performance\s+deductions?\b/i,
      /\bavailability\s+(?:(?:&|and)\s*unavailability\s+)?deductions?\b/i,
      /\bunitary\s+charge\s+deductions?\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b|ratio\b)/i,
  },
  {
    key: "netAvailabilityPayment",
    patterns: [
      /\bnet\s+(?:annual\s+)?(?:availability\s+payments?|unitary\s+charge)\b/i,
      /\bactual\s+(?:annual\s+)?availability\s+payments?\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b|gross|deduction)/i,
  },
  {
    key: "omCosts",
    patterns: [
      /\b(?:annual\s+)?(?:routine\s+)?(?:o&m|operations?\s*(?:&|and)\s*maintenance)\s+(?:costs?|expenses?|fees?)\b/i,
      /\bconcession\s+o&m\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|major\s+maint|lifecycle|reserve)/i,
  },
  {
    key: "spvAdminCosts",
    patterns: [/\b(?:spv|project\s+co|concession\s+co)\s+(?:admin(?:istrative)?|g&a|management|operating)\s+(?:costs?|expenses?|fees?)\b/i],
    anti: /(?:\(%?\)|%|pct\b)/i,
  },
  {
    key: "lifecycleMajorMaint",
    patterns: [
      /\b(?:annual\s+)?(?:lifecycle|major\s+maintenance)\s+(?:capex|costs?|expenses?|spend)\b/i,
      /\blifecycle\s*(?:(?:&|and|\/)\s*)?major\s+maintenance(?:\s+(?:costs?|expenses?|spend))?(?=$|[\s:,;(])/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|reserve|mmra|target|ratio|coverage|contribution)/i,
  },
  {
    key: "cfads",
    patterns: [
      /\bcash\s+flow\s+available\s+for\s+debt\s+service\b/i,
      /\b(?:annual\s+|net\s+)?cfads\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|npv|pv\s+of|adscr|dscr|llcr|plcr|ratio|multiple)/i,
  },
  {
    key: "seniorInterestExpense",
    patterns: [
      /\b(?:annual\s+)?senior\s+(?:project\s+|ppp\s+|p3\s+|bond\s+|debt\s+)?interest\s+(?:expense|payments?|due|service)\b/i,
      /\bannual\s+interest\s+(?:expense|payments?)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b|coverage|principal|total\s+debt\s+service)/i,
  },
  {
    key: "scheduledPrincipalAmort",
    patterns: [
      /\bscheduled\s+(?:senior\s+|annual\s+)?principal\s+(?:amortization|repayment|payments?)\b/i,
      /\bannual\s+principal\s+(?:amortization|repayment)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b|interest|total\s+debt\s+service)/i,
  },
  {
    key: "annualDebtService",
    patterns: [
      /\b(?:total\s+)?(?:senior\s+)?annual\s+debt\s+service\b/i,
      /\btotal\s+(?:scheduled\s+|senior\s+)?debt\s+service\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|reserve|dsra|adscr|dscr|coverage|ratio|available|cfads)/i,
  },
  {
    key: "npvCfadsLoanLife",
    patterns: [
      /\b(?:npv|pv)\s+of\s+cfads\s*\(?loan\s+life\)?\b/i,
      /\bloan\s+life\s+(?:npv|pv)\s+of\s+cfads\b/i,
      /\bdiscounted\s+cfads\s*(?:\(|-)?\s*loan\s+life\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|llcr|ratio|project\s+life)/i,
  },
  {
    key: "npvCfadsProjectLife",
    patterns: [
      /\b(?:npv|pv)\s+of\s+cfads\s*\(?(?:project|concession)\s+life\)?\b/i,
      /\b(?:project|concession)\s+life\s+(?:npv|pv)\s+of\s+cfads\b/i,
      /\bdiscounted\s+cfads\s*(?:\(|-)?\s*(?:project|concession)\s+life\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|plcr|ratio|loan\s+life)/i,
  },
  {
    key: "seniorDebtOutstanding",
    patterns: [
      /\bsenior\s+(?:project\s+|ppp\s+|p3\s+|concession\s+|infra(?:structure)?\s+)?(?:debt|bonds?|loans?)\s+(?:outstanding|balance|principal)\b/i,
      /\btotal\s+senior\s+(?:project\s+|concession\s+)?debt\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|service|interest|amort|gearing|ratio|tenor|term|reserve)/i,
  },
  {
    key: "actualCapex",
    patterns: [/\b(?:actual|incurred|final)\s+(?:project\s+|construction\s+)?capex\b/i, /\bactual\s+construction\s+cost\b/i],
    anti: /(?:\(%?\)|%|pct\b|budget|overrun|lifecycle)/i,
  },
  {
    key: "totalProjectCapex",
    patterns: [
      /\b(?:total\s+|budgeted\s+)?(?:project|construction)\s+(?:capex|capital\s+cost|cost)\b/i,
      /\btotal\s+project\s+capitalization\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|actual|overrun|gearing|lifecycle)/i,
  },
  {
    key: "dsraTarget",
    patterns: [/\b(?:target|required)\s+(?:dsra|debt\s+service\s+reserve)\b/i, /\bdsra\s+(?:target|requirement|required\s+balance)\b/i],
    anti: /(?:\(%?\)|%|pct\b|ratio|coverage|months?)/i,
  },
  {
    key: "dsraBalance",
    patterns: [/\b(?:actual\s+)?(?:dsra|debt\s+service\s+reserve(?:\s+account)?)\s*(?:balance|cash|funded)?\b/i],
    anti: /(?:\(%?\)|%|pct\b|target|required|ratio|coverage|months?)/i,
  },
  {
    key: "mmraTarget",
    patterns: [/\b(?:target|required)\s+(?:mmra|major\s+maint(?:enance)?\s+reserve|lifecycle\s+reserve)\b/i, /\b(?:mmra|lifecycle\s+reserve)\s+(?:target|requirement)\b/i],
    anti: /(?:\(%?\)|%|pct\b|ratio|coverage)/i,
  },
  {
    key: "mmraBalance",
    patterns: [/\b(?:actual\s+)?(?:mmra|major\s+maint(?:enance)?\s+reserve(?:\s+account)?|lifecycle\s+reserve(?:\s+account)?)\s*(?:balance|cash|funded)?\b/i],
    anti: /(?:\(%?\)|%|pct\b|target|required|ratio|coverage)/i,
  },
  {
    key: "handbackObligation",
    patterns: [/\b(?:estimated\s+|required\s+)?handback\s+(?:obligation|liability|cost|requirement)\b/i],
    anti: /(?:\(%?\)|%|pct\b|ratio|coverage|balance)/i,
  },
  {
    key: "handbackReserveBalance",
    patterns: [/\bhandback\s+reserve\s*(?:account\s*)?(?:balance|cash|funded)?\b/i],
    anti: /(?:\(%?\)|%|pct\b|obligation|liability|requirement|ratio|coverage)/i,
  },
];

function colIndexToLetter(col: number): string {
  let n = col;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function normalizeLabel(raw: string): string {
  return raw
    .replace(/[\u00A0\u2007\u202F]/g, " ")
    .replace(/[–—−]/g, "-")
    .replace(/\s+/g, " ")
    .trim();
}

function getCellText(cell: XlsxCellModel | undefined): string | undefined {
  if (!cell) return undefined;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "string" && v.trim()) return v;
  return undefined;
}

function cellHasError(cell: XlsxCellModel | undefined): string | undefined {
  if (!cell) return undefined;
  if (cell.staleCheckStatus === "EVAL_ERROR") {
    return typeof cell.evaluatedValue === "string" ? cell.evaluatedValue : "#ERROR!";
  }
  if (cell.rawType === "error") {
    return typeof cell.cachedValue === "string" ? cell.cachedValue : "#ERROR!";
  }
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|GETTING_DATA|BLOCKED!|CONNECT!|FIELD!|UNKNOWN!|ERROR!)$/i.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return undefined;
}

function isPercentFormat(numFmt?: string): boolean {
  if (!numFmt) return false;
  const cleaned = numFmt.replace(/"[^"]*"/g, "").replace(/\[[^\]]*\]/g, "");
  return cleaned.includes("%");
}

function detectCurrencyFromNumFmt(numFmt?: string): string | undefined {
  if (!numFmt) return undefined;
  const mIso = numFmt.match(/\[\$(USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|CNY|HKD|SGD|INR|KRW|SEK|NOK|DKK|BRL|MXN|ZAR|TWD|PLN|AED|SAR)(?:-[^\]]*)?\]/i);
  if (mIso) return mIso[1]!.toUpperCase();
  const mSym = numFmt.match(/\[\$(US\$|CA\$|AU\$|NZ\$|HK\$|S\$|[$€£¥₹])(?:-[^\]]*)?\]/i);
  if (mSym) {
    const sym = mSym[1]!.toUpperCase();
    if (sym === "€") return "EUR";
    if (sym === "£") return "GBP";
    if (sym === "¥") return "JPY";
    if (sym === "₹") return "INR";
    if (sym === "CA$") return "CAD";
    if (sym === "AU$") return "AUD";
    if (sym === "NZ$") return "NZD";
    if (sym === "HK$") return "HKD";
    if (sym === "S$") return "SGD";
    if (sym === "$" || sym === "US$") return "USD";
  }
  const cleaned = numFmt.replace(/"[^"]*"/g, "").replace(/\[[^\]]*\]/g, "");
  if (cleaned.includes("€")) return "EUR";
  if (cleaned.includes("£")) return "GBP";
  if (cleaned.includes("¥")) return "JPY";
  if (cleaned.includes("₹")) return "INR";
  if (cleaned.includes("$")) return "USD";
  return undefined;
}

function detectCurrencyFromBanner(text: string): string | undefined {
  const m = text.match(
    new RegExp(
      `(?:\\(\\s*(${KNOWN_ISO_CCY_SRC})\\s*(?:in\\s+)?(?:millions?|billions?|thousands?|mm|mn|bn|m|b|k)?\\s*\\)|\\bin\\s+(${KNOWN_ISO_CCY_SRC})\\b|\\bcurrency\\s*[:=]\\s*(${KNOWN_ISO_CCY_SRC})\\b)`,
      "i",
    ),
  );
  if (m) return (m[1] || m[2] || m[3])!.toUpperCase();
  if (/\bCA\$|\bC\$/i.test(text)) return "CAD";
  if (/\bAU\$|\bA\$/i.test(text)) return "AUD";
  if (/\bNZ\$/i.test(text)) return "NZD";
  if (/\bHK\$/i.test(text)) return "HKD";
  if (/\bS\$/i.test(text)) return "SGD";
  if (/€|\beuros?\b/i.test(text)) return "EUR";
  if (/£|\bpounds?\s+sterling\b/i.test(text)) return "GBP";
  if (/₹|\brupees?\b/i.test(text)) return "INR";
  if (/¥|\byen\b/i.test(text)) return "JPY";
  if (/\$|\bu\.?s\.?\s+dollars?\b/i.test(text)) return "USD";
  return undefined;
}

const ROW_SCALE_B_RE = new RegExp(`\\(\\s*(?:[$€£¥₹]|CA\\$|AU\\$|NZ\\$|HK\\$|S\\$|${KNOWN_ISO_CCY_SRC})?\\s*(?:in\\s+)?(?:billions?|bn|b)\\s*\\)`, "i");
const ROW_SCALE_M_RE = new RegExp(`\\(\\s*(?:[$€£¥₹]|CA\\$|AU\\$|NZ\\$|HK\\$|S\\$|${KNOWN_ISO_CCY_SRC})?\\s*(?:in\\s+)?(?:millions?|mm|mn|m)\\s*\\)`, "i");
const ROW_SCALE_K_RE = new RegExp(`\\(\\s*(?:[$€£¥₹]|CA\\$|AU\\$|NZ\\$|HK\\$|S\\$|${KNOWN_ISO_CCY_SRC})?\\s*(?:in\\s+)?(?:thousands?|k)\\s*\\)`, "i");

const ROW_SCALE_EXACT_RE = new RegExp(`\\(\\s*(?:[$€£¥₹]|CA\\$|AU\\$|NZ\\$|HK\\$|S\\$|${KNOWN_ISO_CCY_SRC})\\s*\\)`, "i");

function detectRowScaleMultiplier(label: string, bannerScale: number): number {
  if (ROW_SCALE_B_RE.test(label)) return 1_000_000_000;
  if (ROW_SCALE_M_RE.test(label)) return 1_000_000;
  if (ROW_SCALE_K_RE.test(label)) return 1_000;
  if (ROW_SCALE_EXACT_RE.test(label)) return 1;
  return bannerScale;
}

interface CellNumericParse {
  value: number;
  isPercent: boolean;
  isBps: boolean;
  isMultiple: boolean;
  isYears: boolean;
  isMonths: boolean;
  isDays: boolean;
  isZeroDash: boolean;
  hasExplicitScale: boolean;
  hasCurrencySymbol: boolean;
}

function getParsedCellVal(cell: XlsxCellModel | undefined): CellNumericParse | undefined {
  if (!cell) return undefined;
  const raw = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof raw === "number" && Number.isFinite(raw)) {
    return {
      value: raw,
      isPercent: false,
      isBps: false,
      isMultiple: false,
      isYears: false,
      isMonths: false,
      isDays: false,
      isZeroDash: false,
      hasExplicitScale: false,
      hasCurrencySymbol: false,
    };
  }
  if (typeof raw === "string") {
    const t = raw.trim();
    if (!t || /^#[A-Z0-9/!?.]+$/.test(t)) return undefined;
    if (/^[-–—]$/.test(t)) {
      return {
        value: 0,
        isPercent: false,
        isBps: false,
        isMultiple: false,
        isYears: false,
        isMonths: false,
        isDays: false,
        isZeroDash: true,
        hasExplicitScale: false,
        hasCurrencySymbol: false,
      };
    }
    const isBps = /\bbps\b/i.test(t);
    const isMultiple = /^\s*\(?-?\d+(?:[.,]\d+)?\)?\s*x\s*$/i.test(t);
    const isYears = /^\s*\(?-?\d+(?:[.,]\d+)?\)?\s*(?:yrs?|years?)\s*$/i.test(t);
    const isMonths = /^\s*\(?-?\d+(?:[.,]\d+)?\)?\s*(?:mos?|months?|mths?)\s*$/i.test(t);
    const isDays = /^\s*\(?-?\d+(?:[.,]\d+)?\)?\s*(?:days?|d)\s*$/i.test(t);
    const hasCurrencySymbol = /[$€£¥₹]|\b(?:USD|EUR|GBP|CHF|CAD|AUD|JPY|INR)\b/i.test(t);
    const stripped = isBps
      ? t.replace(/\bbps\b/gi, "").trim()
      : isMultiple
        ? t.replace(/x\s*$/i, "").trim()
        : isYears
          ? t.replace(/\s*(?:yrs?|years?)\s*$/i, "").trim()
          : isMonths
            ? t.replace(/\s*(?:mos?|months?|mths?)\s*$/i, "").trim()
            : isDays
              ? t.replace(/\s*(?:days?|d)\s*$/i, "").trim()
              : t;
    const p = parseFinancialNumber(stripped);
    if (!p) return undefined;
    const val = Number(p.valueMicro) / 1_000_000;
    if (!Number.isFinite(val)) return undefined;
    return {
      value: isBps ? val / 100 : val,
      isPercent: p.isPercent || isBps,
      isBps,
      isMultiple,
      isYears,
      isMonths,
      isDays,
      isZeroDash: Boolean(p.isZeroDash),
      hasExplicitScale: p.scaleMultiplier > 1n,
      hasCurrencySymbol,
    };
  }
  return undefined;
}

function parsePeriodSortRank(text: string): number | undefined {
  const s = normalizeLabel(text);
  const mFy = s.match(/\b(?:fy|cy)\s*['’]?(\d{2,4})\b/i);
  if (mFy) {
    const yr = mFy[1]!.length === 2 ? 2000 + Number(mFy[1]) : Number(mFy[1]);
    return yr * 10 + 5;
  }
  const mQ = s.match(/\b([1-4])q\s*['’]?(\d{2,4})\b|\bq([1-4])\s*[-/ ]?\s*(?:fy|cy)?['’]?(\d{2,4})\b/i);
  if (mQ) {
    const q = Number(mQ[1] ?? mQ[3]);
    const yStr = (mQ[2] ?? mQ[4])!;
    const yr = yStr.length === 2 ? 2000 + Number(yStr) : Number(yStr);
    return yr * 10 + q;
  }
  const mYr = s.match(/\b(20\d{2})\b/);
  if (mYr) return Number(mYr[1]) * 10 + 5;
  return undefined;
}

const PROJECTED_COL_HEADER_RE =
  /\b(?:proj(?:ected)?|forecast|budget|plan|target|pro\s*forma|stress|downside|upside|run[\s-]*rate|bear\s+case|est(?:imate)?)\b|\b(?:fy|cy)?\d{2,4}[efp]\b/i;

// RT150-15: Broaden subtotal & total stop patterns for descriptive period totals!
const SCHED_SUBTOTAL_SKIP_RE =
  /^(?:sub[\s-]*total\b.*|total(?:\s*[-:]\s*|\s+)(?:construction|operations?|phase\s*(?:\d+|[ivx]+)|years?\s*\d+(?:\s*[-–]\s*\d+)?)(?:\s*(?:\([^)]*\)|[-:]\s*[A-Z]{3}))?)$/i;

const SCHED_TOTAL_STOP_RE =
  /^(?:grand\s+total|totals?|cumulative\s+total|total(?:\s+(?:concession\s+waterfall|concession|waterfall|schedule|cash\s+flows?|debt\s+service|cfads|loan\s+life|project\s+life|project|(?:operating|debt|availability)\s+period))?)(?:\s*(?:\([^)]*\)|[-:]\s*[A-Z]{3}))?$/i;

function matchFieldKey(label: string): { key: FieldKey; score: number } | undefined {
  const norm = normalizeLabel(label);
  if (!norm || norm.length > 140) return undefined;
  for (let i = 0; i < FIELD_PATTERNS.length; i++) {
    const spec = FIELD_PATTERNS[i]!;
    if (spec.anti && spec.anti.test(norm)) continue;
    for (const rx of spec.patterns) {
      if (rx.test(norm)) {
        return { key: spec.key, score: 100 - i };
      }
    }
  }
  return undefined;
}

interface WaterfallFooting {
  sheet: string;
  tableIdx: number;
  start: number;
  end: number;
  availabilityPayment?: ExtractedField;
  cfads?: ExtractedField;
  debtService?: ExtractedField;
}

function parseSheetFieldsAndWaterfall(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  periods: PppConcessionPeriodRow[],
  footings: WaterfallFooting[],
  tableCounter: { next: number },
): void {
  let maxRow = 0;
  let maxCol = 0;
  const rowNonEmptyCounts = new Map<number, number>();
  const rowHasNumericCol2Plus = new Set<number>();
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    if (getCellText(cell)) rowNonEmptyCounts.set(cell.row, (rowNonEmptyCounts.get(cell.row) ?? 0) + 1);
    if (cell.col >= 2 && getParsedCellVal(cell)) rowHasNumericCol2Plus.add(cell.row);
  }
  if (maxRow === 0 || maxCol === 0) return;

  // RT150-19: Track occupied (row, col) cells instead of whole-row schedRowSet so side-by-side summary rows are NEVER suppressed!
  const occupiedCells = new Set<string>();
  const markRangeOccupied = (rowIdx: number, startCol: number, endCol: number) => {
    for (let cc = startCol; cc <= endCol; cc++) occupiedCells.add(`${rowIdx},${cc}`);
  };

  const parseWaterfallHeaderBlocks = (rowIdx: number) => {
    type Cand = {
      startCol: number;
      endCol: number;
      period?: number;
      avail?: number;
      ded?: number;
      om?: number;
      cfads?: number;
      ds?: number;
      adscr?: number;
      debt?: number;
    };
    const blocks: Cand[] = [];
    let cur: Cand = { startCol: 1, endCol: 1 };
    const flush = () => {
      if (cur.period !== undefined && cur.cfads !== undefined && (cur.ds !== undefined || cur.avail !== undefined || cur.adscr !== undefined)) {
        blocks.push(cur);
      }
    };
    for (let c = 1; c <= maxCol; c++) {
      const txt = getCellText(sheet.cells.get(`${colIndexToLetter(c)}${rowIdx}`));
      if (!txt) {
        if (cur.period !== undefined || cur.cfads !== undefined) {
          flush();
          cur = { startCol: c + 1, endCol: c + 1 };
        }
        continue;
      }
      const h = normalizeLabel(txt);
      if (!h) continue;
      const isPeriodHdr =
        /\b(?:year|period|operating\s+year|concession\s+year|fiscal\s+year)\b/i.test(h) &&
        !/\b(?:remaining|tail|tenor|metric|summary)\b/i.test(h);
      if (isPeriodHdr && cur.period !== undefined) {
        flush();
        cur = { startCol: c, endCol: c };
      }
      if (cur.period === undefined && cur.cfads === undefined) cur.startCol = c;
      cur.endCol = c;
      if (cur.period === undefined && isPeriodHdr) {
        cur.period = c;
      } else if (cur.avail === undefined && /\b(?:availability\s+payment|unitary\s+charge)\b/i.test(h) && !/(?:%|\bpct\b|\bdeduction)/i.test(h)) {
        cur.avail = c;
      } else if (cur.ded === undefined && /\b(?:deductions?|unavailability)\b/i.test(h) && !/(?:%|\bpct\b|\brate)/i.test(h)) {
        cur.ded = c;
      } else if (cur.om === undefined && /\b(?:o&m|lifecycle|major\s+maint|operating\s+costs?)\b/i.test(h) && !/(?:%|\bpct\b|\breserve)/i.test(h)) {
        cur.om = c;
      } else if (cur.cfads === undefined && /\b(?:cfads|cash\s+flow\s+available)\b/i.test(h) && !/(?:%|\bpct\b|\bnpv|\bpv)/i.test(h)) {
        cur.cfads = c;
      } else if (cur.ds === undefined && /\b(?:debt\s+service|annual\s+ds)\b/i.test(h) && !/(?:%|\bpct\b|\badscr|\bdscr|\bcoverage|\breserve|\bdsra)/i.test(h)) {
        cur.ds = c;
      } else if (cur.adscr === undefined && /\b(?:adscr|dscr)\b/i.test(h) && !/\b(?:min|minimum|lock[\s-]*up|default|covenant|trigger|target|floor)\b/i.test(h)) {
        cur.adscr = c;
      } else if (cur.debt === undefined && /\b(?:senior\s+debt|ending\s+debt|debt\s+balance)\b/i.test(h) && !/(?:service|coverage)/i.test(h)) {
        cur.debt = c;
      }
    }
    flush();
    return blocks;
  };

  let firstSchedRow = Infinity;
  for (let r = 1; r <= maxRow; r++) {
    if (parseWaterfallHeaderBlocks(r).length > 0) {
      firstSchedRow = r;
      break;
    }
  }
  // RT150-17: Never let a 2-cell metric row with a numeric data cell in col >= 2 poison sheet-wide bannerScale!
  let bannerScale = 1;
  for (const cell of sheet.cells.values()) {
    if (cell.row <= 6 && cell.row < firstSchedRow) {
      if (rowHasNumericCol2Plus.has(cell.row)) continue;
      const cnt = rowNonEmptyCounts.get(cell.row) ?? 0;
      if (cnt >= 3 && cell.row > 1) continue;
      const txt = getCellText(cell);
      if (txt) {
        const s = Math.max(Number(detectScaleBanner(txt)) || 1, detectRowScaleMultiplier(txt, 1));
        if (s > bannerScale) bannerScale = s;
      }
    }
  }

  let rScan = 1;
  while (rScan <= maxRow) {
    const blocks = parseWaterfallHeaderBlocks(rScan);
    if (blocks.length > 0) {
      let maxEndRow = rScan;
      for (const cand of blocks) {
        if (cand.period === undefined) continue;
        markRangeOccupied(rScan, cand.startCol, cand.endCol);
        const start = periods.length;
        const curTableIdx = tableCounter.next;
        const getHdr = (ci?: number) => (ci !== undefined ? String(getCellText(sheet.cells.get(`${colIndexToLetter(ci)}${rScan}`)) ?? "") : "");
        const avScale = detectRowScaleMultiplier(getHdr(cand.avail), bannerScale);
        const dedScale = detectRowScaleMultiplier(getHdr(cand.ded), bannerScale);
        const omScale = detectRowScaleMultiplier(getHdr(cand.om), bannerScale);
        const cfScale = detectRowScaleMultiplier(getHdr(cand.cfads), bannerScale);
        const dsScale = detectRowScaleMultiplier(getHdr(cand.ds), bannerScale);
        const debtScale = detectRowScaleMultiplier(getHdr(cand.debt), bannerScale);

        let totAv: ExtractedField | undefined;
        let totCf: ExtractedField | undefined;
        let totDs: ExtractedField | undefined;

        let r = rScan + 1;
        for (; r <= maxRow; r++) {
          // RT150-19: Only terminate this block if a new header overlaps THIS block's column span!
          const nextBlocks = parseWaterfallHeaderBlocks(r);
          if (nextBlocks.some((b) => b.startCol <= cand.endCol && b.endCol >= cand.startCol)) {
            r--;
            break;
          }
          const pCell = sheet.cells.get(`${colIndexToLetter(cand.period)}${r}`);
          const pRaw = pCell ? (pCell.evaluatedValue ?? pCell.cachedValue) : undefined;
          const rawPeriod = pRaw !== undefined && pRaw !== null ? normalizeLabel(String(pRaw)) : "";
          if (!rawPeriod) {
            const hasCf = cand.cfads !== undefined && getParsedCellVal(sheet.cells.get(`${colIndexToLetter(cand.cfads)}${r}`));
            if (!hasCf) break;
            continue;
          }
          const readMoney = (colIdx: number | undefined, colScale: number) => {
            if (colIdx === undefined) return { val: undefined, ref: undefined };
            const addr = `${colIndexToLetter(colIdx)}${r}`;
            const cell = sheet.cells.get(addr);
            const p = getParsedCellVal(cell);
            if (!p) return { val: undefined, ref: undefined };
            if (p.isZeroDash) return { val: 0, ref: { sheet: sheet.name, address: addr, label: rawPeriod, sourceKind: "xlsx" as const } };
            if (isPercentFormat(cell?.numFmt) || p.isPercent || p.isBps || p.isMultiple || p.isYears || p.isMonths || p.isDays) {
              return { val: undefined, ref: undefined };
            }
            // RT150-17: Never scale period cells by bare `(B)`/`(M)` in `rawPeriod`; rely strictly on column header scale!
            const scale = p.hasExplicitScale ? 1 : colScale;
            return { val: p.value * scale, ref: { sheet: sheet.name, address: addr, label: rawPeriod, sourceKind: "xlsx" as const } };
          };
          const readMult = (colIdx: number | undefined) => {
            if (colIdx === undefined) return { val: undefined, ref: undefined };
            const addr = `${colIndexToLetter(colIdx)}${r}`;
            const cell = sheet.cells.get(addr);
            const p = getParsedCellVal(cell);
            if (!p || p.isZeroDash) return { val: undefined, ref: undefined }; // RT150-18: "-" in ADSCR is N/A, NEVER 0.00x default!
            if (isPercentFormat(cell?.numFmt) || p.isPercent || p.isBps || p.isYears || p.isMonths || p.isDays || p.hasExplicitScale || p.hasCurrencySymbol) {
              return { val: undefined, ref: undefined };
            }
            return { val: p.value, ref: { sheet: sheet.name, address: addr, label: rawPeriod, sourceKind: "xlsx" as const } };
          };

          if (SCHED_SUBTOTAL_SKIP_RE.test(rawPeriod)) {
            markRangeOccupied(r, cand.startCol, cand.endCol);
            continue;
          }
          if (SCHED_TOTAL_STOP_RE.test(rawPeriod)) {
            markRangeOccupied(r, cand.startCol, cand.endCol);
            const av = readMoney(cand.avail, avScale);
            const cf = readMoney(cand.cfads, cfScale);
            const ds = readMoney(cand.ds, dsScale);
            if (av.val !== undefined && av.ref) totAv = { value: av.val, ref: av.ref, score: 10 };
            if (cf.val !== undefined && cf.ref) totCf = { value: cf.val, ref: cf.ref, score: 10 };
            if (ds.val !== undefined && ds.ref) totDs = { value: ds.val, ref: ds.ref, score: 10 };
            break;
          }
          markRangeOccupied(r, cand.startCol, cand.endCol);

          const av = readMoney(cand.avail, avScale);
          const ded = readMoney(cand.ded, dedScale);
          const om = readMoney(cand.om, omScale);
          const cf = readMoney(cand.cfads, cfScale);
          const ds = readMoney(cand.ds, dsScale);
          const ad = readMult(cand.adscr);
          const db = readMoney(cand.debt, debtScale);

          if (cf.val !== undefined || ds.val !== undefined || av.val !== undefined) {
            periods.push({
              periodLabel: rawPeriod,
              row: r,
              tableIdx: curTableIdx,
              availabilityPayment: av.val,
              deductions: ded.val,
              omLifecycle: om.val,
              cfads: cf.val,
              debtService: ds.val,
              adscrX: ad.val,
              seniorDebtBalance: db.val,
              refs: {
                availabilityPayment: av.ref,
                cfads: cf.ref,
                debtService: ds.ref,
                adscrX: ad.ref,
              },
            });
          }
        }
        if (periods.length > start) {
          tableCounter.next++;
          if (totAv || totCf || totDs) {
            footings.push({
              sheet: sheet.name,
              tableIdx: curTableIdx,
              start,
              end: periods.length,
              availabilityPayment: totAv,
              cfads: totCf,
              debtService: totDs,
            });
          }
        }
        if (r > maxEndRow) maxEndRow = r;
      }
      rScan = maxEndRow + 1;
      continue;
    }
    rScan++;
  }

  // Period header detection for summary table (RT150-24: skip Variance / Delta / Change columns!)
  const colRanks = new Map<number, number>();
  const projectedCols = new Set<number>();
  const varianceCols = new Set<number>();
  for (let r = 1; r <= Math.min(5, maxRow); r++) {
    for (let c = 2; c <= maxCol; c++) {
      const txt = getCellText(sheet.cells.get(`${colIndexToLetter(c)}${r}`));
      if (!txt) continue;
      if (/\b(?:variance|delta|change|diff|yoy|vs\.?)\b/i.test(txt)) varianceCols.add(c);
      if (PROJECTED_COL_HEADER_RE.test(txt)) projectedCols.add(c);
      const rk = parsePeriodSortRank(txt);
      if (rk !== undefined && !projectedCols.has(c) && !varianceCols.has(c)) colRanks.set(c, rk);
    }
  }
  let bestCol: number | undefined;
  let bestColRank = -1;
  for (const [c, rk] of colRanks.entries()) {
    if (rk >= bestColRank) {
      bestColRank = rk;
      bestCol = c;
    }
  }

  for (let r = 1; r <= maxRow; r++) {
    let labelCol: number | undefined;
    let labelTxt: string | undefined;
    for (let c = 1; c <= Math.min(3, maxCol); c++) {
      if (occupiedCells.has(`${r},${c}`)) continue;
      const txt = getCellText(sheet.cells.get(`${colIndexToLetter(c)}${r}`));
      if (txt && /[A-Za-z]/.test(txt)) {
        labelCol = c;
        labelTxt = txt;
        break;
      }
    }
    if (!labelTxt || labelCol === undefined) continue;
    const matched = matchFieldKey(labelTxt);
    if (!matched) continue;

    const candidateCols: number[] = [];
    if (bestCol !== undefined && bestCol > labelCol && !occupiedCells.has(`${r},${bestCol}`)) candidateCols.push(bestCol);
    for (let c = maxCol; c > labelCol; c--) {
      if (c === bestCol || projectedCols.has(c) || varianceCols.has(c) || occupiedCells.has(`${r},${c}`)) continue;
      candidateCols.push(c);
    }
    if (candidateCols.length === 0) {
      for (let c = maxCol; c > labelCol; c--) {
        if ((projectedCols.has(c) || varianceCols.has(c)) && !occupiedCells.has(`${r},${c}`)) candidateCols.push(c);
      }
    }

    for (const c of candidateCols) {
      const addr = `${colIndexToLetter(c)}${r}`;
      const cell = sheet.cells.get(addr);
      const p = getParsedCellVal(cell);
      if (!p) continue;
      const nf = cell?.numFmt ?? "";
      const nfHasMult = /"[^"]*x[^"]*"/i.test(nf);
      const nfHasYrs = /"[^"]*(?:yrs?|years?)[^"]*"/i.test(nf);
      const nfHasMos = /"[^"]*(?:mos?|months?)[^"]*"/i.test(nf);
      const nfHasDays = /"[^"]*(?:days?)[^"]*"/i.test(nf);
      const isPct = PCT_FIELDS.has(matched.key);
      const isMult = MULT_FIELDS.has(matched.key);
      const isYrs = YEARS_FIELDS.has(matched.key);
      const isNonMoney = NON_MONEY_FIELDS.has(matched.key);

      if (!isNonMoney) {
        if (isPercentFormat(nf) || p.isPercent || p.isBps || p.isMultiple || p.isYears || p.isMonths || p.isDays || nfHasMult || nfHasYrs || nfHasMos || nfHasDays) continue;
      }
      if (isPct) {
        if (p.isMultiple || p.isYears || p.isMonths || p.isDays || nfHasMult || nfHasYrs || nfHasMos || nfHasDays) continue;
        if (!p.isPercent && !isPercentFormat(nf)) {
          if (p.hasExplicitScale || p.hasCurrencySymbol || (nf && detectCurrencyFromNumFmt(nf))) continue;
        }
      }
      if (isMult) {
        if (isPercentFormat(nf) || p.isPercent || p.isBps || p.isYears || p.isMonths || p.isDays || nfHasYrs || nfHasMos || nfHasDays) continue;
        if (p.hasExplicitScale || p.hasCurrencySymbol || (nf && detectCurrencyFromNumFmt(nf))) continue;
      }
      if (isYrs) {
        if (isPercentFormat(nf) || p.isPercent || p.isBps || p.isMultiple || p.isDays || nfHasMult || nfHasDays) continue;
        if (p.hasExplicitScale || p.hasCurrencySymbol || (nf && detectCurrencyFromNumFmt(nf))) continue;
      }

      let finalVal: number;
      if (isPct) {
        // RT150-10: Only treat plain numbers <= 1.0 as percentage-points when label explicitly contains `%` / `pct` / `percent`!
        const lblHasExplicitPct = /%|\bpct\b|\bpercent/i.test(labelTxt);
        if (p.isPercent) finalVal = p.value;
        else if (isPercentFormat(nf)) finalVal = p.value * 100;
        else if (!lblHasExplicitPct && p.value !== 0 && Math.abs(p.value) <= 1.0) finalVal = p.value * 100;
        else finalVal = p.value;
      } else if (isYrs) {
        finalVal = p.isMonths || nfHasMos ? p.value / 12 : p.value;
      } else if (isMult) {
        finalVal = p.value;
      } else {
        const scale = p.hasExplicitScale ? 1 : detectRowScaleMultiplier(labelTxt, bannerScale);
        finalVal = p.value * scale;
      }

      const existing = fields.get(matched.key);
      if (!existing || matched.score > existing.score) {
        fields.set(matched.key, {
          value: finalVal,
          ref: { sheet: sheet.name, address: addr, label: normalizeLabel(labelTxt), sourceKind: "xlsx" },
          score: matched.score,
        });
      }
      break;
    }
  }
}

function pdfCellScaledValue(cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number], tableScale: number, rowLabel: string): number {
  const base = Number(cell.parsed.valueMicro) / 1_000_000;
  if (cell.parsed.scaleMultiplier > 1n || cell.scaleSource !== "none") return base;
  if (cell.appliedScale > 1n) return base * Number(cell.appliedScale);
  return base * detectRowScaleMultiplier(rowLabel, tableScale);
}

function pdfCellUnscaledValue(cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number]): number {
  const rawVal = Number(cell.parsed.valueMicro) / 1_000_000;
  if (cell.scaleSource === "banner" || cell.scaleSource === "row_override") {
    const div = cell.appliedScale > 1n ? Number(cell.appliedScale) : cell.parsed.scaleMultiplier > 1n ? Number(cell.parsed.scaleMultiplier) : 1;
    if (div > 1) return rawVal / div;
  }
  return rawVal;
}

function parsePdfPpp(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  periods: PppConcessionPeriodRow[],
  footings: WaterfallFooting[],
  tableCounter: { next: number },
): void {
  for (const tbl of pdf.tables) {
    const bannerScale = tbl.bannerScale > 1n ? Number(tbl.bannerScale) : 1;
    const hdrs = tbl.headers.map((h) => normalizeLabel(h));
    // RT150-11: Detect PDF Concession Waterfall tables!
    const hasPeriodHdr = hdrs.length > 0 && /\b(?:year|period|operating\s+year|concession\s+year|fiscal\s+year)\b/i.test(hdrs[0]!);
    let avCol: number | undefined;
    let cfCol: number | undefined;
    let dsCol: number | undefined;
    let adCol: number | undefined;
    const wfOffset = hasPeriodHdr ? 1 : 0;
    for (let i = wfOffset; i < hdrs.length; i++) {
      const h = hdrs[i]!;
      const ci = i - wfOffset;
      if (avCol === undefined && /\b(?:availability\s+payment|unitary\s+charge)\b/i.test(h)) avCol = ci;
      else if (cfCol === undefined && /\b(?:cfads|cash\s+flow\s+available)\b/i.test(h)) cfCol = ci;
      else if (dsCol === undefined && /\b(?:debt\s+service|annual\s+ds)\b/i.test(h) && !/\b(?:adscr|dscr|coverage|reserve|dsra)\b/i.test(h)) dsCol = ci;
      else if (adCol === undefined && /\b(?:adscr|dscr)\b/i.test(h)) adCol = ci;
    }
    if (hasPeriodHdr && cfCol !== undefined && (dsCol !== undefined || avCol !== undefined || adCol !== undefined)) {
      const start = periods.length;
      const curTableIdx = tableCounter.next;
      let totAv: ExtractedField | undefined;
      let totCf: ExtractedField | undefined;
      let totDs: ExtractedField | undefined;
      for (const row of tbl.rows) {
        const lbl = normalizeLabel(row.label);
        if (!lbl || SCHED_SUBTOTAL_SKIP_RE.test(lbl)) continue;
        const avC = avCol !== undefined ? row.cells[avCol] : undefined;
        const cfC = row.cells[cfCol];
        const dsC = dsCol !== undefined ? row.cells[dsCol] : undefined;
        const adC = adCol !== undefined ? row.cells[adCol] : undefined;
        if (SCHED_TOTAL_STOP_RE.test(lbl)) {
          if (avC) totAv = { value: pdfCellScaledValue(avC, bannerScale, lbl), ref: { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${row.rowIndex}`, label: lbl, sourceKind: "pdf" }, score: 10 };
          if (cfC) totCf = { value: pdfCellScaledValue(cfC, bannerScale, lbl), ref: { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${row.rowIndex}`, label: lbl, sourceKind: "pdf" }, score: 10 };
          if (dsC) totDs = { value: pdfCellScaledValue(dsC, bannerScale, lbl), ref: { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${row.rowIndex}`, label: lbl, sourceKind: "pdf" }, score: 10 };
          break;
        }
        const av = avC && !avC.parsed.isPercent ? pdfCellScaledValue(avC, bannerScale, lbl) : undefined;
        const cf = cfC && !cfC.parsed.isPercent ? pdfCellScaledValue(cfC, bannerScale, lbl) : undefined;
        const ds = dsC && !dsC.parsed.isPercent ? pdfCellScaledValue(dsC, bannerScale, lbl) : undefined;
        const ad = adC && !adC.parsed.isPercent && !adC.parsed.isZeroDash ? pdfCellUnscaledValue(adC) : undefined;
        if (cf !== undefined || ds !== undefined || av !== undefined) {
          periods.push({
            periodLabel: lbl,
            row: row.rowIndex + 1,
            tableIdx: curTableIdx,
            availabilityPayment: av,
            cfads: cf,
            debtService: ds,
            adscrX: ad,
            refs: {
              availabilityPayment: av !== undefined ? { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${row.rowIndex}`, label: lbl, sourceKind: "pdf" } : undefined,
              cfads: cf !== undefined ? { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${row.rowIndex}`, label: lbl, sourceKind: "pdf" } : undefined,
              debtService: ds !== undefined ? { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${row.rowIndex}`, label: lbl, sourceKind: "pdf" } : undefined,
              adscrX: ad !== undefined ? { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${row.rowIndex}`, label: lbl, sourceKind: "pdf" } : undefined,
            },
          });
        }
      }
      if (periods.length > start) {
        tableCounter.next++;
        if (totAv || totCf || totDs) {
          footings.push({ sheet: `PDF p.${tbl.page}`, tableIdx: curTableIdx, start, end: periods.length, availabilityPayment: totAv, cfads: totCf, debtService: totDs });
        }
      }
      continue;
    }

    // RT150-11: Initialize bestPdfCol = -1 so ["Metric", "Projected", "Actual"] picks Actual (ci=1), NOT Projected (ci=0)!
    const colHdrs = hdrs.length > 1 ? hdrs.slice(1) : hdrs;
    let bestPdfCol = -1;
    let bestPdfRank = -1;
    for (let ci = 0; ci < colHdrs.length; ci++) {
      const ch = colHdrs[ci]!;
      if (PROJECTED_COL_HEADER_RE.test(ch) || /\b(?:variance|delta|change|diff)\b/i.test(ch)) continue;
      const rk = parsePeriodSortRank(ch);
      if (rk !== undefined && rk >= bestPdfRank) {
        bestPdfRank = rk;
        bestPdfCol = ci;
      } else if (bestPdfCol === -1) {
        bestPdfCol = ci;
      }
    }
    if (bestPdfCol === -1) bestPdfCol = 0;

    for (const row of tbl.rows) {
      const lbl = normalizeLabel(row.label);
      if (!lbl || row.cells.length === 0) continue;
      const matched = matchFieldKey(lbl);
      if (!matched) continue;
      const cell = row.cells[Math.min(bestPdfCol, row.cells.length - 1)] ?? row.cells[0]!;
      const raw = cell.rawText.trim();
      const isPct = PCT_FIELDS.has(matched.key);
      const isMult = MULT_FIELDS.has(matched.key);
      const isYrs = YEARS_FIELDS.has(matched.key);
      const isNonMoney = NON_MONEY_FIELDS.has(matched.key);
      const hasCcySym = /[$€£¥₹]|\b(?:USD|EUR|GBP|CHF|CAD|AUD|JPY|INR)\b/i.test(raw);
      const isSuffixScaled = cell.parsed.scaleMultiplier > 1n && cell.scaleSource !== "banner" && cell.scaleSource !== "row_override";
      const isBps = /\bbps\b/i.test(raw);
      const isMosRaw = /\b(?:mos?|months?)\b/i.test(raw);

      // RT150-12: Strict cross-type unit rejection on PDF (`yrs` rejected for ADSCR, `days` rejected for Concession Tail!)
      if (!isNonMoney && (cell.parsed.isPercent || /%|bps|\bx\b|yrs?|years?|mos?|months?|days?/i.test(raw))) continue;
      if (isPct && (hasCcySym || isSuffixScaled || /\bx\b|yrs?|years?|mos?|months?|days?/i.test(raw))) continue;
      if (isMult && (cell.parsed.isPercent || /%|bps|yrs?|years?|mos?|months?|days?/i.test(raw) || hasCcySym || isSuffixScaled)) continue;
      if (isYrs && (cell.parsed.isPercent || /%|bps|\bx\b|\bdays?\b/i.test(raw) || hasCcySym || isSuffixScaled)) continue;

      let val: number;
      if (isNonMoney) {
        const unscaled = pdfCellUnscaledValue(cell);
        if (isPct && isBps) val = unscaled / 100;
        else if (isYrs && isMosRaw) val = unscaled / 12;
        else val = unscaled;
      } else {
        val = pdfCellScaledValue(cell, bannerScale, lbl);
      }

      const existing = fields.get(matched.key);
      if (!existing || matched.score > existing.score) {
        fields.set(matched.key, {
          value: val,
          ref: { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${row.rowIndex}`, label: lbl, sourceKind: "pdf" },
          score: matched.score,
        });
      }
    }
  }

  // RT150-11: Ingest anchored PPP narrative claims with strict unit guards!
  for (const nc of pdf.narrativeClaims ?? []) {
    const lbl = normalizeLabel(nc.label ?? "");
    if (!lbl) continue;
    const matched = matchFieldKey(lbl);
    if (!matched) continue;
    const raw = (nc.rawText ?? "").trim();
    const isPct = PCT_FIELDS.has(matched.key);
    const isMult = MULT_FIELDS.has(matched.key);
    const isYrs = YEARS_FIELDS.has(matched.key);
    const isNonMoney = NON_MONEY_FIELDS.has(matched.key);
    const hasCcySym = /[$€£¥₹]|\b(?:USD|EUR|GBP|CHF|CAD|AUD|JPY|INR)\b/i.test(raw);
    const rawNum = Number(nc.parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(rawNum)) continue;
    if (!isNonMoney && (nc.parsed.isPercent || /%|bps|\bx\b|yrs?|years?|mos?|months?|days?/i.test(raw))) continue;
    if (isPct && (hasCcySym || nc.parsed.scaleMultiplier > 1n || /\bx\b|yrs?|years?|mos?|months?|days?/i.test(raw))) continue;
    if (isMult && (nc.parsed.isPercent || /%|bps|yrs?|years?|mos?|months?|days?/i.test(raw) || hasCcySym || nc.parsed.scaleMultiplier > 1n)) continue;
    if (isYrs && (nc.parsed.isPercent || /%|bps|\bx\b|\bdays?\b/i.test(raw) || hasCcySym || nc.parsed.scaleMultiplier > 1n)) continue;
    const val = isPct && /\bbps\b/i.test(raw) ? rawNum / 100 : isYrs && /\b(?:mos?|months?)\b/i.test(raw) ? rawNum / 12 : rawNum;
    const existing = fields.get(matched.key);
    if (!existing || matched.score > existing.score) {
      fields.set(matched.key, {
        value: val,
        ref: { sheet: `PDF p.${nc.page}`, address: `Claim:${nc.id}`, label: lbl, sourceKind: "pdf" },
        score: matched.score - 5,
      });
    }
  }
}

export function formatPppMoney(v: number | undefined, currency = "USD"): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const ccy = currency.toUpperCase();
  const prefix =
    ccy === "USD" ? "$" :
    ccy === "EUR" ? "€" :
    ccy === "GBP" ? "£" :
    ccy === "JPY" ? "¥" :
    ccy === "INR" ? "₹" :
    ccy === "CAD" ? "CA$" :
    ccy === "AUD" ? "A$" :
    ccy === "NZD" ? "NZ$" :
    ccy === "HKD" ? "HK$" :
    ccy === "SGD" ? "S$" :
    `${ccy} `;
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  if (abs >= 1_000_000_000) return `${sign}${prefix}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${prefix}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${prefix}${(abs / 1_000).toFixed(1)}K`;
  return `${sign}${prefix}${abs.toFixed(2)}`;
}

export function runPppInfraAudit(input: PppInfraAuditInput): PppInfraAuditReport {
  const options = input.options ?? {};
  const sourceKind: "xlsx" | "pdf" | "combined" =
    input.xlsxModel && input.pdfModel ? "combined" : input.xlsxModel ? "xlsx" : "pdf";
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "ppp_concession";

  // RT150-23: Sanitize programmatic threshold options against NaN / Infinity / negative values!
  const safeOpt = (v: number | undefined, def: number, min: number, max: number) =>
    v !== undefined && Number.isFinite(v) && v >= min && v <= max ? v : def;
  const minAdscrX = safeOpt(options.minAdscrX, 1.20, 0.5, 5.0);
  const minLlcrX = safeOpt(options.minLlcrX, 1.25, 0.5, 5.0);
  const minTailYears = safeOpt(options.minTailYears, 3.0, 0, 50);
  const maxDeductionPct = safeOpt(options.maxDeductionPct, 2.0, 0, 50);
  const minDsraPct = safeOpt(options.minDsraPct, 100.0, 0, 300);

  // RT150-20: Prioritize explicit PPP sheet row 1..6 banners BEFORE non-PPP sheet numFmt!
  let currency = options.currency?.toUpperCase() || "";
  if (!currency && input.xlsxModel) {
    const sheets = input.xlsxModel.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    const orderedSheets = [
      ...sheets.filter((s) => EXPLICIT_PPP_SHEET_RE.test(s.name)),
      ...sheets.filter((s) => !EXPLICIT_PPP_SHEET_RE.test(s.name)),
    ];
    for (const s of orderedSheets) {
      for (const cell of s.cells.values()) {
        if (cell.row <= 6) {
          const txt = getCellText(cell);
          if (txt) {
            const c = detectCurrencyFromBanner(txt);
            if (c) { currency = c; break; }
          }
        }
      }
      if (currency) break;
    }
    if (!currency) {
      for (const s of orderedSheets) {
        for (const cell of s.cells.values()) {
          const nfCcy = detectCurrencyFromNumFmt(cell.numFmt);
          if (nfCcy) { currency = nfCcy; break; }
        }
        if (currency) break;
      }
    }
  }
  if (!currency && input.pdfModel) {
    for (const tbl of input.pdfModel.tables) {
      for (const pr of [tbl.title ?? "", ...tbl.headers]) {
        if (!pr) continue;
        const c = detectCurrencyFromBanner(pr);
        if (c) { currency = c; break; }
      }
      if (currency) break;
    }
    if (!currency) {
      for (const tbl of input.pdfModel.tables) {
        for (const row of tbl.rows) {
          for (const cell of row.cells) {
            const c = detectCurrencyFromBanner(cell.rawText);
            if (c) { currency = c; break; }
          }
          if (currency) break;
        }
        if (currency) break;
      }
    }
  }
  if (!currency) currency = "USD";

  const fields = new Map<FieldKey, ExtractedField>();
  const periods: PppConcessionPeriodRow[] = [];
  const footings: WaterfallFooting[] = [];
  const checks: PppInfraAuditCheck[] = [];
  const warnings: string[] = [];
  const tableCounter = { next: 0 };
  let explicitSheetsCount = 0;

  if (input.xlsxModel) {
    const sheets = input.xlsxModel.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    const explicitSheets = sheets.filter((s) => EXPLICIT_PPP_SHEET_RE.test(s.name));
    explicitSheetsCount = explicitSheets.length;

    const parsedSheets = sheets.map((s) => {
      const sFields = new Map<FieldKey, ExtractedField>();
      const sRows: PppConcessionPeriodRow[] = [];
      const sFootings: WaterfallFooting[] = [];
      parseSheetFieldsAndWaterfall(s, sFields, sRows, sFootings, tableCounter);
      let sCore = 0;
      for (const k of CORE_PPP_ANCHORS) if (sFields.has(k)) sCore++;
      const sRank = parsePeriodSortRank(s.name) ?? 0;
      return { sheet: s, sFields, sRows, sFootings, sCore, sRank, isExplicit: EXPLICIT_PPP_SHEET_RE.test(s.name) };
    });
    parsedSheets.sort((a, b) => {
      if ((b.isExplicit ? 1 : 0) !== (a.isExplicit ? 1 : 0)) return (b.isExplicit ? 1 : 0) - (a.isExplicit ? 1 : 0);
      if (b.sRank !== a.sRank) return b.sRank - a.sRank;
      return b.sCore - a.sCore;
    });
    const primaryPs = parsedSheets[0];
    const primaryRank = primaryPs?.sRank ?? 0;
    const rankPool = explicitSheets.length > 0 ? parsedSheets.filter((p) => p.isExplicit) : parsedSheets;
    const maxRank = rankPool.reduce((mx, p) => Math.max(mx, p.sRank), 0);
    const activeSheetNames = new Set<string>();
    for (const ps of parsedSheets) {
      if (primaryRank > 0 && ps.sRank > 0 && ps.sRank !== primaryRank) continue;
      if (maxRank > 0 && ps.sRank > 0 && ps.sRank < maxRank) continue;
      if (primaryPs?.isExplicit && primaryRank === 0 && !ps.isExplicit && ps.sRank > 0) continue;
      // RT150-25: Skip explicitly prior/archived non-explicit sheets when an explicit PPP sheet exists!
      if (primaryPs?.isExplicit && !ps.isExplicit && /\b(?:prior|old|archive|historical|backup)\b/i.test(ps.sheet.name)) continue;
      let contributed = ps.isExplicit;
      for (const [k, v] of ps.sFields.entries()) {
        if (!fields.has(k)) {
          fields.set(k, v);
          contributed = true;
        }
      }
      const offsetStart = periods.length;
      if (ps.sRows.length > 0) contributed = true;
      periods.push(...ps.sRows);
      for (const f of ps.sFootings) footings.push({ ...f, start: f.start + offsetStart, end: f.end + offsetStart });
      if (contributed) activeSheetNames.add(ps.sheet.name);
    }

    const sheetsToScan = activeSheetNames.size > 0 ? sheets.filter((s) => activeSheetNames.has(s.name)) : sheets;
    let errIdx = 0;
    for (const s of sheetsToScan) {
      for (const [addr, cell] of s.cells.entries()) {
        const err = cellHasError(cell);
        if (err) {
          errIdx++;
          if (errIdx <= 20) {
            checks.push({
              id: `PPP-ERR-${errIdx}`,
              kind: "PPP_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency,
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. PPP concession ADSCR, LLCR & reserve proofs cannot be certified with broken formulas.`,
              refs: [{ sheet: s.name, address: addr, label: err, sourceKind: "xlsx" }],
            });
          }
        }
      }
    }
  }

  if (input.pdfModel) {
    parsePdfPpp(input.pdfModel, fields, periods, footings, tableCounter);
  }

  let distinctiveCount = 0;
  for (const k of DISTINCTIVE_PPP_ANCHORS) if (fields.has(k)) distinctiveCount++;
  let coreAnchorCount = 0;
  for (const k of CORE_PPP_ANCHORS) if (fields.has(k)) coreAnchorCount++;

  // RT150-08: Check BOTH xlsxModel AND pdfModel against NON_PPP_EXCLUSION_RE, and require actual PPP availability/concession anchors (NOT bare explicitSheetsCount alone!) to override!
  let hasNonPppDomain = false;
  if (input.xlsxModel) {
    for (const s of input.xlsxModel.sheets) {
      if (/^_crossfoot_/i.test(s.name)) continue;
      if (NON_PPP_EXCLUSION_RE.test(s.name)) { hasNonPppDomain = true; break; }
      for (const cell of s.cells.values()) {
        if (cell.row <= 3) {
          const t = getCellText(cell);
          if (t && NON_PPP_EXCLUSION_RE.test(t)) { hasNonPppDomain = true; break; }
        }
      }
      if (hasNonPppDomain) break;
    }
  }
  if (!hasNonPppDomain && input.pdfModel) {
    for (const tbl of input.pdfModel.tables) {
      if (tbl.title && NON_PPP_EXCLUSION_RE.test(tbl.title)) { hasNonPppDomain = true; break; }
      for (const h of tbl.headers) {
        if (NON_PPP_EXCLUSION_RE.test(h)) { hasNonPppDomain = true; break; }
      }
      if (hasNonPppDomain) break;
    }
  }
  const hasHardPppAnchor =
    fields.has("grossAvailabilityPayment") ||
    fields.has("netAvailabilityPayment") ||
    fields.has("performanceDeductions") ||
    fields.has("handbackReserveBalance");

  if (
    (hasNonPppDomain && !hasHardPppAnchor) ||
    (distinctiveCount === 0 && !(explicitSheetsCount > 0 && periods.length > 0)) ||
    (coreAnchorCount < 2 && periods.length === 0)
  ) {
    warnings.push(
      "Insufficient PPP / P3 Infrastructure Concession anchors detected (need >= 1 distinctive anchor among Availability Payment, Performance Deductions, ADSCR, LLCR, PLCR, Concession Tail, DSRA, MMRA, or Handback Reserve + >= 1 supporting metric or Concession Waterfall Schedule).",
    );
    const hasRelevantErrors = (explicitSheetsCount > 0 || distinctiveCount > 0) && checks.some((c) => c.status === "FAIL");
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
        schedulePeriodCount: 0,
        pppScore: 0,
        pppGrade: "F",
      },
      checks: keptChecks,
      periods: [],
      warnings,
    };
  }

  const getVal = (k: FieldKey): number | undefined => fields.get(k)?.value;
  const getRef = (k: FieldKey): PppInfraCellRef | undefined => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): PppInfraCellRef[] =>
    keys.map((k) => getRef(k)).filter((r): r is PppInfraCellRef => r !== undefined);

  const hasExplicitMat = options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0;
  const scaleBase = Math.max(
    Math.abs(getVal("seniorDebtOutstanding") ?? 0),
    Math.abs(getVal("totalProjectCapex") ?? 0),
    Math.abs(getVal("grossAvailabilityPayment") ?? 0),
    Math.abs(getVal("cfads") ?? 0),
    1,
  );
  const moneyTol = hasExplicitMat ? options.materiality! : Math.max(1000, scaleBase * 0.001);

  const addCheck = (chk: Omit<PppInfraAuditCheck, "severity"> & { severity?: "GREEN" | "AMBER" | "RED" }) => {
    const severity: "GREEN" | "AMBER" | "RED" =
      chk.severity ?? (chk.status === "PASS" ? "GREEN" : chk.status === "WARNING" ? "AMBER" : "RED");
    checks.push({ ...chk, severity });
  };

  const grossAvailabilityPayment = getVal("grossAvailabilityPayment");
  const performanceDeductions = getVal("performanceDeductions");
  const netAvailabilityPayment = getVal("netAvailabilityPayment");
  const deductionRatePct = getVal("deductionRatePct");
  const availabilityPct = getVal("availabilityPct");
  const omCosts = getVal("omCosts");
  const spvAdminCosts = getVal("spvAdminCosts");
  const lifecycleMajorMaint = getVal("lifecycleMajorMaint");
  const cfads = getVal("cfads");
  const seniorInterestExpense = getVal("seniorInterestExpense");
  const scheduledPrincipalAmort = getVal("scheduledPrincipalAmort");
  const annualDebtService = getVal("annualDebtService");
  const adscrX = getVal("adscrX");
  const seniorDebtOutstanding = getVal("seniorDebtOutstanding");
  const npvCfadsLoanLife = getVal("npvCfadsLoanLife");
  const npvCfadsProjectLife = getVal("npvCfadsProjectLife");
  const llcrX = getVal("llcrX");
  const plcrX = getVal("plcrX");
  const remainingConcessionYears = getVal("remainingConcessionYears");
  const remainingDebtTenorYears = getVal("remainingDebtTenorYears");
  const concessionTailYears = getVal("concessionTailYears");
  const totalProjectCapex = getVal("totalProjectCapex");
  const actualCapex = getVal("actualCapex");
  const debtGearingPct = getVal("debtGearingPct");
  const dsraBalance = getVal("dsraBalance");
  const dsraTarget = getVal("dsraTarget");
  const dsraFundingRatioPct = getVal("dsraFundingRatioPct");
  const mmraBalance = getVal("mmraBalance");
  const mmraTarget = getVal("mmraTarget");
  const mmraFundingRatioPct = getVal("mmraFundingRatioPct");
  const handbackReserveBalance = getVal("handbackReserveBalance");
  const handbackObligation = getVal("handbackObligation");
  const handbackFundingPct = getVal("handbackFundingPct");

  const primarySheet = fields.values().next().value?.ref.sheet ?? input.xlsxModel?.sheets[0]?.name ?? "PPP_Concession";

  // ── 0. SIGN & POSITIVITY INTEGRITY (RT150-05: includes NPV Loan/Proj Life, Concession Life, Debt Tenor, Project CapEx & Actual CapEx with proper units!) ──
  const nonPosChecks: Array<[string, FieldKey, string, number | undefined, boolean, PppInfraAuditCheck["unit"]]> = [
    ["PPP-GROSS-AVAIL-NONPOS", "grossAvailabilityPayment", "Gross Availability Payment", grossAvailabilityPayment, true, "MONEY"],
    ["PPP-NET-AVAIL-NEG", "netAvailabilityPayment", "Net Availability Payment", netAvailabilityPayment, false, "MONEY"],
    ["PPP-INTEREST-NONPOS", "seniorInterestExpense", "Senior Interest Expense", seniorInterestExpense, true, "MONEY"],
    ["PPP-AMORT-NEG", "scheduledPrincipalAmort", "Scheduled Principal Amortization", scheduledPrincipalAmort, false, "MONEY"],
    ["PPP-DEBT-SVC-NONPOS", "annualDebtService", "Annual Debt Service", annualDebtService, true, "MONEY"],
    ["PPP-DEBT-NONPOS", "seniorDebtOutstanding", "Senior Debt Outstanding", seniorDebtOutstanding, true, "MONEY"],
    ["PPP-NPV-LOAN-NONPOS", "npvCfadsLoanLife", "NPV of CFADS (Loan Life)", npvCfadsLoanLife, true, "MONEY"],
    ["PPP-NPV-PROJ-NONPOS", "npvCfadsProjectLife", "NPV of CFADS (Project Life)", npvCfadsProjectLife, true, "MONEY"],
    ["PPP-CONC-LIFE-NONPOS", "remainingConcessionYears", "Remaining Concession Life", remainingConcessionYears, true, "YEARS"],
    ["PPP-DEBT-TENOR-NEG", "remainingDebtTenorYears", "Remaining Senior Debt Tenor", remainingDebtTenorYears, false, "YEARS"],
    ["PPP-CAPEX-NONPOS", "totalProjectCapex", "Total Project CapEx", totalProjectCapex, true, "MONEY"],
    ["PPP-ACTUAL-CAPEX-NONPOS", "actualCapex", "Actual Project CapEx", actualCapex, true, "MONEY"],
    ["PPP-DSRA-NEG", "dsraBalance", "DSRA Balance", dsraBalance, false, "MONEY"],
    ["PPP-DSRA-TGT-NONPOS", "dsraTarget", "DSRA Target", dsraTarget, true, "MONEY"],
    ["PPP-MMRA-NEG", "mmraBalance", "MMRA Balance", mmraBalance, false, "MONEY"],
    ["PPP-MMRA-TGT-NONPOS", "mmraTarget", "MMRA Target", mmraTarget, true, "MONEY"],
    ["PPP-HANDBACK-NEG", "handbackReserveBalance", "Handback Reserve Balance", handbackReserveBalance, false, "MONEY"],
    ["PPP-HANDBACK-OBL-NONPOS", "handbackObligation", "Handback Obligation", handbackObligation, true, "MONEY"],
  ];
  for (const [id, fk, lbl, val, mustBePos, unit] of nonPosChecks) {
    if (val !== undefined && (mustBePos ? val <= 0 : val < 0)) {
      const disp = unit === "YEARS" ? `${val.toFixed(1)} yrs` : formatPppMoney(val, currency);
      addCheck({
        id,
        kind: fk.includes("Avail") ? "PPP_AVAILABILITY_REVENUE" : fk.includes("dsra") || fk.includes("mmra") || fk.includes("handback") || fk.includes("Capex") ? "PPP_RESERVES_HANDBACK" : "PPP_DEBT_COVERAGES",
        sheetName: getRef(fk)?.sheet ?? primarySheet,
        category: "Sign & Domain Integrity",
        title: `${lbl} Must Be ${mustBePos ? "Positive" : "Non-Negative"}`,
        expectedValue: 0,
        actualValue: val,
        variance: val,
        unit,
        currency,
        status: "FAIL",
        detail: `${lbl} (${disp}) violates sign/positivity constraint.`,
        refs: collectRefs(fk),
      });
    }
  }

  // ── 1. AVAILABILITY PAYMENT & PERFORMANCE DEDUCTIONS ──
  const absDed = performanceDeductions !== undefined ? Math.abs(performanceDeductions) : undefined;
  if (grossAvailabilityPayment !== undefined && absDed !== undefined && netAvailabilityPayment !== undefined) {
    const expNet = grossAvailabilityPayment - absDed;
    const diff = netAvailabilityPayment - expNet;
    const revTol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(grossAvailabilityPayment) * 0.005);
    addCheck({
      id: "PPP-AVAIL-BRIDGE",
      kind: "PPP_AVAILABILITY_REVENUE",
      sheetName: getRef("netAvailabilityPayment")?.sheet ?? primarySheet,
      category: "Availability Payment & Deductions",
      title: "Availability Payment Bridge (Gross Unitary Charge − Performance Deductions = Net)",
      expectedValue: expNet,
      actualValue: netAvailabilityPayment,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= revTol ? "PASS" : "FAIL",
      detail: `Gross (${formatPppMoney(grossAvailabilityPayment, currency)}) − Deductions (${formatPppMoney(absDed, currency)}) = ${formatPppMoney(expNet, currency)} vs Reported ${formatPppMoney(netAvailabilityPayment, currency)}.`,
      refs: collectRefs("grossAvailabilityPayment", "performanceDeductions", "netAvailabilityPayment"),
    });
  }

  let computedDedPct: number | undefined;
  if (grossAvailabilityPayment !== undefined && grossAvailabilityPayment > 0 && absDed !== undefined) {
    computedDedPct = (absDed / grossAvailabilityPayment) * 100;
    if (deductionRatePct !== undefined) {
      const diff = deductionRatePct - computedDedPct;
      addCheck({
        id: "PPP-DEDUCTION-RATE-PROOF",
        kind: "PPP_AVAILABILITY_REVENUE",
        sheetName: getRef("deductionRatePct")?.sheet ?? primarySheet,
        category: "Availability Payment & Deductions",
        title: "Availability Deduction Rate Proof (|Deductions| / Gross Availability Payment)",
        expectedValue: computedDedPct,
        actualValue: deductionRatePct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.1 ? "PASS" : "FAIL",
        detail: `Computed Deduction Rate = ${computedDedPct.toFixed(2)}% vs Reported ${deductionRatePct.toFixed(2)}%.`,
        refs: collectRefs("performanceDeductions", "grossAvailabilityPayment", "deductionRatePct"),
      });
    }
  }
  const effDedPct =
    computedDedPct !== undefined && deductionRatePct !== undefined
      ? Math.max(computedDedPct, deductionRatePct)
      : (deductionRatePct ?? computedDedPct);
  if (effDedPct !== undefined) {
    const status: PppInfraCheckStatus = effDedPct > 5.0 || effDedPct < 0 ? "FAIL" : effDedPct > maxDeductionPct ? "WARNING" : "PASS";
    addCheck({
      id: "PPP-DEDUCTION-GATE",
      kind: "PPP_AVAILABILITY_REVENUE",
      sheetName: getRef("deductionRatePct")?.sheet ?? getRef("performanceDeductions")?.sheet ?? primarySheet,
      category: "Availability Payment & Deductions",
      title: `Performance Deduction Threshold (<= ${maxDeductionPct.toFixed(1)}%, non-overridable FAIL > 5.0%)`,
      expectedValue: maxDeductionPct,
      actualValue: effDedPct,
      variance: effDedPct - maxDeductionPct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Performance Deductions (${effDedPct.toFixed(2)}%) stay well within <= ${maxDeductionPct.toFixed(1)}% concession operating band.`
          : status === "WARNING"
            ? `WATCH: Performance Deductions (${effDedPct.toFixed(2)}%) exceed warning threshold ${maxDeductionPct.toFixed(1)}%.`
            : `CONCESSION DEFAULT TRIGGER: Performance Deductions (${effDedPct.toFixed(2)}%) exceed 5.0% termination ceiling!`,
      refs: collectRefs("deductionRatePct", "performanceDeductions", "grossAvailabilityPayment"),
    });
  }

  if (availabilityPct !== undefined) {
    const status: PppInfraCheckStatus = availabilityPct < 95.0 || availabilityPct > 100.0 ? "FAIL" : availabilityPct < 98.0 ? "WARNING" : "PASS";
    addCheck({
      id: "PPP-UPTIME-GATE",
      kind: "PPP_AVAILABILITY_REVENUE",
      sheetName: getRef("availabilityPct")?.sheet ?? primarySheet,
      category: "Availability Payment & Deductions",
      title: "Asset Availability / Uptime Gate (>= 98.0%, FAIL < 95.0%)",
      expectedValue: 98.0,
      actualValue: availabilityPct,
      variance: availabilityPct - 98.0,
      unit: "PCT",
      currency,
      status,
      detail: `Asset Availability Uptime = ${availabilityPct.toFixed(2)}% (target >= 98.0%).`,
      refs: collectRefs("availabilityPct"),
    });
  }

  // RT150-13 + RT150-24: Trigger PPP-CFADS-PROOF whenever ANY cost component is present, and respect MMRA release sign when omCosts is positive!
  const effNetAvail = netAvailabilityPayment ?? (grossAvailabilityPayment !== undefined ? grossAvailabilityPayment - (absDed ?? 0) : undefined);
  if (effNetAvail !== undefined && cfads !== undefined && (omCosts !== undefined || spvAdminCosts !== undefined || lifecycleMajorMaint !== undefined)) {
    const expAbs = effNetAvail - Math.abs(omCosts ?? 0) - Math.abs(spvAdminCosts ?? 0) - Math.abs(lifecycleMajorMaint ?? 0);
    const expSignedRelease =
      omCosts !== undefined && omCosts > 0 && lifecycleMajorMaint !== undefined && lifecycleMajorMaint < 0
        ? effNetAvail - omCosts - Math.abs(spvAdminCosts ?? 0) - lifecycleMajorMaint
        : expAbs;
    const expCfads = Math.abs(cfads - expSignedRelease) < Math.abs(cfads - expAbs) ? expSignedRelease : expAbs;
    const diff = cfads - expCfads;
    const cfTol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(effNetAvail) * 0.005);
    addCheck({
      id: "PPP-CFADS-PROOF",
      kind: "PPP_AVAILABILITY_REVENUE",
      sheetName: getRef("cfads")?.sheet ?? primarySheet,
      category: "Availability Payment & Deductions",
      title: "CFADS Bridge (Net Availability − O&M − SPV Admin − Lifecycle Maint)",
      expectedValue: expCfads,
      actualValue: cfads,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= cfTol ? "PASS" : "FAIL",
      detail: `Expected CFADS = ${formatPppMoney(expCfads, currency)} vs Reported ${formatPppMoney(cfads, currency)}.`,
      refs: collectRefs("netAvailabilityPayment", "omCosts", "spvAdminCosts", "lifecycleMajorMaint", "cfads"),
    });
  }

  // ── 2. SENIOR DEBT SERVICE, ADSCR, LLCR, PLCR & CONCESSION TAIL ──
  if (seniorInterestExpense !== undefined && scheduledPrincipalAmort !== undefined && annualDebtService !== undefined) {
    const expDs = seniorInterestExpense + scheduledPrincipalAmort;
    const diff = annualDebtService - expDs;
    const dsTol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(expDs) * 0.005);
    addCheck({
      id: "PPP-DEBT-SVC-PROOF",
      kind: "PPP_DEBT_COVERAGES",
      sheetName: getRef("annualDebtService")?.sheet ?? primarySheet,
      category: "Senior Debt Coverages & Tail",
      title: "Annual Debt Service Proof (Senior Interest + Scheduled Principal Amort)",
      expectedValue: expDs,
      actualValue: annualDebtService,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= dsTol ? "PASS" : "FAIL",
      detail: `Interest + Principal = ${formatPppMoney(expDs, currency)} vs Reported Debt Service ${formatPppMoney(annualDebtService, currency)}.`,
      refs: collectRefs("seniorInterestExpense", "scheduledPrincipalAmort", "annualDebtService"),
    });
  }

  const effDebtService =
    annualDebtService ??
    (seniorInterestExpense !== undefined && scheduledPrincipalAmort !== undefined ? seniorInterestExpense + scheduledPrincipalAmort : undefined);
  let computedAdscr: number | undefined;
  if (cfads !== undefined && effDebtService !== undefined && effDebtService > 0) {
    computedAdscr = cfads / effDebtService;
    if (adscrX !== undefined) {
      const diff = adscrX - computedAdscr;
      addCheck({
        id: "PPP-ADSCR-PROOF",
        kind: "PPP_DEBT_COVERAGES",
        sheetName: getRef("adscrX")?.sheet ?? primarySheet,
        category: "Senior Debt Coverages & Tail",
        title: "Annual Debt Service Coverage Ratio Proof (CFADS / Annual Debt Service)",
        expectedValue: computedAdscr,
        actualValue: adscrX,
        variance: diff,
        unit: "MULTIPLE",
        currency,
        status: Math.abs(diff) <= 0.02 ? "PASS" : "FAIL",
        detail: `CFADS / Debt Service = ${computedAdscr.toFixed(2)}x vs Reported ${adscrX.toFixed(2)}x.`,
        refs: collectRefs("cfads", "annualDebtService", "adscrX"),
      });
    }
  }
  const effAdscr = computedAdscr !== undefined && adscrX !== undefined ? Math.min(computedAdscr, adscrX) : (adscrX ?? computedAdscr);
  if (effAdscr !== undefined) {
    const status: PppInfraCheckStatus = effAdscr < 1.05 ? "FAIL" : effAdscr < minAdscrX ? "WARNING" : "PASS";
    addCheck({
      id: "PPP-ADSCR-GATE",
      kind: "PPP_DEBT_COVERAGES",
      sheetName: getRef("adscrX")?.sheet ?? primarySheet,
      category: "Senior Debt Coverages & Tail",
      title: `ADSCR Distribution Lock-Up / Default Gate (>= ${minAdscrX.toFixed(2)}x, non-overridable FAIL < 1.05x)`,
      expectedValue: minAdscrX,
      actualValue: effAdscr,
      variance: effAdscr - minAdscrX,
      unit: "MULTIPLE",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: ADSCR (${effAdscr.toFixed(2)}x) clears >= ${minAdscrX.toFixed(2)}x equity distribution lock-up covenant.`
          : status === "WARNING"
            ? `LOCK-UP WATCH: ADSCR (${effAdscr.toFixed(2)}x) is below ${minAdscrX.toFixed(2)}x distribution lock-up trigger.`
            : `EVENT OF DEFAULT: ADSCR (${effAdscr.toFixed(2)}x) breached 1.05x non-overridable PPP floor!`,
      refs: collectRefs("adscrX", "cfads", "annualDebtService"),
    });
  }

  let computedLlcr: number | undefined;
  if (npvCfadsLoanLife !== undefined && seniorDebtOutstanding !== undefined && seniorDebtOutstanding > 0) {
    computedLlcr = npvCfadsLoanLife / seniorDebtOutstanding;
    if (llcrX !== undefined) {
      const diff = llcrX - computedLlcr;
      addCheck({
        id: "PPP-LLCR-PROOF",
        kind: "PPP_DEBT_COVERAGES",
        sheetName: getRef("llcrX")?.sheet ?? primarySheet,
        category: "Senior Debt Coverages & Tail",
        title: "Loan Life Coverage Ratio Proof (NPV CFADS Loan Life / Senior Debt)",
        expectedValue: computedLlcr,
        actualValue: llcrX,
        variance: diff,
        unit: "MULTIPLE",
        currency,
        status: Math.abs(diff) <= 0.03 ? "PASS" : "FAIL",
        detail: `NPV Loan Life CFADS / Senior Debt = ${computedLlcr.toFixed(2)}x vs Reported ${llcrX.toFixed(2)}x.`,
        refs: collectRefs("npvCfadsLoanLife", "seniorDebtOutstanding", "llcrX"),
      });
    }
  }
  const effLlcr = computedLlcr !== undefined && llcrX !== undefined ? Math.min(computedLlcr, llcrX) : (llcrX ?? computedLlcr);
  if (effLlcr !== undefined) {
    const status: PppInfraCheckStatus = effLlcr < 1.10 ? "FAIL" : effLlcr < minLlcrX ? "WARNING" : "PASS";
    addCheck({
      id: "PPP-LLCR-GATE",
      kind: "PPP_DEBT_COVERAGES",
      sheetName: getRef("llcrX")?.sheet ?? primarySheet,
      category: "Senior Debt Coverages & Tail",
      title: `LLCR Covenant Gate (>= ${minLlcrX.toFixed(2)}x, non-overridable FAIL < 1.10x)`,
      expectedValue: minLlcrX,
      actualValue: effLlcr,
      variance: effLlcr - minLlcrX,
      unit: "MULTIPLE",
      currency,
      status,
      detail: `LLCR = ${effLlcr.toFixed(2)}x (target >= ${minLlcrX.toFixed(2)}x, default < 1.10x).`,
      refs: collectRefs("llcrX", "npvCfadsLoanLife", "seniorDebtOutstanding"),
    });
  }

  let computedPlcr: number | undefined;
  if (npvCfadsProjectLife !== undefined && seniorDebtOutstanding !== undefined && seniorDebtOutstanding > 0) {
    computedPlcr = npvCfadsProjectLife / seniorDebtOutstanding;
    if (plcrX !== undefined) {
      const diff = plcrX - computedPlcr;
      addCheck({
        id: "PPP-PLCR-PROOF",
        kind: "PPP_DEBT_COVERAGES",
        sheetName: getRef("plcrX")?.sheet ?? primarySheet,
        category: "Senior Debt Coverages & Tail",
        title: "Project Life Coverage Ratio Proof (NPV CFADS Project Life / Senior Debt)",
        expectedValue: computedPlcr,
        actualValue: plcrX,
        variance: diff,
        unit: "MULTIPLE",
        currency,
        status: Math.abs(diff) <= 0.03 ? "PASS" : "FAIL",
        detail: `NPV Project Life CFADS / Senior Debt = ${computedPlcr.toFixed(2)}x vs Reported ${plcrX.toFixed(2)}x.`,
        refs: collectRefs("npvCfadsProjectLife", "seniorDebtOutstanding", "plcrX"),
      });
    }
  }
  const effPlcr = computedPlcr !== undefined && plcrX !== undefined ? Math.min(computedPlcr, plcrX) : (plcrX ?? computedPlcr);
  if (effPlcr !== undefined) {
    const status: PppInfraCheckStatus = effPlcr < 1.15 ? "FAIL" : effPlcr < 1.35 ? "WARNING" : "PASS";
    addCheck({
      id: "PPP-PLCR-GATE",
      kind: "PPP_DEBT_COVERAGES",
      sheetName: getRef("plcrX")?.sheet ?? primarySheet,
      category: "Senior Debt Coverages & Tail",
      title: "PLCR Coverage Gate (>= 1.35x, FAIL < 1.15x)",
      expectedValue: 1.35,
      actualValue: effPlcr,
      variance: effPlcr - 1.35,
      unit: "MULTIPLE",
      currency,
      status,
      detail: `PLCR = ${effPlcr.toFixed(2)}x (target >= 1.35x).`,
      refs: collectRefs("plcrX", "npvCfadsProjectLife", "seniorDebtOutstanding"),
    });
  }

  // RT150-14: Check BOTH effective AND computed NPV monotonicity so understated reported LLCR NEVER masks an inverted NPV (NPV_Proj < NPV_Loan)!
  if (effPlcr !== undefined && effLlcr !== undefined) {
    const computedInverted = computedPlcr !== undefined && computedLlcr !== undefined && computedPlcr + 0.005 < computedLlcr;
    const effectiveInverted = effPlcr + 0.005 < effLlcr;
    const status: PppInfraCheckStatus = !computedInverted && !effectiveInverted ? "PASS" : "FAIL";
    const dispPlcr = computedInverted ? computedPlcr! : effPlcr;
    const dispLlcr = computedInverted ? computedLlcr! : effLlcr;
    addCheck({
      id: "PPP-PLCR-GE-LLCR",
      kind: "PPP_DEBT_COVERAGES",
      sheetName: getRef("plcrX")?.sheet ?? getRef("llcrX")?.sheet ?? primarySheet,
      category: "Senior Debt Coverages & Tail",
      title: "Structural Monotonicity Invariant (PLCR >= LLCR)",
      expectedValue: dispLlcr,
      actualValue: dispPlcr,
      variance: dispPlcr - dispLlcr,
      unit: "MULTIPLE",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: PLCR (${dispPlcr.toFixed(2)}x) >= LLCR (${dispLlcr.toFixed(2)}x) confirms positive concession tail value.`
          : `STRUCTURAL BREAK: PLCR (${dispPlcr.toFixed(2)}x) < LLCR (${dispLlcr.toFixed(2)}x) — negative post-debt cash flow or inverted NPV!`,
      refs: collectRefs("plcrX", "llcrX", "npvCfadsProjectLife", "npvCfadsLoanLife"),
    });
  }

  let computedTail: number | undefined;
  if (remainingConcessionYears !== undefined && remainingDebtTenorYears !== undefined) {
    computedTail = remainingConcessionYears - remainingDebtTenorYears;
    if (concessionTailYears !== undefined) {
      const diff = concessionTailYears - computedTail;
      addCheck({
        id: "PPP-TAIL-PROOF",
        kind: "PPP_DEBT_COVERAGES",
        sheetName: getRef("concessionTailYears")?.sheet ?? primarySheet,
        category: "Senior Debt Coverages & Tail",
        title: "Concession Tail Proof (Remaining Concession Life − Remaining Debt Tenor)",
        expectedValue: computedTail,
        actualValue: concessionTailYears,
        variance: diff,
        unit: "YEARS",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Remaining Concession (${remainingConcessionYears.toFixed(1)}y) − Debt Tenor (${remainingDebtTenorYears.toFixed(1)}y) = ${computedTail.toFixed(1)}y vs Reported ${concessionTailYears.toFixed(1)}y.`,
        refs: collectRefs("remainingConcessionYears", "remainingDebtTenorYears", "concessionTailYears"),
      });
    }
  }
  const effTail = computedTail !== undefined && concessionTailYears !== undefined ? Math.min(computedTail, concessionTailYears) : (concessionTailYears ?? computedTail);
  if (effTail !== undefined) {
    const status: PppInfraCheckStatus = effTail < 1.0 ? "FAIL" : effTail < minTailYears ? "WARNING" : "PASS";
    addCheck({
      id: "PPP-TAIL-GATE",
      kind: "PPP_DEBT_COVERAGES",
      sheetName: getRef("concessionTailYears")?.sheet ?? getRef("remainingConcessionYears")?.sheet ?? primarySheet,
      category: "Senior Debt Coverages & Tail",
      title: `Concession Tail Protection Gate (>= ${minTailYears.toFixed(1)} yrs, non-overridable FAIL < 1.0 yr)`,
      expectedValue: minTailYears,
      actualValue: effTail,
      variance: effTail - minTailYears,
      unit: "YEARS",
      currency,
      status,
      detail: `Concession Tail = ${effTail.toFixed(2)} yrs (refinancing/tail cushion >= ${minTailYears.toFixed(1)} yrs).`,
      refs: collectRefs("concessionTailYears", "remainingConcessionYears", "remainingDebtTenorYears"),
    });
  }

  let computedGearing: number | undefined;
  if (seniorDebtOutstanding !== undefined && totalProjectCapex !== undefined && totalProjectCapex > 0) {
    computedGearing = (seniorDebtOutstanding / totalProjectCapex) * 100;
    if (debtGearingPct !== undefined) {
      const diff = debtGearingPct - computedGearing;
      addCheck({
        id: "PPP-GEARING-PROOF",
        kind: "PPP_DEBT_COVERAGES",
        sheetName: getRef("debtGearingPct")?.sheet ?? primarySheet,
        category: "Senior Debt Coverages & Tail",
        title: "Project Debt Gearing Proof (Senior Debt / Total Project CapEx)",
        expectedValue: computedGearing,
        actualValue: debtGearingPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Senior Debt / Project CapEx = ${computedGearing.toFixed(2)}% vs Reported ${debtGearingPct.toFixed(2)}%.`,
        refs: collectRefs("seniorDebtOutstanding", "totalProjectCapex", "debtGearingPct"),
      });
    }
  }
  const effGearing = computedGearing !== undefined && debtGearingPct !== undefined ? Math.max(computedGearing, debtGearingPct) : (debtGearingPct ?? computedGearing);
  if (effGearing !== undefined) {
    const status: PppInfraCheckStatus = effGearing > 95.0 || effGearing < 0 ? "FAIL" : effGearing > 90.0 ? "WARNING" : "PASS";
    addCheck({
      id: "PPP-GEARING-GATE",
      kind: "PPP_DEBT_COVERAGES",
      sheetName: getRef("debtGearingPct")?.sheet ?? primarySheet,
      category: "Senior Debt Coverages & Tail",
      title: "Availability PPP Debt Gearing Ceiling (<= 90.0%, FAIL > 95.0%)",
      expectedValue: 90.0,
      actualValue: effGearing,
      variance: effGearing - 90.0,
      unit: "PCT",
      currency,
      status,
      detail: `Senior Debt Gearing = ${effGearing.toFixed(2)}% (availability-payment cap <= 90.0%).`,
      refs: collectRefs("debtGearingPct", "seniorDebtOutstanding", "totalProjectCapex"),
    });
  }

  // ── 3. RESERVE ACCOUNTS (DSRA, MMRA, HANDBACK) & CAPEX OVERRUN ──
  let computedDsraPct: number | undefined;
  if (dsraBalance !== undefined && dsraTarget !== undefined && dsraTarget > 0) {
    computedDsraPct = (dsraBalance / dsraTarget) * 100;
    if (dsraFundingRatioPct !== undefined) {
      const diff = dsraFundingRatioPct - computedDsraPct;
      addCheck({
        id: "PPP-DSRA-RATIO-PROOF",
        kind: "PPP_RESERVES_HANDBACK",
        sheetName: getRef("dsraFundingRatioPct")?.sheet ?? primarySheet,
        category: "Reserve Accounts & Handback",
        title: "DSRA Funding Ratio Proof (DSRA Balance / Target DSRA)",
        expectedValue: computedDsraPct,
        actualValue: dsraFundingRatioPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
        detail: `DSRA Funding = ${computedDsraPct.toFixed(2)}% vs Reported ${dsraFundingRatioPct.toFixed(2)}%.`,
        refs: collectRefs("dsraBalance", "dsraTarget", "dsraFundingRatioPct"),
      });
    }
  }
  const effDsraPct = computedDsraPct !== undefined && dsraFundingRatioPct !== undefined ? Math.min(computedDsraPct, dsraFundingRatioPct) : (dsraFundingRatioPct ?? computedDsraPct);
  if (effDsraPct !== undefined) {
    const status: PppInfraCheckStatus = effDsraPct < 50.0 ? "FAIL" : effDsraPct < minDsraPct ? "WARNING" : "PASS";
    addCheck({
      id: "PPP-DSRA-GATE",
      kind: "PPP_RESERVES_HANDBACK",
      sheetName: getRef("dsraBalance")?.sheet ?? getRef("dsraFundingRatioPct")?.sheet ?? primarySheet,
      category: "Reserve Accounts & Handback",
      title: `DSRA Full-Funding Covenant (>= ${minDsraPct.toFixed(0)}%, non-overridable FAIL < 50%)`,
      expectedValue: minDsraPct,
      actualValue: effDsraPct,
      variance: effDsraPct - minDsraPct,
      unit: "PCT",
      currency,
      status,
      detail: `DSRA is ${effDsraPct.toFixed(2)}% funded (covenant >= ${minDsraPct.toFixed(0)}%).`,
      refs: collectRefs("dsraBalance", "dsraTarget", "dsraFundingRatioPct"),
    });
  }

  let computedMmraPct: number | undefined;
  if (mmraBalance !== undefined && mmraTarget !== undefined && mmraTarget > 0) {
    computedMmraPct = (mmraBalance / mmraTarget) * 100;
    if (mmraFundingRatioPct !== undefined) {
      const diff = mmraFundingRatioPct - computedMmraPct;
      addCheck({
        id: "PPP-MMRA-RATIO-PROOF",
        kind: "PPP_RESERVES_HANDBACK",
        sheetName: getRef("mmraFundingRatioPct")?.sheet ?? primarySheet,
        category: "Reserve Accounts & Handback",
        title: "MMRA / Lifecycle Reserve Funding Proof (MMRA Balance / Target MMRA)",
        expectedValue: computedMmraPct,
        actualValue: mmraFundingRatioPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
        detail: `MMRA Funding = ${computedMmraPct.toFixed(2)}% vs Reported ${mmraFundingRatioPct.toFixed(2)}%.`,
        refs: collectRefs("mmraBalance", "mmraTarget", "mmraFundingRatioPct"),
      });
    }
  }
  const effMmraPct = computedMmraPct !== undefined && mmraFundingRatioPct !== undefined ? Math.min(computedMmraPct, mmraFundingRatioPct) : (mmraFundingRatioPct ?? computedMmraPct);
  if (effMmraPct !== undefined) {
    const status: PppInfraCheckStatus = effMmraPct < 50.0 ? "FAIL" : effMmraPct < 100.0 ? "WARNING" : "PASS";
    addCheck({
      id: "PPP-MMRA-GATE",
      kind: "PPP_RESERVES_HANDBACK",
      sheetName: getRef("mmraBalance")?.sheet ?? primarySheet,
      category: "Reserve Accounts & Handback",
      title: "MMRA / Major Maintenance Reserve Gate (>= 100%, FAIL < 50%)",
      expectedValue: 100.0,
      actualValue: effMmraPct,
      variance: effMmraPct - 100.0,
      unit: "PCT",
      currency,
      status,
      detail: `MMRA is ${effMmraPct.toFixed(2)}% funded against lifecycle schedule target.`,
      refs: collectRefs("mmraBalance", "mmraTarget", "mmraFundingRatioPct"),
    });
  }

  let computedHbPct: number | undefined;
  if (handbackReserveBalance !== undefined && handbackObligation !== undefined && handbackObligation > 0) {
    computedHbPct = (handbackReserveBalance / handbackObligation) * 100;
    if (handbackFundingPct !== undefined) {
      const diff = handbackFundingPct - computedHbPct;
      addCheck({
        id: "PPP-HANDBACK-PROOF",
        kind: "PPP_RESERVES_HANDBACK",
        sheetName: getRef("handbackFundingPct")?.sheet ?? primarySheet,
        category: "Reserve Accounts & Handback",
        title: "Handback Reserve Adequacy Proof (Handback Reserve / Est. Handback Obligation)",
        expectedValue: computedHbPct,
        actualValue: handbackFundingPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
        detail: `Handback Funding = ${computedHbPct.toFixed(2)}% vs Reported ${handbackFundingPct.toFixed(2)}%.`,
        refs: collectRefs("handbackReserveBalance", "handbackObligation", "handbackFundingPct"),
      });
    }
  }
  const effHbPct = computedHbPct !== undefined && handbackFundingPct !== undefined ? Math.min(computedHbPct, handbackFundingPct) : (handbackFundingPct ?? computedHbPct);
  if (effHbPct !== undefined) {
    const status: PppInfraCheckStatus = effHbPct < 50.0 ? "FAIL" : effHbPct < 80.0 ? "WARNING" : "PASS";
    addCheck({
      id: "PPP-HANDBACK-GATE",
      kind: "PPP_RESERVES_HANDBACK",
      sheetName: getRef("handbackReserveBalance")?.sheet ?? primarySheet,
      category: "Reserve Accounts & Handback",
      title: "Concession Handback Reserve Adequacy Gate (>= 80%, FAIL < 50%)",
      expectedValue: 80.0,
      actualValue: effHbPct,
      variance: effHbPct - 80.0,
      unit: "PCT",
      currency,
      status,
      detail: `Handback Reserve Coverage = ${effHbPct.toFixed(2)}% (target >= 80%).`,
      refs: collectRefs("handbackReserveBalance", "handbackObligation", "handbackFundingPct"),
    });
  }

  if (actualCapex !== undefined && totalProjectCapex !== undefined && totalProjectCapex > 0) {
    const overrunPct = ((actualCapex - totalProjectCapex) / totalProjectCapex) * 100;
    const status: PppInfraCheckStatus = overrunPct > 15.0 ? "FAIL" : overrunPct > 5.0 ? "WARNING" : "PASS";
    addCheck({
      id: "PPP-CAPEX-OVERRUN-GATE",
      kind: "PPP_RESERVES_HANDBACK",
      sheetName: getRef("actualCapex")?.sheet ?? primarySheet,
      category: "Reserve Accounts & Handback",
      title: "Construction CapEx Overrun Gate (<= 5.0%, FAIL > 15.0%)",
      expectedValue: 5.0,
      actualValue: overrunPct,
      variance: overrunPct - 5.0,
      unit: "PCT",
      currency,
      status,
      detail: `Actual CapEx (${formatPppMoney(actualCapex, currency)}) vs Budget (${formatPppMoney(totalProjectCapex, currency)}) = ${overrunPct >= 0 ? "+" : ""}${overrunPct.toFixed(2)}%.`,
      refs: collectRefs("actualCapex", "totalProjectCapex"),
    });
  }

  // ── 4. MULTI-YEAR CONCESSION WATERFALL SCHEDULE ──
  let minScheduleAdscrX: number | undefined;
  let minAdscrPeriod = "";
  let minAdscrRef: PppInfraCellRef | undefined;
  let scheduleTotalCfads: number | undefined;
  let scheduleTotalDebtService: number | undefined;

  if (periods.length > 0) {
    // RT150-16: Avoid blind multi-table double summation & detect duplicate periods within a schedule!
    const byTable = new Map<number, PppConcessionPeriodRow[]>();
    for (const p of periods) {
      const list = byTable.get(p.tableIdx) ?? [];
      list.push(p);
      byTable.set(p.tableIdx, list);
    }
    const primaryPeriods = byTable.get(0) ?? periods;
    if (byTable.size > 1) {
      warnings.push(`Multiple (${byTable.size}) concession waterfall schedules detected; headline waterfall sums reflect primary schedule.`);
    }
    const sumCf = primaryPeriods.reduce((s, p) => s + (p.cfads ?? 0), 0);
    const sumDs = primaryPeriods.reduce((s, p) => s + (p.debtService ?? 0), 0);
    if (primaryPeriods.some((p) => p.cfads !== undefined)) scheduleTotalCfads = sumCf;
    if (primaryPeriods.some((p) => p.debtService !== undefined)) scheduleTotalDebtService = sumDs;

    for (const [tIdx, rows] of byTable.entries()) {
      const seenPeriods = new Set<string>();
      const dupPeriods: string[] = [];
      const idSfx = tIdx === 0 ? "" : `-T${tIdx + 1}`;
      for (const row of rows) {
        const sh = row.refs.cfads?.sheet ?? row.refs.debtService?.sheet ?? row.refs.availabilityPayment?.sheet ?? primarySheet;
        const pk = normalizeLabel(row.periodLabel).toLowerCase();
        if (seenPeriods.has(pk)) dupPeriods.push(row.periodLabel);
        seenPeriods.add(pk);

        // RT150-04: Waterfall period non-negativity checks!
        if (row.availabilityPayment !== undefined && row.availabilityPayment < 0) {
          addCheck({
            id: `PPP-SCHED-NEG-AVAIL-${row.row}${idSfx}`,
            kind: "PPP_CONCESSION_SCHEDULE",
            sheetName: sh,
            category: "Concession Waterfall Schedule",
            title: `Waterfall Availability Payment Cannot Be Negative (${row.periodLabel})`,
            expectedValue: 0,
            actualValue: row.availabilityPayment,
            variance: row.availabilityPayment,
            unit: "MONEY",
            currency,
            status: "FAIL",
            detail: `${row.periodLabel} has negative Availability Payment (${formatPppMoney(row.availabilityPayment, currency)}).`,
            refs: row.refs.availabilityPayment ? [row.refs.availabilityPayment] : [],
          });
        }
        if (row.cfads !== undefined && row.cfads < 0) {
          addCheck({
            id: `PPP-SCHED-NEG-CFADS-${row.row}${idSfx}`,
            kind: "PPP_CONCESSION_SCHEDULE",
            sheetName: sh,
            category: "Concession Waterfall Schedule",
            title: `Waterfall CFADS Cannot Be Negative (${row.periodLabel})`,
            expectedValue: 0,
            actualValue: row.cfads,
            variance: row.cfads,
            unit: "MONEY",
            currency,
            status: "FAIL",
            detail: `${row.periodLabel} has negative CFADS (${formatPppMoney(row.cfads, currency)}).`,
            refs: row.refs.cfads ? [row.refs.cfads] : [],
          });
        }
        if (row.debtService !== undefined && row.debtService < 0) {
          addCheck({
            id: `PPP-SCHED-NEG-DS-${row.row}${idSfx}`,
            kind: "PPP_CONCESSION_SCHEDULE",
            sheetName: sh,
            category: "Concession Waterfall Schedule",
            title: `Waterfall Debt Service Cannot Be Negative (${row.periodLabel})`,
            expectedValue: 0,
            actualValue: row.debtService,
            variance: row.debtService,
            unit: "MONEY",
            currency,
            status: "FAIL",
            detail: `${row.periodLabel} has negative Debt Service (${formatPppMoney(row.debtService, currency)}).`,
            refs: row.refs.debtService ? [row.refs.debtService] : [],
          });
        }
        if (row.seniorDebtBalance !== undefined && row.seniorDebtBalance < 0) {
          addCheck({
            id: `PPP-SCHED-NEG-DEBT-${row.row}${idSfx}`,
            kind: "PPP_CONCESSION_SCHEDULE",
            sheetName: sh,
            category: "Concession Waterfall Schedule",
            title: `Waterfall Senior Debt Balance Cannot Be Negative (${row.periodLabel})`,
            expectedValue: 0,
            actualValue: row.seniorDebtBalance,
            variance: row.seniorDebtBalance,
            unit: "MONEY",
            currency,
            status: "FAIL",
            detail: `${row.periodLabel} has negative Senior Debt Balance (${formatPppMoney(row.seniorDebtBalance, currency)}).`,
            refs: [],
          });
        }
        if (row.adscrX !== undefined && row.adscrX < 0) {
          addCheck({
            id: `PPP-SCHED-NEG-ADSCR-${row.row}${idSfx}`,
            kind: "PPP_CONCESSION_SCHEDULE",
            sheetName: sh,
            category: "Concession Waterfall Schedule",
            title: `Waterfall ADSCR Cannot Be Negative (${row.periodLabel})`,
            expectedValue: 0,
            actualValue: row.adscrX,
            variance: row.adscrX,
            unit: "MULTIPLE",
            currency,
            status: "FAIL",
            detail: `${row.periodLabel} has negative ADSCR (${row.adscrX.toFixed(2)}x).`,
            refs: row.refs.adscrX ? [row.refs.adscrX] : [],
          });
        }

        // RT150-03: Per-period CFADS bridge (Availability − |Deductions| − |O&M/Lifecycle| = CFADS)!
        if (row.availabilityPayment !== undefined && row.omLifecycle !== undefined && row.cfads !== undefined) {
          const expRowCf = row.availabilityPayment - Math.abs(row.deductions ?? 0) - Math.abs(row.omLifecycle);
          const diff = row.cfads - expRowCf;
          const rowTol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(row.availabilityPayment) * 0.005);
          if (Math.abs(diff) > rowTol) {
            addCheck({
              id: `PPP-SCHED-CFADS-${row.row}${idSfx}`,
              kind: "PPP_CONCESSION_SCHEDULE",
              sheetName: sh,
              category: "Concession Waterfall Schedule",
              title: `Waterfall Period CFADS Bridge (${row.periodLabel})`,
              expectedValue: expRowCf,
              actualValue: row.cfads,
              variance: diff,
              unit: "MONEY",
              currency,
              status: "FAIL",
              detail: `${row.periodLabel} Availability − Deductions − O&M/Lifecycle = ${formatPppMoney(expRowCf, currency)} vs Reported CFADS ${formatPppMoney(row.cfads, currency)}.`,
              refs: [row.refs.availabilityPayment, row.refs.cfads].filter((x): x is PppInfraCellRef => Boolean(x)),
            });
          }
        }

        let rowAdscr: number | undefined = row.adscrX;
        if (row.cfads !== undefined && row.debtService !== undefined && row.debtService > 0) {
          const calc = row.cfads / row.debtService;
          if (row.adscrX !== undefined) {
            const diff = row.adscrX - calc;
            if (Math.abs(diff) > 0.03) {
              addCheck({
                id: `PPP-SCHED-ADSCR-${row.row}${idSfx}`,
                kind: "PPP_CONCESSION_SCHEDULE",
                sheetName: sh,
                category: "Concession Waterfall Schedule",
                title: `Waterfall Period ADSCR Proof (${row.periodLabel})`,
                expectedValue: calc,
                actualValue: row.adscrX,
                variance: diff,
                unit: "MULTIPLE",
                currency,
                status: "FAIL",
                detail: `${row.periodLabel} CFADS / Debt Service = ${calc.toFixed(2)}x vs Reported ${row.adscrX.toFixed(2)}x.`,
                refs: [row.refs.cfads, row.refs.debtService, row.refs.adscrX].filter((x): x is PppInfraCellRef => Boolean(x)),
              });
            }
            rowAdscr = Math.min(calc, row.adscrX);
          } else {
            rowAdscr = calc;
          }
        }
        if (rowAdscr !== undefined && (minScheduleAdscrX === undefined || rowAdscr < minScheduleAdscrX)) {
          minScheduleAdscrX = rowAdscr;
          minAdscrPeriod = row.periodLabel;
          minAdscrRef = row.refs.adscrX ?? row.refs.cfads;
        }
      }
      if (dupPeriods.length > 0) {
        addCheck({
          id: `PPP-SCHED-DUP${idSfx}`,
          kind: "PPP_CONCESSION_SCHEDULE",
          sheetName: rows[0]?.refs.cfads?.sheet ?? primarySheet,
          category: "Concession Waterfall Schedule",
          title: "Duplicate Concession Waterfall Periods Detected",
          expectedValue: 0,
          actualValue: dupPeriods.length,
          variance: dupPeriods.length,
          unit: "COUNT",
          currency,
          status: "FAIL",
          detail: `Duplicate operating periods detected in waterfall: ${dupPeriods.join(", ")}.`,
          refs: [],
        });
      }
    }

    if (minScheduleAdscrX !== undefined) {
      const status: PppInfraCheckStatus = minScheduleAdscrX < 1.05 ? "FAIL" : minScheduleAdscrX < minAdscrX ? "WARNING" : "PASS";
      addCheck({
        id: "PPP-MIN-SCHED-ADSCR-GATE",
        kind: "PPP_CONCESSION_SCHEDULE",
        sheetName: minAdscrRef?.sheet ?? primarySheet,
        category: "Concession Waterfall Schedule",
        title: `Minimum Concession Waterfall ADSCR (>= ${minAdscrX.toFixed(2)}x, non-overridable FAIL < 1.05x)`,
        expectedValue: minAdscrX,
        actualValue: minScheduleAdscrX,
        variance: minScheduleAdscrX - minAdscrX,
        unit: "MULTIPLE",
        currency,
        status,
        detail: `Minimum ADSCR across ${periods.length} concession periods is ${minScheduleAdscrX.toFixed(2)}x in ${minAdscrPeriod}.`,
        refs: minAdscrRef ? [minAdscrRef] : [],
      });
    }

    for (const ft of footings) {
      const slice = periods.slice(ft.start, ft.end);
      const sfx = ft.tableIdx === 0 ? "" : `-T${ft.tableIdx + 1}`;
      // RT150-02: Emit PPP-SCHED-FOOT-AVAIL footing proof!
      if (ft.availabilityPayment) {
        const sAv = slice.reduce((s, p) => s + (p.availabilityPayment ?? 0), 0);
        const diff = ft.availabilityPayment.value - sAv;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(sAv) * 0.005);
        addCheck({
          id: `PPP-SCHED-FOOT-AVAIL${sfx}`,
          kind: "PPP_CONCESSION_SCHEDULE",
          sheetName: ft.sheet,
          category: "Concession Waterfall Schedule",
          title: "Concession Waterfall Availability Payment Footing Proof",
          expectedValue: sAv,
          actualValue: ft.availabilityPayment.value,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} periods Availability Payments = ${formatPppMoney(sAv, currency)} vs Total Row ${formatPppMoney(ft.availabilityPayment.value, currency)}.`,
          refs: [ft.availabilityPayment.ref],
        });
      }
      if (ft.cfads) {
        const sCf = slice.reduce((s, p) => s + (p.cfads ?? 0), 0);
        const diff = ft.cfads.value - sCf;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(sCf) * 0.005);
        addCheck({
          id: `PPP-SCHED-FOOT-CFADS${sfx}`,
          kind: "PPP_CONCESSION_SCHEDULE",
          sheetName: ft.sheet,
          category: "Concession Waterfall Schedule",
          title: "Concession Waterfall CFADS Footing Proof",
          expectedValue: sCf,
          actualValue: ft.cfads.value,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} periods CFADS = ${formatPppMoney(sCf, currency)} vs Total Row ${formatPppMoney(ft.cfads.value, currency)}.`,
          refs: [ft.cfads.ref],
        });
      }
      if (ft.debtService) {
        const sDs = slice.reduce((s, p) => s + (p.debtService ?? 0), 0);
        const diff = ft.debtService.value - sDs;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(sDs) * 0.005);
        addCheck({
          id: `PPP-SCHED-FOOT-DS${sfx}`,
          kind: "PPP_CONCESSION_SCHEDULE",
          sheetName: ft.sheet,
          category: "Concession Waterfall Schedule",
          title: "Concession Waterfall Debt Service Footing Proof",
          expectedValue: sDs,
          actualValue: ft.debtService.value,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} periods Debt Service = ${formatPppMoney(sDs, currency)} vs Total Row ${formatPppMoney(ft.debtService.value, currency)}.`,
          refs: [ft.debtService.ref],
        });
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const totalChecks = checks.length;

  const hasCritical = checks.some(
    (c) =>
      c.status === "FAIL" &&
      (c.kind === "PPP_EVAL_ERROR" ||
        c.id.endsWith("-PROOF") ||
        c.id.endsWith("-BRIDGE") ||
        c.id.endsWith("-NONPOS") ||
        c.id.endsWith("-NEG") ||
        c.id.endsWith("-GATE") ||
        c.id === "PPP-PLCR-GE-LLCR" ||
        c.id.startsWith("PPP-SCHED-")),
  );

  let pppScore = totalChecks === 0 ? 0 : Math.round(((passCount + warningCount * 0.6) / totalChecks) * 100);
  if (hasCritical && pppScore > 55) pppScore = 55;
  pppScore = Math.max(0, Math.min(100, pppScore));

  const pppGrade: PppInfraMetrics["pppGrade"] =
    pppScore >= 95 ? "A+" : pppScore >= 85 ? "A" : pppScore >= 75 ? "B" : pppScore >= 65 ? "C" : pppScore >= 50 ? "D" : "F";
  const overallStatus: PppInfraAuditReport["overallStatus"] =
    totalChecks === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  if (totalChecks === 0) {
    warnings.push("PPP / P3 anchors were detected, but insufficient paired metrics were present to run deterministic proofs.");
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
      grossAvailabilityPayment,
      performanceDeductions,
      netAvailabilityPayment,
      deductionRatePct: deductionRatePct ?? computedDedPct,
      availabilityPct,
      omCosts,
      spvAdminCosts,
      lifecycleMajorMaint,
      cfads,
      seniorInterestExpense,
      scheduledPrincipalAmort,
      annualDebtService,
      adscrX: adscrX ?? computedAdscr,
      seniorDebtOutstanding,
      npvCfadsLoanLife,
      npvCfadsProjectLife,
      llcrX: llcrX ?? computedLlcr,
      plcrX: plcrX ?? computedPlcr,
      remainingConcessionYears,
      remainingDebtTenorYears,
      concessionTailYears: concessionTailYears ?? computedTail,
      totalProjectCapex,
      actualCapex,
      debtGearingPct: debtGearingPct ?? computedGearing,
      dsraBalance,
      dsraTarget,
      dsraFundingRatioPct: dsraFundingRatioPct ?? computedDsraPct,
      mmraBalance,
      mmraTarget,
      mmraFundingRatioPct: mmraFundingRatioPct ?? computedMmraPct,
      handbackReserveBalance,
      handbackObligation,
      handbackFundingPct: handbackFundingPct ?? computedHbPct,
      schedulePeriodCount: overallStatus === "INCOMPLETE" ? 0 : periods.length,
      minScheduleAdscrX,
      scheduleTotalCfads,
      scheduleTotalDebtService,
      pppScore,
      pppGrade,
    },
    checks,
    periods: overallStatus === "INCOMPLETE" ? [] : periods,
    warnings,
  };
}

// RT150-21: Strip ANSI ESC, control chars, lone surrogates, bidi & zero-width chars cleanly in escMdInline!
function escMdInline(s: string): string {
  return s
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
    .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/[\r\n]+/g, " ")
    .replace(/[\\|`[\]()<>]/g, (ch) => `\\${ch}`);
}

function escMdCodeSpan(s: string): string {
  const clean = s
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
    .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/[\r\n`]+/g, " ");
  return `\`${clean}\``;
}

export function renderPppInfraMarkdown(
  report: PppInfraAuditReport,
  engagement?: { clientName?: string; engagementPeriod?: string; periodLabel?: string },
): string {
  const m = report.metrics;
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fx = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");
  const fy = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)} yrs` : "—");
  const periodStr = engagement?.engagementPeriod ?? engagement?.periodLabel;
  const lines: string[] = [
    `# Crossfoot Institutional Infrastructure Debt & PPP / P3 Availability-Payment Concession Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${report.version} (Enterprise Super-Engine #38 · LANDMARK 1,730 Canonical Functions!)`,
    `- **Source:** ${escMdCodeSpan(report.sourceName)} (${report.sourceKind.toUpperCase()})`,
  ];
  if (engagement?.clientName) lines.push(`- **Concession / ProjectCo:** ${escMdInline(engagement.clientName)}`);
  if (periodStr) lines.push(`- **Period:** ${escMdInline(periodStr)}`);
  lines.push(
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.pppScore}/100 (${m.pppGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive PPP / P3 Availability, Debt Coverage & Reserve Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| Gross Availability / Deductions / Net Availability | ${formatPppMoney(m.grossAvailabilityPayment, m.currency)} / ${formatPppMoney(m.performanceDeductions, m.currency)} (${fp(m.deductionRatePct)}) / ${formatPppMoney(m.netAvailabilityPayment, m.currency)} |`,
    `| CFADS / Annual Debt Service / ADSCR / Min Sched ADSCR | ${formatPppMoney(m.cfads, m.currency)} / ${formatPppMoney(m.annualDebtService, m.currency)} / ${fx(m.adscrX)} / ${fx(m.minScheduleAdscrX)} |`,
    `| Senior Debt / LLCR / PLCR / Debt Gearing | ${formatPppMoney(m.seniorDebtOutstanding, m.currency)} / ${fx(m.llcrX)} / ${fx(m.plcrX)} / ${fp(m.debtGearingPct)} |`,
    `| Concession Life / Debt Tenor / Concession Tail | ${fy(m.remainingConcessionYears)} / ${fy(m.remainingDebtTenorYears)} / ${fy(m.concessionTailYears)} |`,
    `| DSRA / MMRA / Handback Reserve Funding | ${fp(m.dsraFundingRatioPct)} / ${fp(m.mmraFundingRatioPct)} / ${fp(m.handbackFundingPct)} |`,
    "",
  );
  if (report.periods.length > 0) {
    lines.push(
      "## Concession Cash Flow & Debt Service Waterfall",
      "",
      "| Period | Availability Payment | Deductions | O&M / Lifecycle | CFADS | Debt Service | ADSCR | Senior Debt |",
      "|---|---:|---:|---:|---:|---:|---:|---:|",
    );
    for (const p of report.periods) {
      lines.push(
        `| ${escMdInline(p.periodLabel)} | ${formatPppMoney(p.availabilityPayment, m.currency)} | ${formatPppMoney(p.deductions, m.currency)} | ${formatPppMoney(p.omLifecycle, m.currency)} | ${formatPppMoney(p.cfads, m.currency)} | ${formatPppMoney(p.debtService, m.currency)} | ${fx(p.adscrX)} | ${formatPppMoney(p.seniorDebtBalance, m.currency)} |`,
      );
    }
    lines.push("");
  }
  lines.push(
    "## Deterministic PPP / P3 Concession Proofs",
    "",
    "| ID | Status | Category | Check | Detail |",
    "|---|---|---|---|---|",
  );
  for (const c of report.checks) {
    lines.push(
      `| ${escMdInline(c.id)} | **${c.status}** | ${escMdInline(c.category)} | ${escMdInline(c.title)} | ${escMdInline(c.detail)} |`,
    );
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Scope Notes & Warnings", "");
    for (const w of report.warnings) lines.push(`- ${escMdInline(w)}`);
  }
  return lines.join("\n");
}
