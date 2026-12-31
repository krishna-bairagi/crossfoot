/**
 * Crossfoot Institutional Securitized Equipment, Aircraft & Railcar Leasing ABS / EETC Engine (v15.9.0 — Enterprise Super-Engine #37)
 *
 * Deterministic, zero-LLM audit of Enhanced Equipment Trust Certificates (EETC) and Aircraft / Railcar
 * Equipment Leasing ABS Trustee Reports, Offering Circulars, Collateral Appraisals & Fleet Schedules:
 *   1. Collateral Appraisal & Tranche LTV Cascade (`EETC_LTV_CASCADE`):
 *      - Half-Life Base Value + Maintenance Adjustment = Appraised Fleet Value (Maint-Adjusted)
 *      - Debt Rollup: Class A (Senior) + Class B (Mezz) + Class C (Junior) = Total Securitized Debt
 *      - Cumulative LTV Proofs: Class A Senior LTV, Class B Cum LTV, Total / Class C Cum LTV
 *      - Institutional Rating Agency LTV Ceilings (Senior <= 55% / non-overridable FAIL > 70%; Total <= 80% / FAIL > 95%)
 *      - Equity Cushion / Overcollateralization Bridge (Appraised Value − Total Debt = Equity Cushion)
 *   2. Lease Economics, DSCR & 18-Month Liquidity Facility (`EETC_DSCR_LIQUIDITY`):
 *      - Monthly Lease Revenue × 12 = Annualized Lease Revenue
 *      - Portfolio Lease Rate Factor (LRF = Monthly Rent / Appraised Fleet Value × 100) + Floor Gate (>= 0.55%)
 *      - Cash Flow Available for Debt Service (CFADS = Annual Rent − Operating / Servicing Expenses)
 *      - Annual Debt Service = Annual Interest Expense + Scheduled Principal Amortization
 *      - DSCR (CFADS / Annual Debt Service) + Cash-Trap / Early Amortization Gate (>= 1.25x, non-overridable FAIL < 1.10x)
 *      - Interest Coverage Ratio (ICR = CFADS / Annual Interest Expense) + Gate (>= 1.50x)
 *      - 18-Month EETC Liquidity Facility Coverage (Liquidity Facility / Monthly Interest) + Rating Agency 18m Standard
 *   3. Maintenance Reserves & Fleet Quality (`EETC_MAINT_FLEET`):
 *      - Maintenance Reserve Balance + Security Deposits = Total Cash Collateral Reserves
 *      - Maintenance Reserve Coverage Ratio (Maint Reserve / Est. Maint Liability × 100) + Gate (>= 75%, FAIL < 50%)
 *      - Weighted Average Lease Term (WALT >= 4.0 yrs, FAIL < 2.0 yrs)
 *      - Weighted Average Fleet Age (<= 10.0 yrs, FAIL > 15.0 yrs)
 *      - Fleet Physical Utilization (>= 95.0%, FAIL < 85.0%)
 *   4. Collateral Fleet / Asset & Lessee Schedule (`EETC_FLEET_SCHEDULE`):
 *      - Multi-table fleet schedule parsing (Aircraft / Railcar / Asset Type, MSN / Serial, Lessee, Age, Remaining Term, Appraised Value, Monthly Rent, LRF %)
 *      - Subtotal skip, adjacent table header split, reversed-header collision guard, footing proofs against Total row
 *      - Per-asset LRF proof, non-negativity checks, duplicate MSN/Serial detection, headline Fleet Value & Monthly Rent tie-out
 *      - Single-Lessee Concentration Ceiling (<= 20.0% default, non-overridable FAIL > 35.0%)
 *   5. Fail-Closed Formula Integrity Gate (`EETC_EVAL_ERROR`) on active contributing sheets.
 */

import { CROSSFOOT_VERSION, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export type AircraftEetcCheckKind =
  | "EETC_LTV_CASCADE"
  | "EETC_DSCR_LIQUIDITY"
  | "EETC_MAINT_FLEET"
  | "EETC_FLEET_SCHEDULE"
  | "EETC_EVAL_ERROR";

export type AircraftEetcCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface AircraftEetcCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind: "xlsx" | "pdf";
}

export interface AircraftEetcAuditCheck {
  id: string;
  kind: AircraftEetcCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "YEARS" | "MONTHS" | "COUNT";
  currency: string;
  status: AircraftEetcCheckStatus;
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: AircraftEetcCellRef[];
}

export interface AircraftEetcAssetRow {
  assetLabel: string;
  row: number;
  tableIdx: number;
  serialMsn?: string;
  lessee?: string;
  ageYears?: number;
  remainingLeaseYears?: number;
  appraisedValue?: number;
  monthlyRent?: number;
  lrfPct?: number;
  refs: {
    appraisedValue?: AircraftEetcCellRef;
    monthlyRent?: AircraftEetcCellRef;
    lrfPct?: AircraftEetcCellRef;
    ageYears?: AircraftEetcCellRef;
    remainingLeaseYears?: AircraftEetcCellRef;
  };
}

export interface AircraftEetcMetrics {
  currency: string;
  halfLifeBaseValue?: number;
  maintenanceAdjustment?: number;
  appraisedFleetValue?: number;
  classAADebt?: number;
  classADebt?: number;
  classBDebt?: number;
  classCDebt?: number;
  totalDebt?: number;
  classAALtvPct?: number;
  classALtvPct?: number;
  classBLtvPct?: number;
  totalLtvPct?: number;
  equityCushion?: number;
  equityCushionPct?: number;
  monthlyLeaseRevenue?: number;
  annualLeaseRevenue?: number;
  leaseRateFactorPct?: number;
  operatingExpenses?: number;
  cfads?: number;
  annualInterestExpense?: number;
  scheduledPrincipalAmort?: number;
  annualDebtService?: number;
  dscrX?: number;
  icrX?: number;
  liquidityFacilitySize?: number;
  liquidityCoverageMonths?: number;
  maintenanceReserveBalance?: number;
  securityDeposits?: number;
  totalCashReserves?: number;
  estimatedMaintenanceLiability?: number;
  maintReserveCoveragePct?: number;
  waltYears?: number;
  fleetAgeYears?: number;
  fleetUtilizationPct?: number;
  assetCount: number;
  bookTotalAppraisedValue?: number;
  bookTotalMonthlyRent?: number;
  maxLesseeConcPct?: number;
  eetcScore: number;
  eetcGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface AircraftEetcAuditOptions {
  currency?: string;
  materiality?: number;
  maxSeniorLtvPct?: number; // default 55% (non-overridable FAIL > 70%)
  minDscrX?: number; // default 1.25x (non-overridable FAIL < 1.10x)
  minLiquidityMonths?: number; // default 18m (non-overridable FAIL < 12m)
  maxFleetAgeYears?: number; // default 10 yrs (non-overridable FAIL > 15 yrs)
  maxLesseeConcPct?: number; // default 20% (non-overridable FAIL > 35%)
}

export interface AircraftEetcAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "combined";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: AircraftEetcMetrics;
  checks: AircraftEetcAuditCheck[];
  assets: AircraftEetcAssetRow[];
  warnings: string[];
}

export interface AircraftEetcAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  sourceName?: string;
  options?: AircraftEetcAuditOptions;
}

type FieldKey =
  | "halfLifeBaseValue"
  | "maintenanceAdjustment"
  | "appraisedFleetValue"
  | "classAADebt"
  | "classADebt"
  | "classBDebt"
  | "classCDebt"
  | "totalDebt"
  | "classAALtvPct"
  | "classALtvPct"
  | "classBLtvPct"
  | "totalLtvPct"
  | "equityCushion"
  | "equityCushionPct"
  | "monthlyLeaseRevenue"
  | "annualLeaseRevenue"
  | "leaseRateFactorPct"
  | "operatingExpenses"
  | "cfads"
  | "annualInterestExpense"
  | "scheduledPrincipalAmort"
  | "annualDebtService"
  | "dscrX"
  | "icrX"
  | "liquidityFacilitySize"
  | "liquidityCoverageMonths"
  | "maintenanceReserveBalance"
  | "securityDeposits"
  | "totalCashReserves"
  | "estimatedMaintenanceLiability"
  | "maintReserveCoveragePct"
  | "waltYears"
  | "fleetAgeYears"
  | "fleetUtilizationPct";

interface ExtractedField {
  value: number;
  ref: AircraftEetcCellRef;
  score: number;
}

const PCT_FIELDS = new Set<FieldKey>([
  "classAALtvPct",
  "classALtvPct",
  "classBLtvPct",
  "totalLtvPct",
  "equityCushionPct",
  "leaseRateFactorPct",
  "maintReserveCoveragePct",
  "fleetUtilizationPct",
]);

const MULT_FIELDS = new Set<FieldKey>(["dscrX", "icrX"]);
const YEARS_FIELDS = new Set<FieldKey>(["waltYears", "fleetAgeYears"]);
const MONTHS_FIELDS = new Set<FieldKey>(["liquidityCoverageMonths"]);
const NON_MONEY_FIELDS = new Set<FieldKey>([...PCT_FIELDS, ...MULT_FIELDS, ...YEARS_FIELDS, ...MONTHS_FIELDS]);

// RT149-02: Exclude generic REIT/CMBS/ASC842 anchors (`waltYears`, `maintenanceReserveBalance`) from DISTINCTIVE_EETC_ANCHORS!
const DISTINCTIVE_EETC_ANCHORS: FieldKey[] = [
  "halfLifeBaseValue",
  "maintenanceAdjustment",
  "appraisedFleetValue",
  "classAALtvPct",
  "classALtvPct",
  "classBLtvPct",
  "leaseRateFactorPct",
  "liquidityFacilitySize",
  "liquidityCoverageMonths",
  "maintReserveCoveragePct",
  "fleetAgeYears",
];

const CORE_EETC_ANCHORS: FieldKey[] = [
  ...DISTINCTIVE_EETC_ANCHORS,
  "classAADebt",
  "classADebt",
  "classBDebt",
  "classCDebt",
  "totalDebt",
  "totalLtvPct",
  "monthlyLeaseRevenue",
  "annualLeaseRevenue",
  "cfads",
  "dscrX",
  "maintenanceReserveBalance",
  "waltYears",
  "fleetUtilizationPct",
];

// RT149-02: Use underscore-aware boundaries `(?:^|[\s_-])` so `CMBS_Equipment_ABS` / `REIT_Equipment_Trust` / `ASC842_Equipment_ABS` are blocked cleanly!
const NON_EETC_EXCLUSION_RE =
  /(?:^|[\s_-])(?:cmbs|rmbs|clo|mortgage|homebuilder|auto[\s_-]*abs|credit[\s_-]*card|student[\s_-]*loan|real[\s_-]*estate|reit|office|retail|multifamily|hotel|hospital|asc[\s_-]*842|ifrs[\s_-]*16)(?:$|[\s_-])/i;

const EXPLICIT_EETC_SHEET_RE =
  /^(?!.*(?:^|[\s_-])(?:cmbs|rmbs|clo|mortgage|homebuilder|auto[\s_-]*abs|credit[\s_-]*card|student[\s_-]*loan|real[\s_-]*estate|reit|office|retail|multifamily|hotel|hospital|asc[\s_-]*842|ifrs[\s_-]*16)(?:$|[\s_-])).*(?:eetc|aircraft[\s_-]*(?:abs|eetc|leasing|securit|trust|fleet|pool|collateral)|aviation[\s_-]*(?:abs|eetc|trust|securit|fleet)|railcar[\s_-]*(?:abs|eetc|trust|securit|fleet|leasing)|equipment[\s_-]*(?:trust|abs|eetc|securit)|trust[\s_-]*cert)/i;

const KNOWN_ISO_CCY_SRC =
  "USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|CNY|HKD|SGD|INR|KRW|SEK|NOK|DKK|BRL|MXN|ZAR|TWD|PLN|AED|SAR";

// RT149-11: Only `%`/`pct`/`percent` exempts a percentage label from monetary anti-words (rejects "Class A LTV Value", "LRF Amount", etc.!)
const MONETARY_ANTI_FOR_PCT = new RegExp(
  `^(?!.*(?:%|\\bpct\\b|\\bpercent)).*(?:\\$|€|£|¥|₹|\\b(?:${KNOWN_ISO_CCY_SRC}|dollars?|amount|balance|value|principal|size)\\b|\\(\\s*(?:\\$|€|£|¥|₹|${KNOWN_ISO_CCY_SRC})?\\s*(?:in\\s+)?(?:mm|mn|bn|m|b|k|millions?|billions?|thousands?)\\s*\\))`,
  "i",
);

const MONETARY_ANTI_FOR_NON_MONEY = new RegExp(
  `(?:\\$|€|£|¥|₹|\\b(?:${KNOWN_ISO_CCY_SRC}|mm|mn|bn|amount|balance|value|principal|size|fee|charge|expense|revenue)\\b)`,
  "i",
);

interface FieldPatternSpec {
  key: FieldKey;
  patterns: RegExp[];
  anti?: RegExp;
}

const FIELD_PATTERNS: FieldPatternSpec[] = [
  // Specific Percentages, Multiples & Time Horizons FIRST
  {
    key: "classAALtvPct",
    patterns: [
      /\b(?:class|series|tranche)\s*aa\s*(?:super[\s-]*senior\s+|senior\s+)?(?:cumulative\s+)?ltv\b/i,
      /\bsuper[\s-]*senior\s+(?:tranche\s+|eetc\s+)?ltv\b/i,
    ],
    anti: new RegExp(`\\b(?:class\\s*a\\b|class\\s*b|class\\s*c|junior|subordinated|total|aggregate|max|cap|limit|trigger)\\b|${MONETARY_ANTI_FOR_PCT.source}`, "i"),
  },
  {
    key: "classALtvPct",
    patterns: [
      /\b(?:class|series|tranche)\s*a\s*(?:senior\s+)?(?:cumulative\s+)?ltv\b/i,
      /\bsenior\s+(?:tranche\s+|eetc\s+|equipment\s+)?ltv\b/i,
    ],
    anti: new RegExp(`\\b(?:class\\s*aa|class\\s*b|class\\s*c|junior|subordinated|total|aggregate|max|cap|limit|trigger)\\b|${MONETARY_ANTI_FOR_PCT.source}`, "i"),
  },
  {
    key: "classBLtvPct",
    patterns: [
      /\b(?:class|series|tranche)\s*b\s*(?:cumulative\s+|cum\.?\s+)?ltv\b/i,
      /\bmezz(?:anine)?\s+(?:cumulative\s+)?ltv\b/i,
    ],
    anti: new RegExp(`\\b(?:class\\s*a|class\\s*c|max|cap|limit|trigger)\\b|${MONETARY_ANTI_FOR_PCT.source}`, "i"),
  },
  {
    key: "totalLtvPct",
    patterns: [
      /\b(?:total|aggregate|combined|blended|class\s*c\s+cumulative|junior\s+cumulative|portfolio)\s+ltv\b/i,
      /\b(?:eetc|abs|fleet|equipment)\s+(?:total\s+|aggregate\s+)?ltv\b/i,
    ],
    anti: new RegExp(`\\b(?:class\\s*a\\b|senior\\b|class\\s*b\\b|max|cap|limit|trigger|covenant)\\b|${MONETARY_ANTI_FOR_PCT.source}`, "i"),
  },
  {
    key: "equityCushionPct",
    patterns: [
      /\b(?:equity\s+cushion|overcollateralization|oc\s+cushion)\s*(?:\(%?\)|%|pct\b|ratio\b)/i,
      /\b(?:eetc|abs|fleet)\s+equity\s+cushion\s*%/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "leaseRateFactorPct",
    patterns: [
      /\b(?:portfolio\s+|weighted\s+average\s+|monthly\s+)?lease\s+rate\s+factor\b/i,
      /\b(?:portfolio\s+|wa\s+)?lrf\s*(?:\(%?\)|%|pct\b)?\b/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "maintReserveCoveragePct",
    patterns: [
      /\bmaintenance\s+reserve\s+coverage\s*(?:ratio|%|\(%?\)|pct\b)?\b/i,
      /\bmaint(?:enance)?\s+coverage\s*(?:%|pct\b|\(%?\))/i,
    ],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "fleetUtilizationPct",
    patterns: [
      /\b(?:fleet|aircraft|railcar|equipment)\s+(?:physical\s+)?utilization\b/i,
      /\b(?:on[\s-]*lease|leased)\s+utilization\b/i,
    ],
    anti: new RegExp(`\\b(?:facility|liquidity|revolver|line|lc|sublimit)\\b|${MONETARY_ANTI_FOR_PCT.source}`, "i"),
  },
  {
    key: "dscrX",
    patterns: [
      /\b(?:eetc|abs|portfolio|securitized|trust)\s+dscr\b/i,
      /\bdebt\s+service\s+coverage\s+ratio\s*(?:\(x\)|x|dscr)?\b/i,
      /\bdscr\s*(?:\(x\))?$/i,
    ],
    anti: new RegExp(`\\b(?:min|minimum|covenant|trigger|cash[\\s-]*trap|target|floor|threshold|pro\\s*forma|projected|stress(?:ed)?|downside|upside|prior|historical)\\b|%|\\bpct\\b|${MONETARY_ANTI_FOR_NON_MONEY.source}`, "i"),
  },
  {
    key: "icrX",
    patterns: [
      /\b(?:eetc|abs|portfolio|trust)\s+(?:interest\s+coverage|icr)\b/i,
      /\binterest\s+coverage\s+ratio\s*(?:\(x\)|x|icr)?\b/i,
      /\bicr\s*(?:\(x\))?$/i,
    ],
    anti: new RegExp(`\\b(?:min|minimum|covenant|trigger|target|floor|threshold|pro\\s*forma|projected|stress(?:ed)?|downside|upside|prior|historical)\\b|%|\\bpct\\b|${MONETARY_ANTI_FOR_NON_MONEY.source}`, "i"),
  },
  {
    key: "liquidityCoverageMonths",
    patterns: [
      /\bliquidity\s+facility\s+coverage\s*(?:\(months?\)|months?)?\b/i,
      /\binterest\s+liquidity\s+coverage\s*(?:\(months?\)|months?)?\b/i,
      /\bmonths?\s+of\s+(?:interest|liquidity)\s+coverage\b/i,
    ],
    anti: new RegExp(`\\b(?:min|minimum|required|target|floor)\\b|%|\\bpct\\b|${MONETARY_ANTI_FOR_NON_MONEY.source}`, "i"),
  },
  {
    key: "waltYears",
    patterns: [
      /\bweighted\s+average\s+(?:remaining\s+)?lease\s+term\b/i,
      /\b(?:portfolio\s+|fleet\s+)?walt\s*(?:\((?:yrs?|years?)\))?\b/i,
      /\baverage\s+remaining\s+lease\s+term\b/i,
    ],
    anti: new RegExp(`\\b(?:min|minimum|covenant|trigger|floor|months?)\\b|%|\\bpct\\b|${MONETARY_ANTI_FOR_NON_MONEY.source}`, "i"),
  },
  {
    key: "fleetAgeYears",
    patterns: [
      /\bweighted\s+average\s+(?:fleet|aircraft|railcar|equipment)\s+age\b/i,
      /\b(?:portfolio\s+)?(?:fleet|aircraft|railcar)\s+(?:weighted\s+)?(?:average\s+)?age\b/i,
      /\bwa\s+fleet\s+age\b/i,
    ],
    anti: new RegExp(`\\b(?:max|maximum|cap|limit|ceiling|months?)\\b|%|\\bpct\\b|${MONETARY_ANTI_FOR_NON_MONEY.source}`, "i"),
  },
  // Specific Monetary Lines
  {
    key: "halfLifeBaseValue",
    patterns: [
      /\bhalf[\s-]*life\s+(?:base|appraised|market|fleet)\s+value\b/i,
      /\bbase\s+half[\s-]*life\s+(?:appraised\s+)?value\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ltv\b|factor\b|rate\b)/i,
  },
  {
    key: "maintenanceAdjustment",
    patterns: [
      /\bmaintenance\s+(?:status\s+)?adjustment\b/i,
      /\bhalf[\s-]*life\s+to\s+full[\s-]*life\s+adjustment\b/i,
      /\bmaint[\s.-]*adj(?:ustment)?\s*(?:\([^)]*\))?$/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|reserve|liability|coverage|rate\b)/i,
  },
  {
    key: "appraisedFleetValue",
    patterns: [
      /\b(?:maintenance[\s-]*adjusted\s+|total\s+)?appraised\s+(?:fleet|aircraft|railcar|collateral|equipment)\s+value\b/i,
      /\bmaintenance[\s-]*adjusted\s+(?:base|market|fleet)\s+value\b/i,
      /\btotal\s+(?:collateral|fleet)\s+appraised\s+value\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|half[\s-]*life\s+base|ltv\b|rate\b|factor\b)/i,
  },
  {
    key: "classAADebt",
    patterns: [
      /\b(?:class|series|tranche)\s*aa\s*(?:super[\s-]*senior\s+|senior\s+)?(?:eetc\s+|abs\s+)?(?:notes?|certificates?|debt|tranche|principal|balance)\b/i,
      /\bsuper[\s-]*senior\s+(?:class\s*aa\s+)?(?:eetc|equipment\s+trust)\s+(?:notes?|certificates?|debt)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ltv\b|coupon|rate\b|spread|interest|amort|sublimit|limit)/i,
  },
  {
    key: "classADebt",
    patterns: [
      /\b(?:class|series|tranche)\s*a\s*(?:senior\s+)?(?:eetc\s+|abs\s+)?(?:notes?|certificates?|debt|tranche|principal|balance)\b/i,
      /\bsenior\s+(?:class\s*a\s+)?(?:eetc|equipment\s+trust)\s+(?:notes?|certificates?|debt)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ltv\b|coupon|rate\b|spread|interest|amort|sublimit|limit|\bclass\s*aa\b)/i,
  },
  {
    key: "classBDebt",
    patterns: [
      /\b(?:class|series|tranche)\s*b\s*(?:mezz(?:anine)?\s+|subordinated\s+)?(?:eetc\s+|abs\s+)?(?:notes?|certificates?|debt|tranche|principal|balance)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ltv\b|coupon|rate\b|spread|interest|amort|sublimit|limit)/i,
  },
  {
    key: "classCDebt",
    patterns: [
      /\b(?:class|series|tranche)\s*c\s*(?:junior\s+|subordinated\s+)?(?:eetc\s+|abs\s+)?(?:notes?|certificates?|debt|tranche|principal|balance)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ltv\b|coupon|rate\b|spread|interest|amort|sublimit|limit)/i,
  },
  {
    key: "totalDebt",
    patterns: [
      /\btotal\s+(?:(?:securitized|eetc|abs|equipment\s+trust|tranche)\s+)+(?:debt|notes?|certificates?|principal)\b/i,
      /\baggregate\s+(?:(?:securitized|eetc|abs|equipment)\s+)+(?:debt|notes?|principal)\b/i,
      /\btotal\s+notes?\s+outstanding\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ltv\b|service|interest|amort|ratio|coverage)/i,
  },
  {
    key: "equityCushion",
    patterns: [
      /\b(?:equity\s+cushion|collateral\s+equity\s+cushion|overcollateralization\s+amount)\b/i,
      /\bnet\s+collateral\s+equity\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio\b)/i,
  },
  {
    key: "monthlyLeaseRevenue",
    patterns: [
      /\bmonthly\s+(?:base\s+)?(?:lease|rental)\s+(?:revenue|income|rent|cash\s+flow)\b/i,
      /\btotal\s+monthly\s+(?:lease\s+)?rent\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b|factor\b|annual)/i,
  },
  {
    key: "annualLeaseRevenue",
    patterns: [
      /\bannual(?:ized)?\s+(?:base\s+)?(?:lease|rental)\s+(?:revenue|income|rent)\b/i,
      /\bannual\s+contracted\s+(?:lease\s+)?rent\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b|factor\b|monthly)/i,
  },
  {
    key: "operatingExpenses",
    patterns: [
      /\b(?:servicing\s*(?:&|and)\s*operating|fleet\s+operating|lessor\s+operating|trust\s+operating)\s+(?:expenses?|costs?)\b/i,
      /\bannual\s+(?:servicing|operating)\s+(?:&|and)?\s*(?:admin(?:istrative)?\s+)?(?:fees?|expenses?)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b|ratio\b|margin\b)/i,
  },
  {
    key: "cfads",
    patterns: [
      /\bcash\s+flow\s+available\s+for\s+debt\s+service\b/i,
      /\b(?:annual\s+|net\s+)?cfads\b/i,
      /\bnet\s+(?:lease\s+)?operating\s+cash\s+flow\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|dscr|icr|ratio|multiple|coverage)/i,
  },
  {
    key: "annualInterestExpense",
    patterns: [
      /\bannual\s+(?:eetc\s+|abs\s+|tranche\s+|note\s+|debt\s+)?interest\s+(?:expense|payments?|due|service)\b/i,
      /\btotal\s+annual\s+interest\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b|coverage|icr|months?|liquidity|principal)/i,
  },
  {
    key: "scheduledPrincipalAmort",
    patterns: [
      /\bscheduled\s+(?:annual\s+)?principal\s+(?:amortization|repayment|payments?)\b/i,
      /\bannual\s+principal\s+(?:amortization|repayment)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b|interest|total\s+debt\s+service)/i,
  },
  {
    key: "annualDebtService",
    patterns: [
      /\b(?:total\s+)?annual\s+debt\s+service\b/i,
      /\btotal\s+(?:interest\s*(?:&|and|\+)\s*principal|scheduled\s+debt\s+service)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|dscr|coverage|ratio|available|cfads)/i,
  },
  {
    key: "liquidityFacilitySize",
    patterns: [
      /\b(?:\d+[\s-]*months?\s+)?liquidity\s+facility\s+(?:size|commitment|balance|amount|limit)\b/i,
      /\beetc\s+liquidity\s+facility\b/i,
      /\bcommitted\s+liquidity\s+facility\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|coverage|fee|rate|drawn|utilized|remaining|available|\(months?\)|\bmonths?\s+of\b)/i,
  },
  {
    key: "maintenanceReserveBalance",
    patterns: [
      /\bmaintenance\s+reserve\s+(?:account\s+)?(?:balance|cash|fund|amount)\b/i,
      /\bmaintenance\s+reserves?\s*(?:\([^)]*\))?$/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|coverage|ratio|liability|obligation|adjustment|total\s+cash)/i,
  },
  {
    key: "securityDeposits",
    patterns: [
      /\b(?:lessee\s+)?security\s+deposits?\s*(?:balance|cash|held)?\b/i,
      /\blease\s+security\s+deposits?\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio|months?)/i,
  },
  {
    key: "totalCashReserves",
    patterns: [
      /\btotal\s+(?:cash\s+)?(?:collateral\s+|maintenance\s*(?:&|and)\s*deposit\s+)?reserves?\b/i,
      /\btotal\s+maintenance\s+reserves?\s*(?:&|and|\+)\s*deposits?\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio|coverage|liquidity\s+facility)/i,
  },
  {
    key: "estimatedMaintenanceLiability",
    patterns: [
      /\bestimated\s+maintenance\s+(?:liability|obligation|exposure|event\s+cost)\b/i,
      /\baccrued\s+maintenance\s+(?:liability|obligation)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|coverage|ratio|balance|reserve\s+balance)/i,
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
  // RT149-21: Match prefixed dollar symbols BEFORE bare `$`!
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

function detectRowScaleMultiplier(label: string, bannerScale: number): number {
  if (ROW_SCALE_B_RE.test(label)) return 1_000_000_000;
  if (ROW_SCALE_M_RE.test(label)) return 1_000_000;
  if (ROW_SCALE_K_RE.test(label)) return 1_000;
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
  /\b(?:proj(?:ected)?|forecast|budget|plan|target|pro\s*forma|stress|downside|upside|run[\s-]*rate|base\s+case|bear\s+case|est(?:imate)?)\b|\b(?:fy|cy)?\d{2,4}[efp]\b/i;

// RT149-10: Handle plurals & parenthetical currency/scale suffixes cleanly so subtotals/totals NEVER leak as real assets!
const ASSET_SUBTOTAL_SKIP_RE =
  /^(?:sub[\s-]*total|subtotal\b|total(?:\s*[-:]\s*|\s+)(?:narrowbod(?:y|ies)|widebod(?:y|ies)|regional(?:\s+jets?)?|freighters?|cargo|tank\s*cars?|boxcars?|hoppers?|intermodal|railcars?|aircraft|domestic|international|emea|americas|apac|asia|europe|on[\s-]*lease|off[\s-]*lease|leased|parked|top\s*\d+))(?:\s*(?:\([^)]*\)|[-:]\s*[A-Z]{3}))?$/i;

const ASSET_TOTAL_STOP_RE =
  /^(?:grand\s+total|total(?:\s+(?:fleet|portfolio|collateral|aircraft|railcars?|equipment|pool|appraised(?:\s+fleet)?\s+value|collateral\s+value|assets?|lease\s+portfolio))?)(?:\s*(?:\([^)]*\)|[-:]\s*[A-Z]{3}))?$/i;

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

interface FleetTableFooting {
  sheet: string;
  tableIdx: number;
  start: number;
  end: number;
  appraisedValue?: ExtractedField;
  monthlyRent?: ExtractedField;
}

function parseSheetFieldsAndFleet(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  assets: AircraftEetcAssetRow[],
  fleetFootings: FleetTableFooting[],
  tableCounter: { next: number },
  isExplicitSheet: boolean,
): void {
  let maxRow = 0;
  let maxCol = 0;
  const rowNonEmptyCounts = new Map<number, number>();
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    const txt = getCellText(cell);
    if (txt) rowNonEmptyCounts.set(cell.row, (rowNonEmptyCounts.get(cell.row) ?? 0) + 1);
  }
  if (maxRow === 0 || maxCol === 0) return;

  const fleetRowSet = new Set<number>();

  // RT149-03: Split horizontal table header blocks on blank columns or repeated asset columns so adjacent tables NEVER splice, and require at least one fleet-table discriminator even on explicit sheets!
  const parseFleetHeaderBlocks = (rowIdx: number) => {
    type Cand = {
      startCol: number;
      endCol: number;
      asset?: number;
      msn?: number;
      lessee?: number;
      age?: number;
      remTerm?: number;
      appraisedVal?: number;
      monthlyRent?: number;
      lrf?: number;
    };
    const blocks: Cand[] = [];
    let cur: Cand = { startCol: 1, endCol: 1 };
    const flush = () => {
      const hasDisc =
        cur.lessee !== undefined ||
        cur.msn !== undefined ||
        cur.monthlyRent !== undefined ||
        cur.lrf !== undefined ||
        cur.age !== undefined ||
        cur.remTerm !== undefined;
      if (cur.asset !== undefined && cur.appraisedVal !== undefined && hasDisc) {
        blocks.push(cur);
      }
    };
    for (let c = 1; c <= maxCol; c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${rowIdx}`);
      const txt = getCellText(cell);
      if (!txt) {
        if (cur.asset !== undefined || cur.appraisedVal !== undefined) {
          flush();
          cur = { startCol: c + 1, endCol: c + 1 };
        }
        continue;
      }
      const h = normalizeLabel(txt);
      if (!h) continue;
      const isAssetHdr =
        /\b(?:aircraft|railcar|equipment|asset|model|variant|fleet\s+unit)\s*(?:type|model|class|description|name)?\b/i.test(h) &&
        !/\b(?:value|appraised|rent|revenue|age|term|lease\s+term|lrf|factor|msn|serial|lessee|operator|carrier|utilization|count|metric|line\s+item|summary|item|category|bridge|tranche|class|debt|note)\b/i.test(h);
      if (isAssetHdr && cur.asset !== undefined) {
        flush();
        cur = { startCol: c, endCol: c };
      }
      cur.endCol = c;
      if (cur.asset === undefined && isAssetHdr) {
        cur.asset = c;
      } else if (cur.msn === undefined && /\b(?:msn|serial|tail|registration|car\s+id|unit\s+id|mark)\b/i.test(h)) {
        cur.msn = c;
      } else if (cur.lessee === undefined && /\b(?:lessee|airline|carrier|operator|railroad|shipper)\b/i.test(h) && !/\b(?:concentration|limit|share|%|pct)\b/i.test(h)) {
        cur.lessee = c;
      } else if (cur.age === undefined && /\b(?:age|aircraft\s+age|railcar\s+age|vintage\s+age)\b/i.test(h) && !/\b(?:max|limit|cap)\b/i.test(h)) {
        cur.age = c;
      } else if (cur.remTerm === undefined && /\b(?:remaining\s+(?:lease\s+)?term|lease\s+term|rem\.?\s+term|walt)\b/i.test(h)) {
        cur.remTerm = c;
      } else if (cur.appraisedVal === undefined && /\b(?:appraised\s+value|maint(?:enance)?[\s-]*adj(?:usted)?\s+value|base\s+value|market\s+value|collateral\s+value)\b/i.test(h) && !/(?:%|\bpct\b|\bltv\b|\bfactor\b)/i.test(h)) {
        cur.appraisedVal = c;
      } else if (cur.monthlyRent === undefined && /\b(?:monthly\s+(?:lease\s+)?rent|monthly\s+lease|monthly\s+revenue|rent\s*\/\s*mo)\b/i.test(h) && !/(?:%|\bpct\b|\bfactor\b|\blrf\b)/i.test(h)) {
        cur.monthlyRent = c;
      } else if (cur.lrf === undefined && /\b(?:lrf|lease\s+rate\s+factor)\b/i.test(h)) {
        cur.lrf = c;
      }
    }
    flush();
    return blocks;
  };

  // RT149-04: Compute sheet-wide bannerScale strictly from title/banner rows (NOT inline fleet table column headers in rows 1..6!)
  let firstFleetHeaderRow = Infinity;
  for (let r = 1; r <= maxRow; r++) {
    if (parseFleetHeaderBlocks(r).length > 0) {
      firstFleetHeaderRow = r;
      break;
    }
  }
  let bannerScale = 1;
  for (const cell of sheet.cells.values()) {
    if (cell.row <= 6 && cell.row < firstFleetHeaderRow) {
      const colCnt = rowNonEmptyCounts.get(cell.row) ?? 0;
      if (colCnt >= 3 && cell.row > 1) continue;
      const txt = getCellText(cell);
      if (txt) {
        const s = Math.max(Number(detectScaleBanner(txt)) || 1, detectRowScaleMultiplier(txt, 1));
        if (s > bannerScale) bannerScale = s;
      }
    }
  }

  let rScan = 1;
  while (rScan <= maxRow) {
    const blocks = parseFleetHeaderBlocks(rScan);
    if (blocks.length > 0) {
      fleetRowSet.add(rScan);
      let maxEndRow = rScan;
      for (const cand of blocks) {
        if (cand.asset === undefined) continue;
        const start = assets.length;
        const curTableIdx = tableCounter.next;
        const getHdr = (ci?: number) => (ci !== undefined ? String(getCellText(sheet.cells.get(`${colIndexToLetter(ci)}${rScan}`)) ?? "") : "");
        const valScale = detectRowScaleMultiplier(getHdr(cand.appraisedVal), bannerScale);
        const rentScale = detectRowScaleMultiplier(getHdr(cand.monthlyRent), bannerScale);
        const lrfHdr = getHdr(cand.lrf);

        let totVal: ExtractedField | undefined;
        let totRent: ExtractedField | undefined;

        let r = rScan + 1;
        for (; r <= maxRow; r++) {
          if (parseFleetHeaderBlocks(r).length > 0) {
            r--;
            break;
          }
        const nameCell = sheet.cells.get(`${colIndexToLetter(cand.asset)}${r}`);
        const nameTxt = getCellText(nameCell);
        const rawName = nameTxt ? normalizeLabel(nameTxt) : "";
        if (!rawName) {
          const hasAny = cand.appraisedVal !== undefined && getParsedCellVal(sheet.cells.get(`${colIndexToLetter(cand.appraisedVal)}${r}`));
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
          if (isPercentFormat(cell?.numFmt) || p.isPercent || p.isBps || p.isMultiple || p.isYears || p.isMonths || p.isDays) {
            return { val: undefined, ref: undefined };
          }
          const scale = p.hasExplicitScale ? 1 : detectRowScaleMultiplier(rawName, colScale);
          return { val: p.value * scale, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
        };
        const readYears = (colIdx: number | undefined) => {
          if (colIdx === undefined) return { val: undefined, ref: undefined };
          const addr = `${colIndexToLetter(colIdx)}${r}`;
          const cell = sheet.cells.get(addr);
          const p = getParsedCellVal(cell);
          if (!p) return { val: undefined, ref: undefined };
          if (p.isZeroDash) return { val: 0, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
          if (isPercentFormat(cell?.numFmt) || p.isPercent || p.isBps || p.hasExplicitScale || p.hasCurrencySymbol || (cell?.numFmt && detectCurrencyFromNumFmt(cell.numFmt))) {
            return { val: undefined, ref: undefined };
          }
          return { val: p.isMonths ? p.value / 12 : p.value, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
        };
        const readPct = (colIdx: number | undefined, hdrTxt: string) => {
          if (colIdx === undefined) return { val: undefined, ref: undefined };
          const addr = `${colIndexToLetter(colIdx)}${r}`;
          const cell = sheet.cells.get(addr);
          const p = getParsedCellVal(cell);
          if (!p) return { val: undefined, ref: undefined };
          if (p.isZeroDash) return { val: 0, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
          if (p.isYears || p.isMonths || p.isDays || p.isMultiple) return { val: undefined, ref: undefined };
          if (!p.isPercent && !isPercentFormat(cell?.numFmt)) {
            if (p.hasExplicitScale || p.hasCurrencySymbol || (cell?.numFmt && detectCurrencyFromNumFmt(cell.numFmt))) {
              return { val: undefined, ref: undefined };
            }
          }
          const hdrSaysPct = /%|\bpct\b|\bpercent/i.test(hdrTxt);
          const val = p.isPercent
            ? p.value
            : isPercentFormat(cell?.numFmt)
              ? p.value * 100
              : !hdrSaysPct && p.value !== 0 && Math.abs(p.value) <= 0.05
                ? p.value * 100
                : p.value;
          return { val, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
        };

        if (ASSET_SUBTOTAL_SKIP_RE.test(rawName)) {
          fleetRowSet.add(r);
          continue;
        }
        if (ASSET_TOTAL_STOP_RE.test(rawName)) {
          fleetRowSet.add(r);
          const av = readMoney(cand.appraisedVal, valScale);
          const mr = readMoney(cand.monthlyRent, rentScale);
          if (av.val !== undefined && av.ref) totVal = { value: av.val, ref: av.ref, score: 10 };
          if (mr.val !== undefined && mr.ref) totRent = { value: mr.val, ref: mr.ref, score: 10 };
          break;
        }
        fleetRowSet.add(r);

        const av = readMoney(cand.appraisedVal, valScale);
        const mr = readMoney(cand.monthlyRent, rentScale);
        const age = readYears(cand.age);
        const rem = readYears(cand.remTerm);
        const lrf = readPct(cand.lrf, lrfHdr);
        const msnCell = cand.msn !== undefined ? sheet.cells.get(`${colIndexToLetter(cand.msn)}${r}`) : undefined;
        const msnRaw = msnCell ? (msnCell.evaluatedValue ?? msnCell.cachedValue) : undefined;
        const serialMsn = msnRaw !== undefined && msnRaw !== null && String(msnRaw).trim() ? String(msnRaw).trim() : undefined;
        const lesTxt = cand.lessee !== undefined ? getCellText(sheet.cells.get(`${colIndexToLetter(cand.lessee)}${r}`)) : undefined;
        const lessee = lesTxt ? normalizeLabel(lesTxt) : undefined;

        if (av.val !== undefined || mr.val !== undefined) {
          const refs: AircraftEetcAssetRow["refs"] = {};
          if (av.ref) refs.appraisedValue = av.ref;
          if (mr.ref) refs.monthlyRent = mr.ref;
          if (lrf.ref) refs.lrfPct = lrf.ref;
          if (age.ref) refs.ageYears = age.ref;
          if (rem.ref) refs.remainingLeaseYears = rem.ref;
          assets.push({
            assetLabel: rawName,
            row: r,
            tableIdx: curTableIdx,
            serialMsn,
            lessee,
            ageYears: age.val,
            remainingLeaseYears: rem.val,
            appraisedValue: av.val,
            monthlyRent: mr.val,
            lrfPct: lrf.val,
            refs,
          });
        }
      }
        if (assets.length > start) {
          tableCounter.next++;
          if (totVal || totRent) {
            fleetFootings.push({
              sheet: sheet.name,
              tableIdx: curTableIdx,
              start,
              end: assets.length,
              appraisedValue: totVal,
              monthlyRent: totRent,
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

  // Detect column period headers on rows 1..5 to select latest actual period & skip projections
  const colRanks = new Map<number, number>();
  const projectedCols = new Set<number>();
  for (let r = 1; r <= Math.min(5, maxRow); r++) {
    for (let c = 2; c <= maxCol; c++) {
      const txt = getCellText(sheet.cells.get(`${colIndexToLetter(c)}${r}`));
      if (!txt) continue;
      if (PROJECTED_COL_HEADER_RE.test(txt)) projectedCols.add(c);
      const rk = parsePeriodSortRank(txt);
      if (rk !== undefined && !projectedCols.has(c)) colRanks.set(c, rk);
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
    if (fleetRowSet.has(r)) continue;
    let labelCol: number | undefined;
    let labelTxt: string | undefined;
    for (let c = 1; c <= Math.min(3, maxCol); c++) {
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
    if (bestCol !== undefined && bestCol > labelCol) candidateCols.push(bestCol);
    for (let c = maxCol; c > labelCol; c--) {
      if (c === bestCol || projectedCols.has(c)) continue;
      candidateCols.push(c);
    }
    // RT149-14: Fallback to projectedCols (e.g. single-column "Base Case (FY2026)" summary) ONLY if no non-projected column exists!
    if (candidateCols.length === 0) {
      for (let c = maxCol; c > labelCol; c--) {
        if (projectedCols.has(c)) candidateCols.push(c);
      }
    }

    for (const c of candidateCols) {
      const addr = `${colIndexToLetter(c)}${r}`;
      const cell = sheet.cells.get(addr);
      const p = getParsedCellVal(cell);
      if (!p) continue;
      const isPct = PCT_FIELDS.has(matched.key);
      const isMult = MULT_FIELDS.has(matched.key);
      const isYrs = YEARS_FIELDS.has(matched.key);
      const isMos = MONTHS_FIELDS.has(matched.key);
      const isNonMoney = NON_MONEY_FIELDS.has(matched.key);

      if (!isNonMoney) {
        if (isPercentFormat(cell?.numFmt) || p.isPercent || p.isBps || p.isMultiple || p.isYears || p.isMonths || p.isDays) continue;
      }
      if (isPct) {
        if (p.isMultiple || p.isYears || p.isMonths || p.isDays) continue;
        if (!p.isPercent && !isPercentFormat(cell?.numFmt)) {
          if (p.hasExplicitScale || p.hasCurrencySymbol || (cell?.numFmt && detectCurrencyFromNumFmt(cell.numFmt))) continue;
        }
      }
      if (isMult) {
        if (isPercentFormat(cell?.numFmt) || p.isPercent || p.isBps || p.isYears || p.isMonths || p.isDays) continue;
        if (p.hasExplicitScale || p.hasCurrencySymbol || (cell?.numFmt && detectCurrencyFromNumFmt(cell.numFmt))) continue;
      }
      if (isYrs || isMos) {
        if (isPercentFormat(cell?.numFmt) || p.isPercent || p.isBps || p.isMultiple) continue;
        if (p.hasExplicitScale || p.hasCurrencySymbol || (cell?.numFmt && detectCurrencyFromNumFmt(cell.numFmt))) continue;
      }

      let finalVal: number;
      if (isPct) {
        const lblSaysPct = /%|\bpct\b|\bpercent|\bltv\b|\blrf\b|\blease\s+rate\s+factor\b|\butilization\b|\bcoverage\b/i.test(labelTxt);
        if (p.isPercent) {
          finalVal = p.value;
        } else if (isPercentFormat(cell?.numFmt)) {
          finalVal = p.value * 100;
        } else if (matched.key === "leaseRateFactorPct" && !lblSaysPct) {
          // RT149-13: Only multiply <= 0.05 by 100 when label does NOT already state (%)!
          finalVal = p.value !== 0 && Math.abs(p.value) <= 0.05 ? p.value * 100 : p.value;
        } else if (!lblSaysPct && p.value !== 0 && Math.abs(p.value) <= 1.0) {
          finalVal = p.value * 100;
        } else {
          finalVal = p.value;
        }
      } else if (isYrs) {
        finalVal = p.isMonths ? p.value / 12 : p.value;
      } else if (isMos) {
        finalVal = p.isYears ? p.value * 12 : p.value;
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

// RT149-01: Unscale PDF non-money metrics (DSCR, WALT, LTV, Util, Age, Rem Term, LRF) when bannerScale/row_override inflated valueMicro!
function pdfCellUnscaledValue(cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number]): number {
  const rawVal = Number(cell.parsed.valueMicro) / 1_000_000;
  if (cell.scaleSource === "banner" || cell.scaleSource === "row_override") {
    const div = cell.appliedScale > 1n ? Number(cell.appliedScale) : cell.parsed.scaleMultiplier > 1n ? Number(cell.parsed.scaleMultiplier) : 1;
    if (div > 1) return rawVal / div;
  }
  return rawVal;
}

function parsePdfEetc(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  assets: AircraftEetcAssetRow[],
  fleetFootings: FleetTableFooting[],
  tableCounter: { next: number },
): void {
  for (const tbl of pdf.tables) {
    const titleStr = tbl.title ?? "";
    const bannerScale = tbl.bannerScale > 1n ? Number(tbl.bannerScale) : 1;

    const hdrs = tbl.headers.map((h) => normalizeLabel(h));
    const hasLabelHdr = hdrs.length > 0 && /\b(?:aircraft|railcar|equipment|asset|model|variant)\b/i.test(hdrs[0]!);
    let valCol: number | undefined;
    let rentCol: number | undefined;
    let lrfCol: number | undefined;
    let ageCol: number | undefined;
    let termCol: number | undefined;
    const offset = hasLabelHdr ? 1 : 0;
    for (let i = offset; i < hdrs.length; i++) {
      const h = hdrs[i]!;
      const ci = i - offset;
      if (valCol === undefined && /\b(?:appraised|maint.*adj|base|market|collateral)\s+value\b/i.test(h)) valCol = ci;
      else if (rentCol === undefined && /\b(?:monthly\s+(?:lease\s+)?rent|rent\s*\/\s*mo)\b/i.test(h)) rentCol = ci;
      else if (lrfCol === undefined && /\b(?:lrf|lease\s+rate\s+factor)\b/i.test(h)) lrfCol = ci;
      else if (ageCol === undefined && /\bage\b/i.test(h)) ageCol = ci;
      else if (termCol === undefined && /\b(?:remaining\s+term|lease\s+term|walt)\b/i.test(h)) termCol = ci;
    }

    if (hasLabelHdr && valCol !== undefined) {
      const start = assets.length;
      const curTableIdx = tableCounter.next;
      let totVal: ExtractedField | undefined;
      let totRent: ExtractedField | undefined;
      for (const row of tbl.rows) {
        const lbl = normalizeLabel(row.label);
        if (!lbl || ASSET_SUBTOTAL_SKIP_RE.test(lbl)) continue;
        const valCell = row.cells[valCol];
        const rentCell = rentCol !== undefined ? row.cells[rentCol] : undefined;
        const lrfCell = lrfCol !== undefined ? row.cells[lrfCol] : undefined;
        const ageCell = ageCol !== undefined ? row.cells[ageCol] : undefined;
        const termCell = termCol !== undefined ? row.cells[termCol] : undefined;

        if (ASSET_TOTAL_STOP_RE.test(lbl)) {
          if (valCell) {
            totVal = {
              value: pdfCellScaledValue(valCell, bannerScale, lbl),
              ref: { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${row.rowIndex}`, label: lbl, sourceKind: "pdf" },
              score: 10,
            };
          }
          if (rentCell) {
            totRent = {
              value: pdfCellScaledValue(rentCell, bannerScale, lbl),
              ref: { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${row.rowIndex}`, label: lbl, sourceKind: "pdf" },
              score: 10,
            };
          }
          break;
        }
        const av = valCell && !valCell.parsed.isPercent ? pdfCellScaledValue(valCell, bannerScale, lbl) : undefined;
        const mr = rentCell && !rentCell.parsed.isPercent ? pdfCellScaledValue(rentCell, bannerScale, lbl) : undefined;
        const lrfRaw = lrfCell ? pdfCellUnscaledValue(lrfCell) : undefined;
        const lrf = lrfRaw !== undefined && lrfCell ? (/\bbps\b/i.test(lrfCell.rawText) ? lrfRaw / 100 : lrfRaw) : undefined;
        const ageRaw = ageCell && !ageCell.parsed.isPercent ? pdfCellUnscaledValue(ageCell) : undefined;
        const age = ageRaw !== undefined && ageCell ? (/\b(?:mos?|months?)\b/i.test(ageCell.rawText) ? ageRaw / 12 : ageRaw) : undefined;
        const remRaw = termCell && !termCell.parsed.isPercent ? pdfCellUnscaledValue(termCell) : undefined;
        const rem = remRaw !== undefined && termCell ? (/\b(?:mos?|months?)\b/i.test(termCell.rawText) ? remRaw / 12 : remRaw) : undefined;
        // RT149-12: Extract inline MSN/Serial & Lessee from PDF row label when formatted as "Airbus A321neo (MSN-10412 / Delta Air Lines)"
        const msnMatch = lbl.match(/\b(MSN[-\s]?\d+[A-Z0-9-]*|SN[-\s]?\d+[A-Z0-9-]*)\b/i);
        const serialMsn = msnMatch ? msnMatch[1] : undefined;
        if (av !== undefined || mr !== undefined) {
          assets.push({
            assetLabel: lbl,
            row: row.rowIndex + 1,
            tableIdx: curTableIdx,
            serialMsn,
            ageYears: age,
            remainingLeaseYears: rem,
            appraisedValue: av,
            monthlyRent: mr,
            lrfPct: lrf,
            refs: {
              appraisedValue: av !== undefined ? { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${row.rowIndex}`, label: lbl, sourceKind: "pdf" } : undefined,
              monthlyRent: mr !== undefined ? { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${row.rowIndex}`, label: lbl, sourceKind: "pdf" } : undefined,
            },
          });
        }
      }
      if (assets.length > start) {
        tableCounter.next++;
        if (totVal || totRent) {
          fleetFootings.push({
            sheet: `PDF p.${tbl.page}`,
            tableIdx: curTableIdx,
            start,
            end: assets.length,
            appraisedValue: totVal,
            monthlyRent: totRent,
          });
        }
      }
      continue;
    }

    // RT149-12: Select latest non-projected period column across multi-column PDF tables!
    const colHdrs = hdrs.length > 1 ? hdrs.slice(1) : hdrs;
    let bestPdfCol = 0;
    let bestPdfRank = -1;
    let foundNonProj = false;
    for (let ci = 0; ci < colHdrs.length; ci++) {
      const ch = colHdrs[ci]!;
      if (PROJECTED_COL_HEADER_RE.test(ch)) continue;
      foundNonProj = true;
      const rk = parsePeriodSortRank(ch);
      if (rk !== undefined && rk >= bestPdfRank) {
        bestPdfRank = rk;
        bestPdfCol = ci;
      }
    }
    if (!foundNonProj) bestPdfCol = 0;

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
      const isMos = MONTHS_FIELDS.has(matched.key);
      const isNonMoney = NON_MONEY_FIELDS.has(matched.key);
      const hasCcySym = /[$€£¥₹]|\b(?:USD|EUR|GBP|CHF|CAD|AUD|JPY|INR)\b/i.test(raw);
      const isSuffixScaled = cell.parsed.scaleMultiplier > 1n && cell.scaleSource !== "banner" && cell.scaleSource !== "row_override";
      const isBps = /\bbps\b/i.test(raw);
      const isYrsRaw = /\b(?:yrs?|years?)\b/i.test(raw);
      const isMosRaw = /\b(?:mos?|months?|mths?)\b/i.test(raw);

      if (!isNonMoney && (cell.parsed.isPercent || /%|bps|\bx\b|yrs?|years?|mos?|months?|days?/i.test(raw))) continue;
      if (isPct && (hasCcySym || isSuffixScaled || /\bx\b|yrs?|years?|mos?|months?|days?/i.test(raw))) continue;
      if ((isMult || isYrs || isMos) && (cell.parsed.isPercent || /%|bps/.test(raw) || hasCcySym || isSuffixScaled)) continue;

      let val: number;
      if (isNonMoney) {
        const unscaled = pdfCellUnscaledValue(cell);
        if (isPct && isBps) val = unscaled / 100;
        else if (isYrs && isMosRaw) val = unscaled / 12;
        else if (isMos && isYrsRaw) val = unscaled * 12;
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

  // RT149-12: Also ingest anchored EETC narrative claims when present!
  for (const nc of pdf.narrativeClaims ?? []) {
    const lbl = normalizeLabel(nc.label ?? "");
    if (!lbl) continue;
    const matched = matchFieldKey(lbl);
    if (!matched) continue;
    const raw = (nc.rawText ?? "").trim();
    const isPct = PCT_FIELDS.has(matched.key);
    const isMult = MULT_FIELDS.has(matched.key);
    const isYrs = YEARS_FIELDS.has(matched.key);
    const isMos = MONTHS_FIELDS.has(matched.key);
    const isNonMoney = NON_MONEY_FIELDS.has(matched.key);
    const hasCcySym = /[$€£¥₹]|\b(?:USD|EUR|GBP|CHF|CAD|AUD|JPY|INR)\b/i.test(raw);
    const rawNum = Number(nc.parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(rawNum)) continue;
    if (!isNonMoney && (nc.parsed.isPercent || /%|bps|\bx\b|yrs?|years?|mos?|months?|days?/i.test(raw))) continue;
    if (isPct && (hasCcySym || nc.parsed.scaleMultiplier > 1n)) continue;
    if ((isMult || isYrs || isMos) && (nc.parsed.isPercent || /%|bps/.test(raw) || hasCcySym || nc.parsed.scaleMultiplier > 1n)) continue;
    const val = isPct && /\bbps\b/i.test(raw)
      ? rawNum / 100
      : isYrs && /\b(?:mos?|months?)\b/i.test(raw)
        ? rawNum / 12
        : isMos && /\b(?:yrs?|years?)\b/i.test(raw)
          ? rawNum * 12
          : rawNum;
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

// RT149-21: Proper ISO/symbol formatting for all 23 currencies (CHF, CAD, AUD, SGD, etc. — never bare "$"!)
export function formatEetcMoney(v: number | undefined, currency = "USD"): string {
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

export function runAircraftEetcAudit(input: AircraftEetcAuditInput): AircraftEetcAuditReport {
  const options = input.options ?? {};
  const sourceKind: "xlsx" | "pdf" | "combined" =
    input.xlsxModel && input.pdfModel ? "combined" : input.xlsxModel ? "xlsx" : "pdf";
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "eetc_model";

  const maxSeniorLtvPct = options.maxSeniorLtvPct ?? 55.0;
  const minDscrX = options.minDscrX ?? 1.25;
  const minLiquidityMonths = options.minLiquidityMonths ?? 18.0;
  const maxFleetAgeYears = options.maxFleetAgeYears ?? 10.0;
  const maxLesseeConcCapPct = options.maxLesseeConcPct ?? 20.0;

  let currency = options.currency?.toUpperCase() || "";
  if (!currency && input.xlsxModel) {
    for (const s of input.xlsxModel.sheets) {
      if (/^_crossfoot_/i.test(s.name)) continue;
      for (const cell of s.cells.values()) {
        if (cell.row <= 6) {
          const txt = getCellText(cell);
          if (txt) {
            const c = detectCurrencyFromBanner(txt);
            if (c) {
              currency = c;
              break;
            }
          }
        }
        const nfCcy = detectCurrencyFromNumFmt(cell.numFmt);
        if (nfCcy) {
          currency = nfCcy;
          break;
        }
      }
      if (currency) break;
    }
  }
  if (!currency && input.pdfModel) {
    for (const tbl of input.pdfModel.tables) {
      const probes = [tbl.title ?? "", ...tbl.headers];
      for (const pr of probes) {
        if (!pr) continue;
        const c = detectCurrencyFromBanner(pr);
        if (c) {
          currency = c;
          break;
        }
      }
      if (currency) break;
    }
  }
  if (!currency) currency = "USD";

  const fields = new Map<FieldKey, ExtractedField>();
  const assets: AircraftEetcAssetRow[] = [];
  const fleetFootings: FleetTableFooting[] = [];
  const checks: AircraftEetcAuditCheck[] = [];
  const warnings: string[] = [];
  const tableCounter = { next: 0 };
  let explicitSheetsCount = 0;

  if (input.xlsxModel) {
    const sheets = input.xlsxModel.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    const explicitSheets = sheets.filter((s) => EXPLICIT_EETC_SHEET_RE.test(s.name));
    explicitSheetsCount = explicitSheets.length;

    const parsedSheets = sheets.map((s) => {
      const sFields = new Map<FieldKey, ExtractedField>();
      const sRows: AircraftEetcAssetRow[] = [];
      const sFootings: FleetTableFooting[] = [];
      parseSheetFieldsAndFleet(s, sFields, sRows, sFootings, tableCounter, EXPLICIT_EETC_SHEET_RE.test(s.name));
      let sCore = 0;
      for (const k of CORE_EETC_ANCHORS) if (sFields.has(k)) sCore++;
      const sRank = parsePeriodSortRank(s.name) ?? 0;
      return { sheet: s, sFields, sRows, sFootings, sCore, sRank, isExplicit: EXPLICIT_EETC_SHEET_RE.test(s.name) };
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
      let contributed = ps.isExplicit;
      for (const [k, v] of ps.sFields.entries()) {
        if (!fields.has(k)) {
          fields.set(k, v);
          contributed = true;
        }
      }
      const offsetStart = assets.length;
      if (ps.sRows.length > 0) contributed = true;
      assets.push(...ps.sRows);
      for (const f of ps.sFootings) {
        fleetFootings.push({ ...f, start: f.start + offsetStart, end: f.end + offsetStart });
      }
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
              id: `EETC-ERR-${errIdx}`,
              kind: "EETC_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency,
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. EETC LTV cascade, DSCR & liquidity proofs cannot be certified with broken formulas.`,
              refs: [{ sheet: s.name, address: addr, label: err, sourceKind: "xlsx" }],
            });
          }
        }
      }
    }
  }

  if (input.pdfModel) {
    parsePdfEetc(input.pdfModel, fields, assets, fleetFootings, tableCounter);
  }

  let distinctiveCount = 0;
  for (const k of DISTINCTIVE_EETC_ANCHORS) if (fields.has(k)) distinctiveCount++;
  let coreAnchorCount = 0;
  for (const k of CORE_EETC_ANCHORS) if (fields.has(k)) coreAnchorCount++;

  // RT149-02: Workbook-level exclusion guard against unambiguous CMBS/RMBS/CLO/REIT/Auto-ABS/ASC-842 models when explicit EETC anchors don't dominate!
  let hasNonEetcDomain = false;
  if (input.xlsxModel) {
    for (const s of input.xlsxModel.sheets) {
      if (/^_crossfoot_/i.test(s.name)) continue;
      if (NON_EETC_EXCLUSION_RE.test(s.name)) { hasNonEetcDomain = true; break; }
      for (const cell of s.cells.values()) {
        if (cell.row <= 3) {
          const t = getCellText(cell);
          if (t && NON_EETC_EXCLUSION_RE.test(t)) { hasNonEetcDomain = true; break; }
        }
      }
      if (hasNonEetcDomain) break;
    }
  }
  if (!hasNonEetcDomain && input.pdfModel) {
    for (const tbl of input.pdfModel.tables) {
      if (tbl.title && NON_EETC_EXCLUSION_RE.test(tbl.title)) { hasNonEetcDomain = true; break; }
    }
  }
  const hasHardAviationRailcarAnchor =
    fields.has("halfLifeBaseValue") ||
    fields.has("maintenanceAdjustment") ||
    fields.has("appraisedFleetValue") ||
    fields.has("leaseRateFactorPct") ||
    fields.has("fleetAgeYears") ||
    explicitSheetsCount > 0;

  const isStandalonePdfFleet = !input.xlsxModel && Boolean(input.pdfModel) && assets.length >= 2;
  if (
    (hasNonEetcDomain && !hasHardAviationRailcarAnchor) ||
    (distinctiveCount === 0 && !(explicitSheetsCount > 0 && assets.length > 0) && !isStandalonePdfFleet) ||
    (coreAnchorCount < 2 && assets.length === 0)
  ) {
    warnings.push(
      "Insufficient Aircraft / Railcar ABS / EETC anchors detected (need >= 1 distinctive anchor among Half-Life Base Value, Appraised Fleet Value, Class A/B LTV, Lease Rate Factor, Liquidity Facility Size/Months, Maintenance Reserve Balance/Coverage, WALT, or Fleet Age + >= 1 supporting metric or Collateral Fleet Schedule).",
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
        assetCount: 0,
        eetcScore: 0,
        eetcGrade: "F",
      },
      checks: keptChecks,
      assets: [],
      warnings,
    };
  }

  const getVal = (k: FieldKey): number | undefined => fields.get(k)?.value;
  const getRef = (k: FieldKey): AircraftEetcCellRef | undefined => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): AircraftEetcCellRef[] =>
    keys.map((k) => getRef(k)).filter((r): r is AircraftEetcCellRef => r !== undefined);

  const hasExplicitMat = options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0;
  const scaleBase = Math.max(
    Math.abs(getVal("appraisedFleetValue") ?? 0),
    Math.abs(getVal("halfLifeBaseValue") ?? 0),
    Math.abs(getVal("totalDebt") ?? 0),
    Math.abs(getVal("classADebt") ?? 0),
    1,
  );
  const moneyTol = hasExplicitMat ? options.materiality! : Math.max(1000, scaleBase * 0.001);

  const addCheck = (chk: Omit<AircraftEetcAuditCheck, "severity"> & { severity?: "GREEN" | "AMBER" | "RED" }) => {
    const severity: "GREEN" | "AMBER" | "RED" =
      chk.severity ?? (chk.status === "PASS" ? "GREEN" : chk.status === "WARNING" ? "AMBER" : "RED");
    checks.push({ ...chk, severity });
  };

  const halfLifeBaseValue = getVal("halfLifeBaseValue");
  const maintenanceAdjustment = getVal("maintenanceAdjustment");
  const appraisedFleetValue = getVal("appraisedFleetValue");
  const classAADebt = getVal("classAADebt");
  const classADebt = getVal("classADebt");
  const classBDebt = getVal("classBDebt");
  const classCDebt = getVal("classCDebt");
  const totalDebt = getVal("totalDebt");
  const classAALtvPct = getVal("classAALtvPct");
  const classALtvPct = getVal("classALtvPct");
  const classBLtvPct = getVal("classBLtvPct");
  const totalLtvPct = getVal("totalLtvPct");
  const equityCushion = getVal("equityCushion");
  const equityCushionPct = getVal("equityCushionPct");
  const monthlyLeaseRevenue = getVal("monthlyLeaseRevenue");
  const annualLeaseRevenue = getVal("annualLeaseRevenue");
  const leaseRateFactorPct = getVal("leaseRateFactorPct");
  const operatingExpenses = getVal("operatingExpenses");
  const cfads = getVal("cfads");
  const annualInterestExpense = getVal("annualInterestExpense");
  const scheduledPrincipalAmort = getVal("scheduledPrincipalAmort");
  const annualDebtService = getVal("annualDebtService");
  const dscrX = getVal("dscrX");
  const icrX = getVal("icrX");
  const liquidityFacilitySize = getVal("liquidityFacilitySize");
  const liquidityCoverageMonths = getVal("liquidityCoverageMonths");
  const maintenanceReserveBalance = getVal("maintenanceReserveBalance");
  const securityDeposits = getVal("securityDeposits");
  const totalCashReserves = getVal("totalCashReserves");
  const estimatedMaintenanceLiability = getVal("estimatedMaintenanceLiability");
  const maintReserveCoveragePct = getVal("maintReserveCoveragePct");
  const waltYears = getVal("waltYears");
  const fleetAgeYears = getVal("fleetAgeYears");
  const fleetUtilizationPct = getVal("fleetUtilizationPct");

  const primarySheet = fields.values().next().value?.ref.sheet ?? input.xlsxModel?.sheets[0]?.name ?? "EETC_Summary";

  // ── 1. COLLATERAL APPRAISAL & TRANCHE LTV CASCADE ──
  const nonPosChecks: Array<[string, FieldKey, string, number | undefined, boolean]> = [
    ["EETC-HALFLIFE-NONPOS", "halfLifeBaseValue", "Half-Life Base Value", halfLifeBaseValue, true],
    ["EETC-APPRAISED-NONPOS", "appraisedFleetValue", "Appraised Fleet Value", appraisedFleetValue, true],
    ["EETC-CLASSAA-NEG", "classAADebt", "Class AA Super-Senior Debt", classAADebt, false],
    ["EETC-CLASSA-NEG", "classADebt", "Class A Senior Debt", classADebt, false],
    ["EETC-CLASSB-NEG", "classBDebt", "Class B Mezz Debt", classBDebt, false],
    ["EETC-CLASSC-NEG", "classCDebt", "Class C Junior Debt", classCDebt, false],
    ["EETC-TOTAL-DEBT-NEG", "totalDebt", "Total Securitized Debt", totalDebt, false],
    ["EETC-MONTHLY-RENT-NEG", "monthlyLeaseRevenue", "Monthly Lease Revenue", monthlyLeaseRevenue, false],
    ["EETC-ANNUAL-RENT-NEG", "annualLeaseRevenue", "Annual Lease Revenue", annualLeaseRevenue, false],
    ["EETC-INTEREST-NONPOS", "annualInterestExpense", "Annual Interest Expense", annualInterestExpense, true],
    ["EETC-AMORT-NEG", "scheduledPrincipalAmort", "Scheduled Principal Amortization", scheduledPrincipalAmort, false],
    ["EETC-DEBT-SVC-NONPOS", "annualDebtService", "Annual Debt Service", annualDebtService, true],
    ["EETC-LIQ-FAC-NEG", "liquidityFacilitySize", "Liquidity Facility Size", liquidityFacilitySize, false],
    ["EETC-MAINT-RES-NEG", "maintenanceReserveBalance", "Maintenance Reserve Balance", maintenanceReserveBalance, false],
    ["EETC-SEC-DEP-NEG", "securityDeposits", "Security Deposits", securityDeposits, false],
    ["EETC-MAINT-LIAB-NONPOS", "estimatedMaintenanceLiability", "Estimated Maintenance Liability", estimatedMaintenanceLiability, true],
  ];
  for (const [id, fk, lbl, val, mustBePos] of nonPosChecks) {
    if (val !== undefined && (mustBePos ? val <= 0 : val < 0)) {
      addCheck({
        id,
        kind: fk.includes("Debt") || fk.includes("Value") ? "EETC_LTV_CASCADE" : fk.includes("Maint") || fk.includes("Sec") ? "EETC_MAINT_FLEET" : "EETC_DSCR_LIQUIDITY",
        sheetName: getRef(fk)?.sheet ?? primarySheet,
        category: "Sign & Domain Integrity",
        title: `${lbl} Must Be ${mustBePos ? "Positive" : "Non-Negative"}`,
        expectedValue: 0,
        actualValue: val,
        variance: val,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `${lbl} (${formatEetcMoney(val, currency)}) violates sign/positivity constraint.`,
        refs: collectRefs(fk),
      });
    }
  }

  if (halfLifeBaseValue !== undefined && maintenanceAdjustment !== undefined && appraisedFleetValue !== undefined) {
    const expVal = halfLifeBaseValue + maintenanceAdjustment;
    const diff = appraisedFleetValue - expVal;
    addCheck({
      id: "EETC-APPRAISAL-BRIDGE",
      kind: "EETC_LTV_CASCADE",
      sheetName: getRef("appraisedFleetValue")?.sheet ?? primarySheet,
      category: "Collateral Appraisal & LTV Cascade",
      title: "Appraised Fleet Value Bridge (Half-Life Base + Maint Adjustment)",
      expectedValue: expVal,
      actualValue: appraisedFleetValue,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= moneyTol ? "PASS" : "FAIL",
      detail: `Expected Maint-Adjusted Appraised Value = ${formatEetcMoney(expVal, currency)} vs Reported ${formatEetcMoney(appraisedFleetValue, currency)}.`,
      refs: collectRefs("halfLifeBaseValue", "maintenanceAdjustment", "appraisedFleetValue"),
    });
  }

  // RT149-06: Support dual-senior Class AA + Class A EETC structures cleanly without dropping either senior tranche!
  const presentTrancheCount = [classAADebt, classADebt, classBDebt, classCDebt].filter((x) => x !== undefined).length;
  const trancheSum =
    presentTrancheCount >= 2
      ? (classAADebt ?? 0) + (classADebt ?? 0) + (classBDebt ?? 0) + (classCDebt ?? 0)
      : undefined;
  if (trancheSum !== undefined && totalDebt !== undefined) {
    const diff = totalDebt - trancheSum;
    addCheck({
      id: "EETC-DEBT-ROLLUP",
      kind: "EETC_LTV_CASCADE",
      sheetName: getRef("totalDebt")?.sheet ?? primarySheet,
      category: "Collateral Appraisal & LTV Cascade",
      title: "EETC / ABS Tranche Debt Rollup (Class AA + Class A + Class B + Class C = Total Debt)",
      expectedValue: trancheSum,
      actualValue: totalDebt,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= moneyTol ? "PASS" : "FAIL",
      detail: `Sum of Tranches = ${formatEetcMoney(trancheSum, currency)} vs Reported Total Debt ${formatEetcMoney(totalDebt, currency)}.`,
      refs: collectRefs("classAADebt", "classADebt", "classBDebt", "classCDebt", "totalDebt"),
    });
  }

  const effAppraised = appraisedFleetValue ?? halfLifeBaseValue;
  const seniorCumDebt =
    classAADebt !== undefined || classADebt !== undefined ? (classAADebt ?? 0) + (classADebt ?? 0) : undefined;
  const effTotalDebt = totalDebt ?? trancheSum ?? seniorCumDebt;

  let computedClassAALtv: number | undefined;
  if (classAADebt !== undefined && effAppraised !== undefined && effAppraised > 0) {
    computedClassAALtv = (classAADebt / effAppraised) * 100;
    if (classAALtvPct !== undefined) {
      const diff = classAALtvPct - computedClassAALtv;
      addCheck({
        id: "EETC-CLASSAA-LTV-PROOF",
        kind: "EETC_LTV_CASCADE",
        sheetName: getRef("classAALtvPct")?.sheet ?? primarySheet,
        category: "Collateral Appraisal & LTV Cascade",
        title: "Super-Senior Class AA LTV Proof (Class AA Debt / Appraised Fleet Value)",
        expectedValue: computedClassAALtv,
        actualValue: classAALtvPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Class AA / Appraised Fleet = ${computedClassAALtv.toFixed(2)}% vs Reported ${classAALtvPct.toFixed(2)}%.`,
        refs: collectRefs("classAADebt", "appraisedFleetValue", "classAALtvPct"),
      });
    }
  }

  let computedClassALtv: number | undefined;
  if (seniorCumDebt !== undefined && effAppraised !== undefined && effAppraised > 0) {
    computedClassALtv = (seniorCumDebt / effAppraised) * 100;
    if (classALtvPct !== undefined) {
      const diff = classALtvPct - computedClassALtv;
      addCheck({
        id: "EETC-CLASSA-LTV-PROOF",
        kind: "EETC_LTV_CASCADE",
        sheetName: getRef("classALtvPct")?.sheet ?? primarySheet,
        category: "Collateral Appraisal & LTV Cascade",
        title: classAADebt !== undefined ? "Senior Cumulative LTV Proof ((Class AA + Class A) / Appraised Fleet Value)" : "Senior Class A LTV Proof (Class A Debt / Appraised Fleet Value)",
        expectedValue: computedClassALtv,
        actualValue: classALtvPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Senior Debt / Appraised Fleet = ${computedClassALtv.toFixed(2)}% vs Reported ${classALtvPct.toFixed(2)}%.`,
        refs: collectRefs("classAADebt", "classADebt", "appraisedFleetValue", "classALtvPct"),
      });
    }
  }

  const effSeniorLtv =
    computedClassALtv !== undefined && classALtvPct !== undefined
      ? Math.max(computedClassALtv, classALtvPct)
      : (classALtvPct ?? computedClassALtv);
  if (effSeniorLtv !== undefined) {
    const status: AircraftEetcCheckStatus = effSeniorLtv > 70.0 ? "FAIL" : effSeniorLtv > maxSeniorLtvPct ? "WARNING" : "PASS";
    addCheck({
      id: "EETC-SENIOR-LTV-GATE",
      kind: "EETC_LTV_CASCADE",
      sheetName: getRef("classALtvPct")?.sheet ?? primarySheet,
      category: "Collateral Appraisal & LTV Cascade",
      title: `Senior Class A LTV Ceiling (<= ${maxSeniorLtvPct.toFixed(1)}%, non-overridable FAIL > 70.0%)`,
      expectedValue: maxSeniorLtvPct,
      actualValue: effSeniorLtv,
      variance: effSeniorLtv - maxSeniorLtvPct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Senior Class A LTV (${effSeniorLtv.toFixed(2)}%) stays within investment-grade <= ${maxSeniorLtvPct.toFixed(1)}% cap.`
          : status === "WARNING"
            ? `WATCH: Senior Class A LTV (${effSeniorLtv.toFixed(2)}%) exceeds target <= ${maxSeniorLtvPct.toFixed(1)}%.`
            : `CRITICAL LTV BREACH: Senior Class A LTV (${effSeniorLtv.toFixed(2)}%) exceeds 70.0% non-overridable EETC ceiling!`,
      refs: collectRefs("classALtvPct", "classAADebt", "classADebt", "appraisedFleetValue"),
    });
  }

  let computedClassBLtv: number | undefined;
  if (seniorCumDebt !== undefined && classBDebt !== undefined && effAppraised !== undefined && effAppraised > 0) {
    computedClassBLtv = ((seniorCumDebt + classBDebt) / effAppraised) * 100;
    if (classBLtvPct !== undefined) {
      const diff = classBLtvPct - computedClassBLtv;
      addCheck({
        id: "EETC-CLASSB-LTV-PROOF",
        kind: "EETC_LTV_CASCADE",
        sheetName: getRef("classBLtvPct")?.sheet ?? primarySheet,
        category: "Collateral Appraisal & LTV Cascade",
        title: "Class B Cumulative LTV Proof ((Senior + Class B) / Appraised Fleet Value)",
        expectedValue: computedClassBLtv,
        actualValue: classBLtvPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `(Senior + Class B) / Appraised Fleet = ${computedClassBLtv.toFixed(2)}% vs Reported ${classBLtvPct.toFixed(2)}%.`,
        refs: collectRefs("classAADebt", "classADebt", "classBDebt", "appraisedFleetValue", "classBLtvPct"),
      });
    }
  }

  // RT149-08: Institutional Class B Cumulative LTV Gate (<= 70% target, non-overridable FAIL > 85%)!
  const effClassBLtv =
    computedClassBLtv !== undefined && classBLtvPct !== undefined
      ? Math.max(computedClassBLtv, classBLtvPct)
      : (classBLtvPct ?? computedClassBLtv);
  if (effClassBLtv !== undefined) {
    const status: AircraftEetcCheckStatus = effClassBLtv > 85.0 ? "FAIL" : effClassBLtv > 70.0 ? "WARNING" : "PASS";
    addCheck({
      id: "EETC-CLASSB-LTV-GATE",
      kind: "EETC_LTV_CASCADE",
      sheetName: getRef("classBLtvPct")?.sheet ?? primarySheet,
      category: "Collateral Appraisal & LTV Cascade",
      title: "Class B Cumulative LTV Gate (<= 70.0%, non-overridable FAIL > 85.0%)",
      expectedValue: 70.0,
      actualValue: effClassBLtv,
      variance: effClassBLtv - 70.0,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Class B Cumulative LTV (${effClassBLtv.toFixed(2)}%) stays within <= 70.0% ceiling.`
          : status === "WARNING"
            ? `WATCH: Class B Cumulative LTV (${effClassBLtv.toFixed(2)}%) exceeds 70.0% mezz threshold.`
            : `CRITICAL MEZZ LTV BREACH: Class B Cumulative LTV (${effClassBLtv.toFixed(2)}%) exceeds 85.0% non-overridable ceiling!`,
      refs: collectRefs("classBLtvPct", "classAADebt", "classADebt", "classBDebt", "appraisedFleetValue"),
    });
  }

  let computedTotalLtv: number | undefined;
  if (effTotalDebt !== undefined && effAppraised !== undefined && effAppraised > 0) {
    computedTotalLtv = (effTotalDebt / effAppraised) * 100;
    if (totalLtvPct !== undefined) {
      const diff = totalLtvPct - computedTotalLtv;
      addCheck({
        id: "EETC-TOTAL-LTV-PROOF",
        kind: "EETC_LTV_CASCADE",
        sheetName: getRef("totalLtvPct")?.sheet ?? primarySheet,
        category: "Collateral Appraisal & LTV Cascade",
        title: "Aggregate / Total LTV Proof (Total Debt / Appraised Fleet Value)",
        expectedValue: computedTotalLtv,
        actualValue: totalLtvPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Total Debt / Appraised Fleet = ${computedTotalLtv.toFixed(2)}% vs Reported ${totalLtvPct.toFixed(2)}%.`,
        refs: collectRefs("totalDebt", "appraisedFleetValue", "totalLtvPct"),
      });
    }
  }

  const effTotalLtv =
    computedTotalLtv !== undefined && totalLtvPct !== undefined
      ? Math.max(computedTotalLtv, totalLtvPct)
      : (totalLtvPct ?? computedTotalLtv);
  if (effTotalLtv !== undefined) {
    const status: AircraftEetcCheckStatus = effTotalLtv > 95.0 ? "FAIL" : effTotalLtv > 80.0 ? "WARNING" : "PASS";
    addCheck({
      id: "EETC-TOTAL-LTV-GATE",
      kind: "EETC_LTV_CASCADE",
      sheetName: getRef("totalLtvPct")?.sheet ?? primarySheet,
      category: "Collateral Appraisal & LTV Cascade",
      title: "Aggregate / Class C LTV Gate (<= 80.0%, FAIL > 95.0%)",
      expectedValue: 80.0,
      actualValue: effTotalLtv,
      variance: effTotalLtv - 80.0,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Aggregate LTV (${effTotalLtv.toFixed(2)}%) leaves >= 20% collateral equity cushion.`
          : status === "WARNING"
            ? `WATCH: Aggregate LTV (${effTotalLtv.toFixed(2)}%) exceeds 80.0% prudent cap.`
            : `CRITICAL UNDERCOLLATERALIZATION: Aggregate LTV (${effTotalLtv.toFixed(2)}%) exceeds 95.0% ceiling!`,
      refs: collectRefs("totalLtvPct", "totalDebt", "appraisedFleetValue"),
    });
  }

  if (effAppraised !== undefined && effTotalDebt !== undefined && equityCushion !== undefined) {
    const expEq = effAppraised - effTotalDebt;
    const diff = equityCushion - expEq;
    addCheck({
      id: "EETC-EQUITY-CUSHION-PROOF",
      kind: "EETC_LTV_CASCADE",
      sheetName: getRef("equityCushion")?.sheet ?? primarySheet,
      category: "Collateral Appraisal & LTV Cascade",
      title: "Collateral Equity Cushion Bridge (Appraised Fleet Value − Total Debt)",
      expectedValue: expEq,
      actualValue: equityCushion,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= moneyTol ? "PASS" : "FAIL",
      detail: `Expected Equity Cushion = ${formatEetcMoney(expEq, currency)} vs Reported ${formatEetcMoney(equityCushion, currency)}.`,
      refs: collectRefs("appraisedFleetValue", "totalDebt", "equityCushion"),
    });
  }

  if (effTotalLtv !== undefined && equityCushionPct !== undefined) {
    const expEqPct = 100 - (computedTotalLtv ?? totalLtvPct ?? effTotalLtv);
    const diff = equityCushionPct - expEqPct;
    addCheck({
      id: "EETC-EQUITY-CUSHION-PCT-PROOF",
      kind: "EETC_LTV_CASCADE",
      sheetName: getRef("equityCushionPct")?.sheet ?? primarySheet,
      category: "Collateral Appraisal & LTV Cascade",
      title: "Equity Cushion % Proof (100% − Total LTV %)",
      expectedValue: expEqPct,
      actualValue: equityCushionPct,
      variance: diff,
      unit: "PCT",
      currency,
      status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
      detail: `Expected Equity Cushion = ${expEqPct.toFixed(2)}% vs Reported ${equityCushionPct.toFixed(2)}%.`,
      refs: collectRefs("equityCushionPct", "totalLtvPct"),
    });
  }

  // ── 2. LEASE ECONOMICS, DSCR & 18-MONTH LIQUIDITY FACILITY ──
  if (monthlyLeaseRevenue !== undefined && annualLeaseRevenue !== undefined) {
    const expAnn = monthlyLeaseRevenue * 12;
    const diff = annualLeaseRevenue - expAnn;
    const rentTol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(expAnn) * 0.005);
    addCheck({
      id: "EETC-ANNUAL-RENT-PROOF",
      kind: "EETC_DSCR_LIQUIDITY",
      sheetName: getRef("annualLeaseRevenue")?.sheet ?? primarySheet,
      category: "Lease Economics, DSCR & Liquidity Facility",
      title: "Annualized Lease Revenue Proof (Monthly Lease Revenue × 12)",
      expectedValue: expAnn,
      actualValue: annualLeaseRevenue,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= rentTol ? "PASS" : "FAIL",
      detail: `Monthly Rent × 12 = ${formatEetcMoney(expAnn, currency)} vs Reported ${formatEetcMoney(annualLeaseRevenue, currency)}.`,
      refs: collectRefs("monthlyLeaseRevenue", "annualLeaseRevenue"),
    });
  }

  let computedLrf: number | undefined;
  const effMonthlyRent = monthlyLeaseRevenue ?? (annualLeaseRevenue !== undefined ? annualLeaseRevenue / 12 : undefined);
  if (effMonthlyRent !== undefined && effAppraised !== undefined && effAppraised > 0) {
    computedLrf = (effMonthlyRent / effAppraised) * 100;
    if (leaseRateFactorPct !== undefined) {
      const diff = leaseRateFactorPct - computedLrf;
      addCheck({
        id: "EETC-LRF-PROOF",
        kind: "EETC_DSCR_LIQUIDITY",
        sheetName: getRef("leaseRateFactorPct")?.sheet ?? primarySheet,
        category: "Lease Economics, DSCR & Liquidity Facility",
        title: "Portfolio Lease Rate Factor Proof (Monthly Rent / Appraised Fleet Value)",
        expectedValue: computedLrf,
        actualValue: leaseRateFactorPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.03 ? "PASS" : "FAIL",
        detail: `Implied Monthly LRF = ${computedLrf.toFixed(3)}% vs Reported ${leaseRateFactorPct.toFixed(3)}%.`,
        refs: collectRefs("monthlyLeaseRevenue", "appraisedFleetValue", "leaseRateFactorPct"),
      });
    }
  }
  const effLrf = computedLrf !== undefined && leaseRateFactorPct !== undefined ? Math.min(computedLrf, leaseRateFactorPct) : (leaseRateFactorPct ?? computedLrf);
  if (effLrf !== undefined) {
    const status: AircraftEetcCheckStatus = effLrf < 0.45 ? "FAIL" : effLrf < 0.60 ? "WARNING" : "PASS";
    addCheck({
      id: "EETC-LRF-GATE",
      kind: "EETC_DSCR_LIQUIDITY",
      sheetName: getRef("leaseRateFactorPct")?.sheet ?? primarySheet,
      category: "Lease Economics, DSCR & Liquidity Facility",
      title: "Lease Rate Factor Yield Floor (>= 0.60% / mo, FAIL < 0.45%)",
      expectedValue: 0.60,
      actualValue: effLrf,
      variance: effLrf - 0.60,
      unit: "PCT",
      currency,
      status,
      detail: `Portfolio Monthly LRF = ${effLrf.toFixed(3)}% (threshold >= 0.60%).`,
      refs: collectRefs("leaseRateFactorPct", "monthlyLeaseRevenue", "appraisedFleetValue"),
    });
  }

  const effAnnRent = annualLeaseRevenue ?? (monthlyLeaseRevenue !== undefined ? monthlyLeaseRevenue * 12 : undefined);
  if (effAnnRent !== undefined && operatingExpenses !== undefined && cfads !== undefined) {
    const expCfads = effAnnRent - Math.abs(operatingExpenses);
    const diff = cfads - expCfads;
    const cfTol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(effAnnRent) * 0.005);
    addCheck({
      id: "EETC-CFADS-PROOF",
      kind: "EETC_DSCR_LIQUIDITY",
      sheetName: getRef("cfads")?.sheet ?? primarySheet,
      category: "Lease Economics, DSCR & Liquidity Facility",
      title: "CFADS Proof (Annual Lease Revenue − Operating / Servicing Expenses)",
      expectedValue: expCfads,
      actualValue: cfads,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= cfTol ? "PASS" : "FAIL",
      detail: `Expected CFADS = ${formatEetcMoney(expCfads, currency)} vs Reported ${formatEetcMoney(cfads, currency)}.`,
      refs: collectRefs("annualLeaseRevenue", "operatingExpenses", "cfads"),
    });
  }

  if (annualInterestExpense !== undefined && scheduledPrincipalAmort !== undefined && annualDebtService !== undefined) {
    const expDs = annualInterestExpense + scheduledPrincipalAmort;
    const diff = annualDebtService - expDs;
    const dsTol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(expDs) * 0.005);
    addCheck({
      id: "EETC-DEBT-SERVICE-PROOF",
      kind: "EETC_DSCR_LIQUIDITY",
      sheetName: getRef("annualDebtService")?.sheet ?? primarySheet,
      category: "Lease Economics, DSCR & Liquidity Facility",
      title: "Annual Debt Service Proof (Interest Expense + Scheduled Principal Amort)",
      expectedValue: expDs,
      actualValue: annualDebtService,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= dsTol ? "PASS" : "FAIL",
      detail: `Interest + Principal = ${formatEetcMoney(expDs, currency)} vs Reported Debt Service ${formatEetcMoney(annualDebtService, currency)}.`,
      refs: collectRefs("annualInterestExpense", "scheduledPrincipalAmort", "annualDebtService"),
    });
  }

  const effDebtService =
    annualDebtService ??
    (annualInterestExpense !== undefined && scheduledPrincipalAmort !== undefined ? annualInterestExpense + scheduledPrincipalAmort : undefined);
  let computedDscr: number | undefined;
  if (cfads !== undefined && effDebtService !== undefined && effDebtService > 0) {
    computedDscr = cfads / effDebtService;
    if (dscrX !== undefined) {
      const diff = dscrX - computedDscr;
      addCheck({
        id: "EETC-DSCR-PROOF",
        kind: "EETC_DSCR_LIQUIDITY",
        sheetName: getRef("dscrX")?.sheet ?? primarySheet,
        category: "Lease Economics, DSCR & Liquidity Facility",
        title: "Debt Service Coverage Ratio Proof (CFADS / Annual Debt Service)",
        expectedValue: computedDscr,
        actualValue: dscrX,
        variance: diff,
        unit: "MULTIPLE",
        currency,
        status: Math.abs(diff) <= 0.03 ? "PASS" : "FAIL",
        detail: `CFADS / Debt Service = ${computedDscr.toFixed(2)}x vs Reported ${dscrX.toFixed(2)}x.`,
        refs: collectRefs("cfads", "annualDebtService", "dscrX"),
      });
    }
  }
  const effDscr = computedDscr !== undefined && dscrX !== undefined ? Math.min(computedDscr, dscrX) : (dscrX ?? computedDscr);
  if (effDscr !== undefined) {
    const status: AircraftEetcCheckStatus = effDscr < 1.10 ? "FAIL" : effDscr < minDscrX ? "WARNING" : "PASS";
    addCheck({
      id: "EETC-DSCR-GATE",
      kind: "EETC_DSCR_LIQUIDITY",
      sheetName: getRef("dscrX")?.sheet ?? primarySheet,
      category: "Lease Economics, DSCR & Liquidity Facility",
      title: `DSCR Cash-Trap / Early Amortization Gate (>= ${minDscrX.toFixed(2)}x, non-overridable FAIL < 1.10x)`,
      expectedValue: minDscrX,
      actualValue: effDscr,
      variance: effDscr - minDscrX,
      unit: "MULTIPLE",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: DSCR (${effDscr.toFixed(2)}x) clears >= ${minDscrX.toFixed(2)}x cash-trap trigger.`
          : status === "WARNING"
            ? `CASH-TRAP WATCH: DSCR (${effDscr.toFixed(2)}x) is below ${minDscrX.toFixed(2)}x trigger.`
            : `RAPID AMORTIZATION BREACH: DSCR (${effDscr.toFixed(2)}x) breached 1.10x non-overridable floor!`,
      refs: collectRefs("dscrX", "cfads", "annualDebtService"),
    });
  }

  let computedIcr: number | undefined;
  if (cfads !== undefined && annualInterestExpense !== undefined && annualInterestExpense > 0) {
    computedIcr = cfads / annualInterestExpense;
    if (icrX !== undefined) {
      const diff = icrX - computedIcr;
      addCheck({
        id: "EETC-ICR-PROOF",
        kind: "EETC_DSCR_LIQUIDITY",
        sheetName: getRef("icrX")?.sheet ?? primarySheet,
        category: "Lease Economics, DSCR & Liquidity Facility",
        title: "Interest Coverage Ratio Proof (CFADS / Annual Interest Expense)",
        expectedValue: computedIcr,
        actualValue: icrX,
        variance: diff,
        unit: "MULTIPLE",
        currency,
        status: Math.abs(diff) <= 0.04 ? "PASS" : "FAIL",
        detail: `CFADS / Interest = ${computedIcr.toFixed(2)}x vs Reported ${icrX.toFixed(2)}x.`,
        refs: collectRefs("cfads", "annualInterestExpense", "icrX"),
      });
    }
  }
  const effIcr = computedIcr !== undefined && icrX !== undefined ? Math.min(computedIcr, icrX) : (icrX ?? computedIcr);
  if (effIcr !== undefined) {
    const status: AircraftEetcCheckStatus = effIcr < 1.25 ? "FAIL" : effIcr < 1.50 ? "WARNING" : "PASS";
    addCheck({
      id: "EETC-ICR-GATE",
      kind: "EETC_DSCR_LIQUIDITY",
      sheetName: getRef("icrX")?.sheet ?? primarySheet,
      category: "Lease Economics, DSCR & Liquidity Facility",
      title: "Interest Coverage Floor (>= 1.50x, FAIL < 1.25x)",
      expectedValue: 1.50,
      actualValue: effIcr,
      variance: effIcr - 1.50,
      unit: "MULTIPLE",
      currency,
      status,
      detail: `ICR = ${effIcr.toFixed(2)}x (target >= 1.50x).`,
      refs: collectRefs("icrX", "cfads", "annualInterestExpense"),
    });
  }

  let computedLiqMos: number | undefined;
  if (liquidityFacilitySize !== undefined && annualInterestExpense !== undefined && annualInterestExpense > 0) {
    computedLiqMos = liquidityFacilitySize / (annualInterestExpense / 12);
    if (liquidityCoverageMonths !== undefined) {
      const diff = liquidityCoverageMonths - computedLiqMos;
      addCheck({
        id: "EETC-LIQ-MONTHS-PROOF",
        kind: "EETC_DSCR_LIQUIDITY",
        sheetName: getRef("liquidityCoverageMonths")?.sheet ?? primarySheet,
        category: "Lease Economics, DSCR & Liquidity Facility",
        title: "EETC Liquidity Facility Interest Coverage Proof (Facility / Monthly Interest)",
        expectedValue: computedLiqMos,
        actualValue: liquidityCoverageMonths,
        variance: diff,
        unit: "MONTHS",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Implied Liquidity Coverage = ${computedLiqMos.toFixed(1)} months vs Reported ${liquidityCoverageMonths.toFixed(1)} months.`,
        refs: collectRefs("liquidityFacilitySize", "annualInterestExpense", "liquidityCoverageMonths"),
      });
    }
  }
  const effLiqMos =
    computedLiqMos !== undefined && liquidityCoverageMonths !== undefined
      ? Math.min(computedLiqMos, liquidityCoverageMonths)
      : (liquidityCoverageMonths ?? computedLiqMos);
  if (effLiqMos !== undefined) {
    const status: AircraftEetcCheckStatus = effLiqMos < 12.0 ? "FAIL" : effLiqMos < minLiquidityMonths ? "WARNING" : "PASS";
    addCheck({
      id: "EETC-LIQ-FACILITY-GATE",
      kind: "EETC_DSCR_LIQUIDITY",
      sheetName: getRef("liquidityCoverageMonths")?.sheet ?? getRef("liquidityFacilitySize")?.sheet ?? primarySheet,
      category: "Lease Economics, DSCR & Liquidity Facility",
      title: `18-Month EETC Liquidity Facility Standard (>= ${minLiquidityMonths.toFixed(0)}m, non-overridable FAIL < 12m)`,
      expectedValue: minLiquidityMonths,
      actualValue: effLiqMos,
      variance: effLiqMos - minLiquidityMonths,
      unit: "MONTHS",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Liquidity Facility covers ${effLiqMos.toFixed(1)} months of coupon interest (>= ${minLiquidityMonths.toFixed(0)}m rating agency standard).`
          : status === "WARNING"
            ? `WATCH: Liquidity Facility covers ${effLiqMos.toFixed(1)} months (< ${minLiquidityMonths.toFixed(0)}m EETC benchmark).`
            : `CRITICAL LIQUIDITY SHORTFALL: Liquidity Facility covers only ${effLiqMos.toFixed(1)} months (< 12m minimum)!`,
      refs: collectRefs("liquidityFacilitySize", "liquidityCoverageMonths", "annualInterestExpense"),
    });
  }

  // ── 3. MAINTENANCE RESERVES & FLEET QUALITY ──
  if (maintenanceReserveBalance !== undefined && securityDeposits !== undefined && totalCashReserves !== undefined) {
    const expRes = maintenanceReserveBalance + securityDeposits;
    const diff = totalCashReserves - expRes;
    const resTol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(expRes) * 0.005);
    addCheck({
      id: "EETC-RESERVES-BRIDGE",
      kind: "EETC_MAINT_FLEET",
      sheetName: getRef("totalCashReserves")?.sheet ?? primarySheet,
      category: "Maintenance Reserves & Fleet Quality",
      title: "Cash Collateral Reserves Bridge (Maintenance Reserves + Security Deposits)",
      expectedValue: expRes,
      actualValue: totalCashReserves,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= resTol ? "PASS" : "FAIL",
      detail: `Maint Reserves + Security Deposits = ${formatEetcMoney(expRes, currency)} vs Reported ${formatEetcMoney(totalCashReserves, currency)}.`,
      refs: collectRefs("maintenanceReserveBalance", "securityDeposits", "totalCashReserves"),
    });
  }

  let computedMaintCov: number | undefined;
  if (maintenanceReserveBalance !== undefined && estimatedMaintenanceLiability !== undefined && estimatedMaintenanceLiability > 0) {
    computedMaintCov = (maintenanceReserveBalance / estimatedMaintenanceLiability) * 100;
    if (maintReserveCoveragePct !== undefined) {
      const diff = maintReserveCoveragePct - computedMaintCov;
      addCheck({
        id: "EETC-MAINT-COV-PROOF",
        kind: "EETC_MAINT_FLEET",
        sheetName: getRef("maintReserveCoveragePct")?.sheet ?? primarySheet,
        category: "Maintenance Reserves & Fleet Quality",
        title: "Maintenance Reserve Coverage Proof (Maint Reserves / Est. Maint Liability)",
        expectedValue: computedMaintCov,
        actualValue: maintReserveCoveragePct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
        detail: `Maint Reserve Coverage = ${computedMaintCov.toFixed(2)}% vs Reported ${maintReserveCoveragePct.toFixed(2)}%.`,
        refs: collectRefs("maintenanceReserveBalance", "estimatedMaintenanceLiability", "maintReserveCoveragePct"),
      });
    }
  }
  const effMaintCov =
    computedMaintCov !== undefined && maintReserveCoveragePct !== undefined
      ? Math.min(computedMaintCov, maintReserveCoveragePct)
      : (maintReserveCoveragePct ?? computedMaintCov);
  if (effMaintCov !== undefined) {
    const status: AircraftEetcCheckStatus = effMaintCov < 50.0 ? "FAIL" : effMaintCov < 75.0 ? "WARNING" : "PASS";
    addCheck({
      id: "EETC-MAINT-COV-GATE",
      kind: "EETC_MAINT_FLEET",
      sheetName: getRef("maintReserveCoveragePct")?.sheet ?? primarySheet,
      category: "Maintenance Reserves & Fleet Quality",
      title: "Maintenance Reserve Adequacy Gate (>= 75.0%, FAIL < 50.0%)",
      expectedValue: 75.0,
      actualValue: effMaintCov,
      variance: effMaintCov - 75.0,
      unit: "PCT",
      currency,
      status,
      detail: `Maintenance Reserve Coverage = ${effMaintCov.toFixed(2)}% (target >= 75.0%).`,
      refs: collectRefs("maintReserveCoveragePct", "maintenanceReserveBalance", "estimatedMaintenanceLiability"),
    });
  }

  if (waltYears !== undefined) {
    const status: AircraftEetcCheckStatus = waltYears < 2.0 ? "FAIL" : waltYears < 4.0 ? "WARNING" : "PASS";
    addCheck({
      id: "EETC-WALT-GATE",
      kind: "EETC_MAINT_FLEET",
      sheetName: getRef("waltYears")?.sheet ?? primarySheet,
      category: "Maintenance Reserves & Fleet Quality",
      title: "Weighted Average Lease Term (WALT >= 4.0 yrs, FAIL < 2.0 yrs)",
      expectedValue: 4.0,
      actualValue: waltYears,
      variance: waltYears - 4.0,
      unit: "YEARS",
      currency,
      status,
      detail: `Portfolio WALT = ${waltYears.toFixed(2)} yrs (re-leasing risk gate >= 4.0 yrs).`,
      refs: collectRefs("waltYears"),
    });
  }

  if (fleetAgeYears !== undefined) {
    const status: AircraftEetcCheckStatus = fleetAgeYears > 15.0 || fleetAgeYears < 0 ? "FAIL" : fleetAgeYears > maxFleetAgeYears ? "WARNING" : "PASS";
    addCheck({
      id: "EETC-FLEET-AGE-GATE",
      kind: "EETC_MAINT_FLEET",
      sheetName: getRef("fleetAgeYears")?.sheet ?? primarySheet,
      category: "Maintenance Reserves & Fleet Quality",
      title: `Weighted Average Fleet Age (<= ${maxFleetAgeYears.toFixed(1)} yrs, non-overridable FAIL > 15.0 yrs)`,
      expectedValue: maxFleetAgeYears,
      actualValue: fleetAgeYears,
      variance: fleetAgeYears - maxFleetAgeYears,
      unit: "YEARS",
      currency,
      status,
      detail: `Weighted Average Fleet Age = ${fleetAgeYears.toFixed(2)} yrs (threshold <= ${maxFleetAgeYears.toFixed(1)} yrs).`,
      refs: collectRefs("fleetAgeYears"),
    });
  }

  if (fleetUtilizationPct !== undefined) {
    const status: AircraftEetcCheckStatus = fleetUtilizationPct < 85.0 || fleetUtilizationPct > 100.0 ? "FAIL" : fleetUtilizationPct < 95.0 ? "WARNING" : "PASS";
    addCheck({
      id: "EETC-UTIL-GATE",
      kind: "EETC_MAINT_FLEET",
      sheetName: getRef("fleetUtilizationPct")?.sheet ?? primarySheet,
      category: "Maintenance Reserves & Fleet Quality",
      title: "Fleet Physical Utilization Gate (>= 95.0%, FAIL < 85.0%)",
      expectedValue: 95.0,
      actualValue: fleetUtilizationPct,
      variance: fleetUtilizationPct - 95.0,
      unit: "PCT",
      currency,
      status,
      detail: `Fleet Physical Utilization = ${fleetUtilizationPct.toFixed(2)}% (target >= 95.0%).`,
      refs: collectRefs("fleetUtilizationPct"),
    });
  }

  // ── 4. COLLATERAL FLEET SCHEDULE & LESSEE CONCENTRATION ──
  let bookTotalAppraisedValue: number | undefined;
  let bookTotalMonthlyRent: number | undefined;
  let maxLesseeConcPct: number | undefined;

  const normalizeLesseeKey = (s: string) =>
    normalizeLabel(s)
      .toLowerCase()
      .replace(/[.,]+/g, " ")
      .replace(/\s+/g, " ")
      .trim();

  if (assets.length > 0) {
    const byTable = new Map<number, AircraftEetcAssetRow[]>();
    for (const a of assets) {
      const list = byTable.get(a.tableIdx) ?? [];
      list.push(a);
      byTable.set(a.tableIdx, list);
    }

    // RT149-09: Sum across all distinct fleet tables (e.g. Narrowbody + Widebody schedules) so multi-table pools tie out cleanly!
    const sumAllVal = assets.reduce((s, a) => s + (a.appraisedValue ?? 0), 0);
    const sumAllRent = assets.reduce((s, a) => s + (a.monthlyRent ?? 0), 0);
    if (assets.some((a) => a.appraisedValue !== undefined)) bookTotalAppraisedValue = sumAllVal;
    if (assets.some((a) => a.monthlyRent !== undefined)) bookTotalMonthlyRent = sumAllRent;

    // RT149-09: Pool-wide MSN deduplication across ALL fleet tables!
    const poolSeenMsns = new Set<string>();
    const poolDupMsns: string[] = [];

    for (const [tIdx, rows] of byTable.entries()) {
      const idSfx = tIdx === 0 ? "" : `-T${tIdx + 1}`;
      const lesseeTotals = new Map<string, { display: string; val: number; ref?: AircraftEetcCellRef }>();
      let tableValSum = 0;

      for (const row of rows) {
        const sh = row.refs.appraisedValue?.sheet ?? row.refs.monthlyRent?.sheet ?? primarySheet;
        if (row.serialMsn) {
          const k = row.serialMsn.toLowerCase();
          if (poolSeenMsns.has(k)) poolDupMsns.push(row.serialMsn);
          poolSeenMsns.add(k);
        }
        if (row.appraisedValue !== undefined && row.appraisedValue < 0) {
          addCheck({
            id: `EETC-ASSET-NEG-VAL-${row.row}${idSfx}`,
            kind: "EETC_FLEET_SCHEDULE",
            sheetName: sh,
            category: "Collateral Fleet Schedule",
            title: `Asset Appraised Value Cannot Be Negative (${row.assetLabel})`,
            expectedValue: 0,
            actualValue: row.appraisedValue,
            variance: row.appraisedValue,
            unit: "MONEY",
            currency,
            status: "FAIL",
            detail: `${row.assetLabel} has negative Appraised Value (${formatEetcMoney(row.appraisedValue, currency)}).`,
            refs: row.refs.appraisedValue ? [row.refs.appraisedValue] : [],
          });
        }
        if (row.monthlyRent !== undefined && row.monthlyRent < 0) {
          addCheck({
            id: `EETC-ASSET-NEG-RENT-${row.row}${idSfx}`,
            kind: "EETC_FLEET_SCHEDULE",
            sheetName: sh,
            category: "Collateral Fleet Schedule",
            title: `Asset Monthly Rent Cannot Be Negative (${row.assetLabel})`,
            expectedValue: 0,
            actualValue: row.monthlyRent,
            variance: row.monthlyRent,
            unit: "MONEY",
            currency,
            status: "FAIL",
            detail: `${row.assetLabel} has negative Monthly Rent (${formatEetcMoney(row.monthlyRent, currency)}).`,
            refs: row.refs.monthlyRent ? [row.refs.monthlyRent] : [],
          });
        }
        // RT149-07: Non-negativity on per-asset ageYears, remainingLeaseYears, and lrfPct!
        if (row.ageYears !== undefined && row.ageYears < 0) {
          addCheck({
            id: `EETC-ASSET-NEG-AGE-${row.row}${idSfx}`,
            kind: "EETC_FLEET_SCHEDULE",
            sheetName: sh,
            category: "Collateral Fleet Schedule",
            title: `Asset Age Cannot Be Negative (${row.assetLabel})`,
            expectedValue: 0,
            actualValue: row.ageYears,
            variance: row.ageYears,
            unit: "YEARS",
            currency,
            status: "FAIL",
            detail: `${row.assetLabel} has negative Age (${row.ageYears.toFixed(2)} yrs).`,
            refs: row.refs.ageYears ? [row.refs.ageYears] : [],
          });
        }
        if (row.remainingLeaseYears !== undefined && row.remainingLeaseYears < 0) {
          addCheck({
            id: `EETC-ASSET-NEG-TERM-${row.row}${idSfx}`,
            kind: "EETC_FLEET_SCHEDULE",
            sheetName: sh,
            category: "Collateral Fleet Schedule",
            title: `Asset Remaining Lease Term Cannot Be Negative (${row.assetLabel})`,
            expectedValue: 0,
            actualValue: row.remainingLeaseYears,
            variance: row.remainingLeaseYears,
            unit: "YEARS",
            currency,
            status: "FAIL",
            detail: `${row.assetLabel} has negative Remaining Lease Term (${row.remainingLeaseYears.toFixed(2)} yrs).`,
            refs: row.refs.remainingLeaseYears ? [row.refs.remainingLeaseYears] : [],
          });
        }
        if (row.lrfPct !== undefined && row.lrfPct < 0) {
          addCheck({
            id: `EETC-ASSET-NEG-LRF-${row.row}${idSfx}`,
            kind: "EETC_FLEET_SCHEDULE",
            sheetName: sh,
            category: "Collateral Fleet Schedule",
            title: `Asset LRF (%) Cannot Be Negative (${row.assetLabel})`,
            expectedValue: 0,
            actualValue: row.lrfPct,
            variance: row.lrfPct,
            unit: "PCT",
            currency,
            status: "FAIL",
            detail: `${row.assetLabel} has negative LRF (${row.lrfPct.toFixed(3)}%).`,
            refs: row.refs.lrfPct ? [row.refs.lrfPct] : [],
          });
        }
        if (row.appraisedValue !== undefined && row.appraisedValue > 0 && row.monthlyRent !== undefined && row.lrfPct !== undefined) {
          const expRowLrf = (row.monthlyRent / row.appraisedValue) * 100;
          const diff = row.lrfPct - expRowLrf;
          if (Math.abs(diff) > 0.05) {
            addCheck({
              id: `EETC-ASSET-LRF-${row.row}${idSfx}`,
              kind: "EETC_FLEET_SCHEDULE",
              sheetName: sh,
              category: "Collateral Fleet Schedule",
              title: `Asset LRF Proof (${row.assetLabel})`,
              expectedValue: expRowLrf,
              actualValue: row.lrfPct,
              variance: diff,
              unit: "PCT",
              currency,
              status: "FAIL",
              detail: `${row.assetLabel} Monthly Rent / Appraised Value = ${expRowLrf.toFixed(3)}% vs Reported ${row.lrfPct.toFixed(3)}%.`,
              refs: [row.refs.monthlyRent, row.refs.appraisedValue, row.refs.lrfPct].filter((x): x is AircraftEetcCellRef => Boolean(x)),
            });
          }
        }
        if (row.appraisedValue !== undefined && row.appraisedValue > 0) {
          tableValSum += row.appraisedValue;
          if (row.lessee) {
            const lk = normalizeLesseeKey(row.lessee);
            const cur = lesseeTotals.get(lk) ?? { display: row.lessee, val: 0, ref: row.refs.appraisedValue };
            cur.val += row.appraisedValue;
            lesseeTotals.set(lk, cur);
          }
        }
      }

      if (tableValSum > 0 && lesseeTotals.size > 0) {
        let topLessee = "";
        let topPct = 0;
        let topRef: AircraftEetcCellRef | undefined;
        for (const info of lesseeTotals.values()) {
          const pct = (info.val / tableValSum) * 100;
          if (pct > topPct) {
            topPct = pct;
            topLessee = info.display;
            topRef = info.ref;
          }
        }
        if (maxLesseeConcPct === undefined || topPct > maxLesseeConcPct) maxLesseeConcPct = topPct;
        const status: AircraftEetcCheckStatus = topPct > 35.0 ? "FAIL" : topPct > maxLesseeConcCapPct ? "WARNING" : "PASS";
        addCheck({
          id: tIdx === 0 ? "EETC-LESSEE-CONC-GATE" : `EETC-LESSEE-CONC-GATE-T${tIdx + 1}`,
          kind: "EETC_FLEET_SCHEDULE",
          sheetName: topRef?.sheet ?? primarySheet,
          category: "Collateral Fleet Schedule",
          title: `Single-Lessee Concentration Gate (<= ${maxLesseeConcCapPct.toFixed(1)}%, non-overridable FAIL > 35.0%)`,
          expectedValue: maxLesseeConcCapPct,
          actualValue: topPct,
          variance: topPct - maxLesseeConcCapPct,
          unit: "PCT",
          currency,
          status,
          detail: `Top lessee ${topLessee} represents ${topPct.toFixed(2)}% of appraised fleet collateral.`,
          refs: topRef ? [topRef] : [],
        });
      }
    }

    if (poolDupMsns.length > 0) {
      addCheck({
        id: "EETC-DUP-MSN",
        kind: "EETC_FLEET_SCHEDULE",
        sheetName: assets[0]?.refs.appraisedValue?.sheet ?? primarySheet,
        category: "Collateral Fleet Schedule",
        title: "Duplicate Aircraft MSN / Railcar Serial Numbers Detected",
        expectedValue: 0,
        actualValue: poolDupMsns.length,
        variance: poolDupMsns.length,
        unit: "COUNT",
        currency,
        status: "FAIL",
        detail: `Duplicate collateral serial/MSN IDs detected across fleet pool: ${poolDupMsns.join(", ")}.`,
        refs: [],
      });
    }

    // RT149-09: Reconcile value-weighted Fleet Age & WALT from asset rows against headline summary metrics!
    let waltNum = 0;
    let waltDen = 0;
    let ageNum = 0;
    let ageDen = 0;
    for (const a of assets) {
      if (a.appraisedValue !== undefined && a.appraisedValue > 0) {
        if (a.remainingLeaseYears !== undefined && a.remainingLeaseYears >= 0) {
          waltNum += a.appraisedValue * a.remainingLeaseYears;
          waltDen += a.appraisedValue;
        }
        if (a.ageYears !== undefined && a.ageYears >= 0) {
          ageNum += a.appraisedValue * a.ageYears;
          ageDen += a.appraisedValue;
        }
      }
    }
    if (waltDen > 0 && waltYears !== undefined) {
      const impWalt = waltNum / waltDen;
      const diff = waltYears - impWalt;
      addCheck({
        id: "EETC-FLEET-WALT-RECON",
        kind: "EETC_FLEET_SCHEDULE",
        sheetName: getRef("waltYears")?.sheet ?? primarySheet,
        category: "Collateral Fleet Schedule",
        title: "Fleet Schedule Value-Weighted WALT Reconciles to Headline WALT",
        expectedValue: impWalt,
        actualValue: waltYears,
        variance: diff,
        unit: "YEARS",
        currency,
        status: Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
        detail: `Value-weighted Fleet WALT = ${impWalt.toFixed(2)} yrs vs Reported Headline WALT ${waltYears.toFixed(2)} yrs.`,
        refs: collectRefs("waltYears"),
      });
    }
    if (ageDen > 0 && fleetAgeYears !== undefined) {
      const impAge = ageNum / ageDen;
      const diff = fleetAgeYears - impAge;
      addCheck({
        id: "EETC-FLEET-AGE-RECON",
        kind: "EETC_FLEET_SCHEDULE",
        sheetName: getRef("fleetAgeYears")?.sheet ?? primarySheet,
        category: "Collateral Fleet Schedule",
        title: "Fleet Schedule Value-Weighted Age Reconciles to Headline Fleet Age",
        expectedValue: impAge,
        actualValue: fleetAgeYears,
        variance: diff,
        unit: "YEARS",
        currency,
        status: Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
        detail: `Value-weighted Fleet Age = ${impAge.toFixed(2)} yrs vs Reported Headline Fleet Age ${fleetAgeYears.toFixed(2)} yrs.`,
        refs: collectRefs("fleetAgeYears"),
      });
    }

    for (const ft of fleetFootings) {
      const slice = assets.slice(ft.start, ft.end);
      const sfx = ft.tableIdx === 0 ? "" : `-T${ft.tableIdx + 1}`;
      if (ft.appraisedValue) {
        const sumV = slice.reduce((s, a) => s + (a.appraisedValue ?? 0), 0);
        const diff = ft.appraisedValue.value - sumV;
        addCheck({
          id: `EETC-FLEET-FOOT-VAL${sfx}`,
          kind: "EETC_FLEET_SCHEDULE",
          sheetName: ft.sheet,
          category: "Collateral Fleet Schedule",
          title: "Fleet Schedule Appraised Value Footing Proof",
          expectedValue: sumV,
          actualValue: ft.appraisedValue.value,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= moneyTol ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} assets = ${formatEetcMoney(sumV, currency)} vs Total Row ${formatEetcMoney(ft.appraisedValue.value, currency)}.`,
          refs: [ft.appraisedValue.ref],
        });
      }
      if (ft.monthlyRent) {
        const sumR = slice.reduce((s, a) => s + (a.monthlyRent ?? 0), 0);
        const diff = ft.monthlyRent.value - sumR;
        const rTol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(sumR) * 0.005);
        addCheck({
          id: `EETC-FLEET-FOOT-RENT${sfx}`,
          kind: "EETC_FLEET_SCHEDULE",
          sheetName: ft.sheet,
          category: "Collateral Fleet Schedule",
          title: "Fleet Schedule Monthly Rent Footing Proof",
          expectedValue: sumR,
          actualValue: ft.monthlyRent.value,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= rTol ? "PASS" : "FAIL",
          detail: `Sum of Monthly Rent = ${formatEetcMoney(sumR, currency)} vs Total Row ${formatEetcMoney(ft.monthlyRent.value, currency)}.`,
          refs: [ft.monthlyRent.ref],
        });
      }
    }

    if (bookTotalAppraisedValue !== undefined && appraisedFleetValue !== undefined) {
      const diff = bookTotalAppraisedValue - appraisedFleetValue;
      addCheck({
        id: "EETC-FLEET-TO-HEADLINE-VAL",
        kind: "EETC_FLEET_SCHEDULE",
        sheetName: getRef("appraisedFleetValue")?.sheet ?? primarySheet,
        category: "Collateral Fleet Schedule",
        title: "Fleet Schedule Appraised Value Reconciles to Headline Appraised Fleet Value",
        expectedValue: appraisedFleetValue,
        actualValue: bookTotalAppraisedValue,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= moneyTol ? "PASS" : "FAIL",
        detail: `Schedule Sum = ${formatEetcMoney(bookTotalAppraisedValue, currency)} vs Headline Appraised Fleet Value ${formatEetcMoney(appraisedFleetValue, currency)}.`,
        refs: collectRefs("appraisedFleetValue"),
      });
    }

    if (bookTotalMonthlyRent !== undefined && monthlyLeaseRevenue !== undefined) {
      const diff = bookTotalMonthlyRent - monthlyLeaseRevenue;
      const rTol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(monthlyLeaseRevenue) * 0.005);
      addCheck({
        id: "EETC-FLEET-TO-HEADLINE-RENT",
        kind: "EETC_FLEET_SCHEDULE",
        sheetName: getRef("monthlyLeaseRevenue")?.sheet ?? primarySheet,
        category: "Collateral Fleet Schedule",
        title: "Fleet Schedule Monthly Rent Reconciles to Headline Monthly Lease Revenue",
        expectedValue: monthlyLeaseRevenue,
        actualValue: bookTotalMonthlyRent,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= rTol ? "PASS" : "FAIL",
        detail: `Schedule Monthly Rent Sum = ${formatEetcMoney(bookTotalMonthlyRent, currency)} vs Headline Monthly Lease Revenue ${formatEetcMoney(monthlyLeaseRevenue, currency)}.`,
        refs: collectRefs("monthlyLeaseRevenue"),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const totalChecks = checks.length;

  // RT149-05: ALL non-overridable FAIL gates, asset sign/LRF breaks & reconciliations cap eetcScore <= 55!
  const hasCritical = checks.some(
    (c) =>
      c.status === "FAIL" &&
      (c.kind === "EETC_EVAL_ERROR" ||
        c.id.endsWith("-PROOF") ||
        c.id.endsWith("-BRIDGE") ||
        c.id.endsWith("-ROLLUP") ||
        c.id.endsWith("-NONPOS") ||
        c.id.endsWith("-NEG") ||
        c.id.endsWith("-RECON") ||
        c.id.startsWith("EETC-ASSET-NEG-") ||
        c.id.startsWith("EETC-ASSET-LRF-") ||
        c.id.startsWith("EETC-FLEET-FOOT-") ||
        c.id.startsWith("EETC-FLEET-TO-HEADLINE-") ||
        c.id.startsWith("EETC-LESSEE-CONC-GATE") ||
        c.id.startsWith("EETC-DUP-MSN") ||
        c.id === "EETC-SENIOR-LTV-GATE" ||
        c.id === "EETC-CLASSB-LTV-GATE" ||
        c.id === "EETC-TOTAL-LTV-GATE" ||
        c.id === "EETC-LRF-GATE" ||
        c.id === "EETC-DSCR-GATE" ||
        c.id === "EETC-ICR-GATE" ||
        c.id === "EETC-LIQ-FACILITY-GATE" ||
        c.id === "EETC-MAINT-COV-GATE" ||
        c.id === "EETC-WALT-GATE" ||
        c.id === "EETC-FLEET-AGE-GATE" ||
        c.id === "EETC-UTIL-GATE"),
  );

  let eetcScore = totalChecks === 0 ? 0 : Math.round(((passCount + warningCount * 0.6) / totalChecks) * 100);
  if (hasCritical && eetcScore > 55) eetcScore = 55;
  eetcScore = Math.max(0, Math.min(100, eetcScore));

  const eetcGrade: AircraftEetcMetrics["eetcGrade"] =
    eetcScore >= 95 ? "A+" : eetcScore >= 85 ? "A" : eetcScore >= 75 ? "B" : eetcScore >= 65 ? "C" : eetcScore >= 50 ? "D" : "F";
  const overallStatus: AircraftEetcAuditReport["overallStatus"] =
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
      halfLifeBaseValue,
      maintenanceAdjustment,
      appraisedFleetValue,
      classAADebt,
      classADebt,
      classBDebt,
      classCDebt,
      totalDebt,
      classAALtvPct: classAALtvPct ?? computedClassAALtv,
      classALtvPct: classALtvPct ?? computedClassALtv,
      classBLtvPct: classBLtvPct ?? computedClassBLtv,
      totalLtvPct: totalLtvPct ?? computedTotalLtv,
      equityCushion,
      equityCushionPct,
      monthlyLeaseRevenue,
      annualLeaseRevenue,
      leaseRateFactorPct: leaseRateFactorPct ?? computedLrf,
      operatingExpenses,
      cfads,
      annualInterestExpense,
      scheduledPrincipalAmort,
      annualDebtService,
      dscrX: dscrX ?? computedDscr,
      icrX: icrX ?? computedIcr,
      liquidityFacilitySize,
      liquidityCoverageMonths: liquidityCoverageMonths ?? computedLiqMos,
      maintenanceReserveBalance,
      securityDeposits,
      totalCashReserves,
      estimatedMaintenanceLiability,
      maintReserveCoveragePct: maintReserveCoveragePct ?? computedMaintCov,
      waltYears,
      fleetAgeYears,
      fleetUtilizationPct,
      assetCount: overallStatus === "INCOMPLETE" ? 0 : assets.length,
      bookTotalAppraisedValue,
      bookTotalMonthlyRent,
      maxLesseeConcPct,
      eetcScore,
      eetcGrade,
    },
    checks,
    assets: overallStatus === "INCOMPLETE" ? [] : assets,
    warnings,
  };
}

function escMdInline(s: string): string {
  return s
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
    .replace(/[\u202A-\u202E\u2066-\u2069]/g, "")
    .replace(/[\r\n]+/g, " ")
    .replace(/[\\|`[\]()<>]/g, (ch) => `\\${ch}`);
}

export function renderAircraftEetcMarkdown(
  report: AircraftEetcAuditReport,
  engagement?: { clientName?: string; engagementPeriod?: string; periodLabel?: string },
): string {
  const m = report.metrics;
  const fp = (v?: number, d = 2) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(d)}%` : "—");
  const fx = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");
  const fy = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)} yrs` : "—");
  const fm = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)} mo` : "—");
  const periodStr = engagement?.engagementPeriod ?? engagement?.periodLabel;
  const lines: string[] = [
    `# Crossfoot Institutional Aircraft, Railcar & Equipment Leasing ABS / EETC Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${report.version} (Enterprise Super-Engine #37 · 1,720 Canonical Functions!)`,
    `- **Source:** \`${escMdInline(report.sourceName)}\` (${report.sourceKind.toUpperCase()})`,
  ];
  if (engagement?.clientName) lines.push(`- **Trust / Issuer:** ${escMdInline(engagement.clientName)}`);
  if (periodStr) lines.push(`- **Period:** ${escMdInline(periodStr)}`);
  lines.push(
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.eetcScore}/100 (${m.eetcGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive EETC / ABS LTV Cascade, DSCR & Liquidity Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| Half-Life Base / Maint Adj / Appraised Fleet Value | ${formatEetcMoney(m.halfLifeBaseValue, m.currency)} / ${formatEetcMoney(m.maintenanceAdjustment, m.currency)} / ${formatEetcMoney(m.appraisedFleetValue, m.currency)} |`,
    `| Class A / Class B / Class C / Total Debt | ${formatEetcMoney(m.classADebt, m.currency)} / ${formatEetcMoney(m.classBDebt, m.currency)} / ${formatEetcMoney(m.classCDebt, m.currency)} / ${formatEetcMoney(m.totalDebt, m.currency)} |`,
    `| Class A Senior LTV / Class B Cum LTV / Total LTV | ${fp(m.classALtvPct)} / ${fp(m.classBLtvPct)} / ${fp(m.totalLtvPct)} |`,
    `| Monthly Rent / Annual Rent / Portfolio LRF | ${formatEetcMoney(m.monthlyLeaseRevenue, m.currency)} / ${formatEetcMoney(m.annualLeaseRevenue, m.currency)} / ${fp(m.leaseRateFactorPct, 3)} |`,
    `| CFADS / Debt Service / DSCR / ICR | ${formatEetcMoney(m.cfads, m.currency)} / ${formatEetcMoney(m.annualDebtService, m.currency)} / ${fx(m.dscrX)} / ${fx(m.icrX)} |`,
    `| Liquidity Facility / Coverage Months | ${formatEetcMoney(m.liquidityFacilitySize, m.currency)} / ${fm(m.liquidityCoverageMonths)} |`,
    `| Maint Reserves / Security Deposits / Maint Coverage | ${formatEetcMoney(m.maintenanceReserveBalance, m.currency)} / ${formatEetcMoney(m.securityDeposits, m.currency)} / ${fp(m.maintReserveCoveragePct)} |`,
    `| WALT / Fleet Age / Utilization / Top Lessee | ${fy(m.waltYears)} / ${fy(m.fleetAgeYears)} / ${fp(m.fleetUtilizationPct)} / ${fp(m.maxLesseeConcPct)} |`,
    "",
  );
  if (report.assets.length > 0) {
    lines.push(
      "## Collateral Fleet & Lessee Schedule",
      "",
      "| Asset | MSN / Serial | Lessee | Age (Yrs) | Rem Term | Appraised Value | Monthly Rent | LRF (%) |",
      "|---|---|---|---:|---:|---:|---:|---:|",
    );
    for (const a of report.assets) {
      lines.push(
        `| ${escMdInline(a.assetLabel)} | ${escMdInline(a.serialMsn ?? "—")} | ${escMdInline(a.lessee ?? "—")} | ${a.ageYears !== undefined ? a.ageYears.toFixed(1) : "—"} | ${a.remainingLeaseYears !== undefined ? a.remainingLeaseYears.toFixed(1) : "—"} | ${formatEetcMoney(a.appraisedValue, m.currency)} | ${formatEetcMoney(a.monthlyRent, m.currency)} | ${fp(a.lrfPct, 3)} |`,
      );
    }
    lines.push("");
  }
  lines.push(
    "## Deterministic EETC / ABS Proofs",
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
