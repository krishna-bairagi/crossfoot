/**
 * Crossfoot v15.8.0 — Enterprise Platform Super-Engine #36 (1,710 CANONICAL FUNCTIONS!!):
 * Institutional Trade Finance, Supply-Chain Factoring, Letters of Credit (LC),
 * Borrowing-Base Receivables Dilution & Forfaiting Engine
 *
 * Deterministic, zero-upload verification of Corporate & Bank Trade Finance Programs:
 *  1. Receivables Eligibility, Dilution Reserve & Factoring Borrowing-Base Proofs:
 *     Eligible Receivables = Gross Trade Receivables − Ineligible Receivables;
 *     Dilution Rate (%) = Dilution / Gross Billed Sales × 100 (Watch > maxDilutionPct [5.0%], FAIL > 10.0%);
 *     Net Borrowing Base = Eligible Receivables × Net Advance Rate (%) − Reserves;
 *     Funded Advances <= Net Borrowing Base (FAIL on Overadvance!) & Facility Utilization (%)
 *  2. Letters of Credit (LC) & Trade Guarantee Exposure Proofs:
 *     Total LC Outstandings = Sight LCs + Usance/Deferred LCs + Standby LCs (SBLC);
 *     LC Sublimit Utilization (%) = Total LCs / LC Sublimit × 100 (FAIL > 100%);
 *     Combined Trade Utilization = Funded Advances + Total LCs <= Committed Facility Limit
 *  3. Forfaiting, Supply-Chain Finance (SCF / Reverse Factoring) & Discount Yield Proofs:
 *     Forfaiting Net Proceeds = Bill Face Value − Discount Charge − Fees
 *       (and Discount Charge = Face Value × Discount Rate % × Tenor / 360 or 365);
 *     Effective Discount Yield (%) = (Discount Charge + Fees) / Net Proceeds × (360|365 / Tenor) × 100;
 *     SCF Payables Tenor Gate (Watch > maxScfTenorDays [120d], FAIL > 180d — rating agency debt-reclass trigger);
 *     SCF % of Total AP (Watch > maxScfApPct [30%], FAIL > 60%)
 *  4. Obligor / Buyer Concentration & Trade Credit Insurance Schedule:
 *     Per-obligor non-negativity, duplicate guard (sheet#tableIdx), subtotal skip, per-table footings,
 *     single-obligor concentration cap (Watch > maxSingleObligorPct [15%], FAIL > 30%),
 *     Credit Insurance (Euler Hermes / Atradius / Coface) uninsured-excess check & headline reconciliation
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

export interface TradeFinCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type TradeFinCheckKind =
  | "TF_EVAL_ERROR"
  | "TF_ELIGIBILITY_DILUTION"
  | "TF_LC_EXPOSURE"
  | "TF_FORFAITING_YIELD"
  | "TF_OBLIGOR_BOOK";

export interface TradeFinAuditCheck {
  id: string;
  kind: TradeFinCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "DAYS" | "X";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: TradeFinCellRef[];
}

export interface TradeFinObligorRow {
  obligorName: string;
  row: number;
  tableIdx?: number;
  country?: string;
  grossReceivables?: number;
  eligibleReceivables?: number;
  creditInsuranceLimit?: number;
  concentrationPct?: number;
  daysPastDue?: number;
  refs?: Partial<Record<"grossReceivables" | "eligibleReceivables" | "creditInsuranceLimit" | "concentrationPct" | "daysPastDue", TradeFinCellRef>>;
}

export interface TradeFinanceMetrics {
  currency: string;
  // Receivables & Factoring Borrowing Base
  grossReceivables?: number;
  ineligibleReceivables?: number;
  eligibleReceivables?: number;
  grossBilledSales?: number;
  dilutionAmount?: number;
  dilutionRatePct?: number;
  baseAdvanceRatePct?: number;
  dilutionReservePct?: number;
  netAdvanceRatePct?: number;
  reservesHoldbacks?: number;
  netBorrowingBase?: number;
  fundedAdvances?: number;
  committedFacilityLimit?: number;
  facilityUtilizationPct?: number;
  // Letters of Credit (LC)
  sightLcs?: number;
  usanceLcs?: number;
  standbyLcs?: number;
  totalLcOutstandings?: number;
  lcSublimit?: number;
  lcUtilizationPct?: number;
  lcFeeRatePct?: number;
  annualLcFees?: number;
  // Forfaiting & Supply-Chain Finance (SCF)
  forfaitingFaceValue?: number;
  forfaitingDiscountRatePct?: number;
  forfaitingTenorDays?: number;
  forfaitingDiscountCharge?: number;
  forfaitingFees?: number;
  forfaitingNetProceeds?: number;
  effectiveDiscountYieldPct?: number;
  scfOutstandings?: number;
  totalAccountsPayable?: number;
  scfToApPct?: number;
  scfTenorDays?: number;
  // Obligor Book
  obligorCount: number;
  bookTotalGross?: number;
  bookTotalEligible?: number;
  bookTotalInsuredLimit?: number;
  maxObligorConcentrationPct?: number;
  // Score
  tradeFinScore: number;
  tradeFinGrade: "A+" | "A" | "B+" | "B" | "C" | "D" | "F";
}

export interface TradeFinanceAuditOptions {
  maxDilutionPct?: number; // Default 5.0% (non-overridable FAIL > 10.0%), range [1, 25]
  maxSingleObligorPct?: number; // Default 15.0% (non-overridable FAIL > 30.0%), range [5, 50]
  maxScfTenorDays?: number; // Default 120d (non-overridable FAIL > 180d), range [30, 360]
  maxScfApPct?: number; // Default 30.0% (non-overridable FAIL > 60.0%), range [5, 80]
  currency?: string;
  materiality?: number;
}

export interface TradeFinanceAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "none";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: TradeFinanceMetrics;
  checks: TradeFinAuditCheck[];
  obligors: TradeFinObligorRow[];
  warnings: string[];
}

type FieldKey =
  | "grossReceivables"
  | "ineligibleReceivables"
  | "eligibleReceivables"
  | "grossBilledSales"
  | "dilutionAmount"
  | "dilutionRatePct"
  | "baseAdvanceRatePct"
  | "dilutionReservePct"
  | "netAdvanceRatePct"
  | "reservesHoldbacks"
  | "netBorrowingBase"
  | "fundedAdvances"
  | "committedFacilityLimit"
  | "facilityUtilizationPct"
  | "sightLcs"
  | "usanceLcs"
  | "standbyLcs"
  | "totalLcOutstandings"
  | "lcSublimit"
  | "lcUtilizationPct"
  | "lcFeeRatePct"
  | "annualLcFees"
  | "forfaitingFaceValue"
  | "forfaitingDiscountRatePct"
  | "forfaitingTenorDays"
  | "forfaitingDiscountCharge"
  | "forfaitingFees"
  | "forfaitingNetProceeds"
  | "effectiveDiscountYieldPct"
  | "scfOutstandings"
  | "totalAccountsPayable"
  | "scfToApPct"
  | "scfTenorDays";

interface ExtractedField {
  value: number;
  ref: TradeFinCellRef;
  score: number;
}

const MONETARY_FIELDS = new Set<FieldKey>([
  "grossReceivables",
  "ineligibleReceivables",
  "eligibleReceivables",
  "grossBilledSales",
  "dilutionAmount",
  "reservesHoldbacks",
  "netBorrowingBase",
  "fundedAdvances",
  "committedFacilityLimit",
  "sightLcs",
  "usanceLcs",
  "standbyLcs",
  "totalLcOutstandings",
  "lcSublimit",
  "annualLcFees",
  "forfaitingFaceValue",
  "forfaitingDiscountCharge",
  "forfaitingFees",
  "forfaitingNetProceeds",
  "scfOutstandings",
  "totalAccountsPayable",
]);

const PCT_FIELDS = new Set<FieldKey>([
  "dilutionRatePct",
  "baseAdvanceRatePct",
  "dilutionReservePct",
  "netAdvanceRatePct",
  "facilityUtilizationPct",
  "lcUtilizationPct",
  "lcFeeRatePct",
  "forfaitingDiscountRatePct",
  "effectiveDiscountYieldPct",
  "scfToApPct",
]);

const DAYS_FIELDS = new Set<FieldKey>(["forfaitingTenorDays", "scfTenorDays"]);

const DISTINCTIVE_TF_ANCHORS: FieldKey[] = [
  "dilutionRatePct",
  "dilutionReservePct",
  "netAdvanceRatePct",
  "sightLcs",
  "usanceLcs",
  "standbyLcs",
  "totalLcOutstandings",
  "lcSublimit",
  "lcUtilizationPct",
  "lcFeeRatePct",
  "forfaitingFaceValue",
  "forfaitingDiscountRatePct",
  "forfaitingNetProceeds",
  "effectiveDiscountYieldPct",
  "scfOutstandings",
  "scfToApPct",
  "scfTenorDays",
  "fundedAdvances",
];

const CORE_TF_ANCHORS: FieldKey[] = [
  ...DISTINCTIVE_TF_ANCHORS,
  "dilutionAmount",
  "eligibleReceivables",
  "ineligibleReceivables",
  "netBorrowingBase",
];

const EXPLICIT_TF_SHEET_RE =
  /^(?!.*(?:\babl\b|\bnolv\b|\binventory\b)).*(?:trade[\s_-]*fin(?:ance)?|trade[\s_-]*credit|factoring|forfaiting|supply[\s_-]*chain[\s_-]*fin|reverse[\s_-]*factoring|letters?[\s_-]*of[\s_-]*credit|\blc[\s_-]*(?:summary|book|schedule|facility|register)\b|receivables[\s_-]*(?:dilution|securitization|factoring)|scf[\s_-]*program)/i;

const KNOWN_ISO_CCY_SRC =
  "USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|CNY|HKD|SGD|INR|KRW|SEK|NOK|DKK|BRL|MXN|ZAR|TWD|PLN|AED|SAR";

const MONETARY_ANTI_FOR_PCT = new RegExp(
  `^(?!.*(?:%|\\bpct\\b|\\bpercent|\\brate\\b|\\byield\\b|\\butilization\\b|\\bconcentration\\b)).*(?:\\$|€|£|¥|₹|\\b(?:${KNOWN_ISO_CCY_SRC}|dollars?|amount|charge|proceeds|value)\\b|\\(\\s*(?:\\$|€|£|¥|₹|${KNOWN_ISO_CCY_SRC})?\\s*(?:in\\s+)?(?:mm|mn|bn|m|b|k|millions?|billions?|thousands?)\\s*\\))`,
  "i",
);

const MONETARY_ANTI_FOR_DAYS = new RegExp(
  `(?:\\(%?\\)|%|pct\\b|bps\\b|\\$|€|£|¥|₹|\\b(?:${KNOWN_ISO_CCY_SRC}|mm|mn|bn|amount|value|balance|exposure|limit)\\b)`,
  "i",
);

interface FieldPatternSpec {
  key: FieldKey;
  patterns: RegExp[];
  anti?: RegExp;
}

const FIELD_PATTERNS: FieldPatternSpec[] = [
  // Specific Rates, Ratios & Days FIRST
  {
    key: "dilutionReservePct",
    patterns: [/\bdilution\s+reserve\s*(?:%|rate\b|\(%\))/i, /\breceivables\s+dilution\s+reserve\s*(?:%|rate\b|\(%\))/i],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "dilutionRatePct",
    patterns: [/\b(?:receivables?\s+|factoring\s+|trade\s+)?dilution\s+(?:rate|ratio)\b/i, /\b(?:receivables?\s+|factoring\s+|trade\s+)?dilution\s*\(?%(?!\w)\)?/i],
    anti: new RegExp(`\\b(?:reserve|warrant|share|eps|equity|option|esop|pool|ownership|convertible|sbc|fx|margin|tax|net\\s+dilution|dilution\\s+from)\\b|${MONETARY_ANTI_FOR_PCT.source}`, "i"),
  },
  {
    key: "netAdvanceRatePct",
    patterns: [/\bnet\s+(?:factoring\s+|receivables\s+)?advance\s+rate\b/i, /\beffective\s+advance\s+rate\b/i],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "baseAdvanceRatePct",
    patterns: [/\b(?:contractual\s+|base\s+|gross\s+|headline\s+)?(?:factoring\s+|receivables\s+)?advance\s+rate\b/i],
    anti: new RegExp(`\\b(?:net|effective)\\b|${MONETARY_ANTI_FOR_PCT.source}`, "i"),
  },
  {
    key: "lcUtilizationPct",
    patterns: [/\blc\s+(?:sublimit\s+)?utilization\b/i, /\bletter\s+of\s+credit\s+utilization\b/i],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "lcFeeRatePct",
    patterns: [/\blc\s+(?:issuance|confirmation|commission)?\s*fee\s*(?:rate\b|\(?%(?!\w)\)?)/i, /\bletter\s+of\s+credit\s+fee\s*(?:rate\b|\(?%(?!\w)\)?)/i],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "effectiveDiscountYieldPct",
    patterns: [/\beffective\s+(?:forfaiting\s+|all[\s-]*in\s+|annual(?:ized)?\s+)?(?:discount\s+)?yield\b/i, /\bforfaiting\s+(?:effective\s+|all[\s-]*in\s+|annual(?:ized)?\s+)?yield\b/i],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "forfaitingDiscountRatePct",
    patterns: [/\b(?:forfaiting|bill|draft|trade|factoring|invoice)\s+discount\s+rate\b/i],
    anti: new RegExp(`\\b(?:yield|wacc|pbo|pension|lease|npv|dcf|ibr|hurdle|cap\\s+rate|terminal|valuation|equity|irr|fair\\s+value|impairment|cecl|goodwill|royalty|option|cost\\s+of\\s+capital)\\b|${MONETARY_ANTI_FOR_PCT.source}`, "i"),
  },
  {
    key: "scfToApPct",
    patterns: [/\bscf\s+(?:to|\/|(?:as\s+)?%?\s*of)\s+(?:total\s+)?(?:ap|accounts?\s+payable)\b/i, /\breverse\s+factoring\s+(?:as\s+)?%?\s*of\s+(?:ap|payables?)\b/i],
    anti: MONETARY_ANTI_FOR_PCT,
  },
  {
    key: "facilityUtilizationPct",
    patterns: [/\b(?:trade\s+)?facility\s+utilization\b/i, /\bfactoring\s+utilization\b/i],
    anti: new RegExp(`\\blc\\b|${MONETARY_ANTI_FOR_PCT.source}`, "i"),
  },
  {
    key: "forfaitingTenorDays",
    patterns: [/\b(?:forfaiting|bill|draft|invoice)\s+(?:tenor|maturity)\s*(?:\(days?\)|days?)?\b/i, /\baverage\s+bill\s+tenor\b/i],
    anti: new RegExp(`\\b(?:scf|reverse\\s+factoring)\\b|${MONETARY_ANTI_FOR_DAYS.source}`, "i"),
  },
  {
    key: "scfTenorDays",
    patterns: [/\b(?:scf|supply[\s-]*chain\s+finance|reverse\s+factoring)\s+(?:payables?\s+)?(?:tenor|payment\s+terms?|days?)\b/i],
    anti: MONETARY_ANTI_FOR_DAYS,
  },
  // Specific Monetary Lines
  {
    key: "sightLcs",
    patterns: [/\bsight\s+(?:lcs?|letters?\s+of\s+credit)\b/i, /\bimport\s+sight\s+lcs?\b/i],
    anti: /(?:\(%?\)|%|pct\b|rate\b|fee\b|sub[\s-]*limit|limit\b|cap\b|utilization|headroom|available|collateral|margin|tenor|days?)/i,
  },
  {
    key: "usanceLcs",
    patterns: [/\b(?:usance|deferred[\s-]*payment|time)\s+(?:lcs?|letters?\s+of\s+credit)\b/i],
    anti: /(?:\(%?\)|%|pct\b|rate\b|fee\b|sub[\s-]*limit|limit\b|cap\b|utilization|headroom|available|collateral|margin|tenor|days?)/i,
  },
  {
    key: "standbyLcs",
    patterns: [/\b(?:standby\s+(?:lcs?|letters?\s+of\s+credit)|sblcs?)\b/i, /\btrade\s+guarantees?\s*\/?\s*sblc\b/i],
    anti: /(?:\(%?\)|%|pct\b|rate\b|fee\b|sub[\s-]*limit|limit\b|cap\b|utilization|headroom|available|collateral|margin|tenor|days?)/i,
  },
  {
    key: "lcSublimit",
    patterns: [/\blc\s+(?:sub[\s-]*limit|facility\s+limit|cap)\b/i, /\bletter\s+of\s+credit\s+(?:sub[\s-]*limit|limit)\b/i],
    anti: /(?:\(%?\)|%|pct\b|utilization|rate\b|remaining|available|headroom|unused|undrawn|unutilized)/i,
  },
  {
    key: "annualLcFees",
    patterns: [/\b(?:annual\s+)?lc\s+(?:issuance\s+|confirmation\s+)?(?:fees?|commissions?)\b/i],
    anti: /(?:\(%?\)|%|pct\b|rate\b|bps\b)/i,
  },
  {
    key: "totalLcOutstandings",
    patterns: [/\btotal\s+(?:lc|letters?\s+of\s+credit)\s*(?:outstandings?|exposure|drawn)(?:\s*\([^)]*\))?$/i, /\blc\s+outstandings?(?:\s*\([^)]*\))?$/i, /\btotal\s+letters?\s+of\s+credit(?:\s*\([^)]*\))?$/i],
    anti: /(?:\(%?\)|%|pct\b|sub[\s-]*limit|limit|utilization|fee|rate|count|tenor|days|headroom|remaining|available)/i,
  },
  {
    key: "forfaitingFaceValue",
    patterns: [/\b(?:forfaiting|discounted\s+bills?|trade\s+bills?)\s+face\s+value\b/i, /\bface\s+value\s+of\s+(?:bills?|receivables?\s+forfaited)\b/i],
    anti: /(?:\(%?\)|%|pct\b|rate\b|yield\b)/i,
  },
  {
    key: "forfaitingDiscountCharge",
    patterns: [/\b(?:forfaiting|bill)\s+discount\s+(?:charge|interest|cost)\b/i],
    anti: /(?:\(%?\)|%|pct\b|rate\b|yield\b)/i,
  },
  {
    key: "forfaitingFees",
    patterns: [/\b(?:forfaiting|bill\s+discount(?:ing)?|trade\s+bill)\s+(?:arrangement\s+|commitment\s+|structuring\s+)?fees?\b/i],
    anti: /(?:\(%?\)|%|pct\b|rate\b|bps\b|\blc\b)/i,
  },
  {
    key: "forfaitingNetProceeds",
    patterns: [/\b(?:forfaiting|discount(?:ed)?)\s+net\s+proceeds\b/i, /\bnet\s+forfaiting\s+proceeds\b/i],
    anti: /(?:\(%?\)|%|pct\b|rate\b|yield\b)/i,
  },
  {
    key: "scfOutstandings",
    patterns: [/\b(?:scf|supply[\s-]*chain\s+finance|reverse\s+factoring)\s+(?:program\s+)?(?:outstandings?|payables?|balance)\b/i],
    anti: /(?:\(%?\)|%|pct\b|tenor|days|to\s+ap|of\s+ap)/i,
  },
  {
    key: "totalAccountsPayable",
    patterns: [/\btotal\s+(?:trade\s+)?accounts?\s+payable\b/i, /\btotal\s+trade\s+payables?\b/i],
    anti: /(?:\(%?\)|%|pct\b|tenor|days|scf|reverse\s+factoring)/i,
  },
  {
    key: "ineligibleReceivables",
    patterns: [/\b(?:total\s+)?ineligible\s+(?:trade\s+|factored\s+)?receivables?\b/i, /\bineligible\s+ar\b/i],
    anti: /(?:\(%?\)|%|pct\b|rate\b)/i,
  },
  {
    key: "eligibleReceivables",
    patterns: [/\b(?:total\s+)?eligible\s+(?:trade\s+|factored\s+)?receivables?\b/i, /\beligible\s+ar\b/i],
    anti: /(?:\(%?\)|%|pct\b|rate\b|ineligible)/i,
  },
  {
    key: "grossReceivables",
    patterns: [/\bgross\s+(?:trade\s+|factored\s+)?receivables?\b/i, /\btotal\s+(?:trade\s+|factored\s+)?receivables?\b/i, /\bgross\s+ar\s+ledger\b/i],
    anti: /(?:\(%?\)|%|pct\b|rate\b|eligible|ineligible)/i,
  },
  {
    key: "grossBilledSales",
    patterns: [/\bgross\s+(?:billed\s+)?(?:credit\s+)?sales\b/i, /\bannual\s+billed\s+receivables?\b/i],
    anti: /(?:\(%?\)|%|pct\b|rate\b)/i,
  },
  {
    key: "dilutionAmount",
    patterns: [/\b(?:total\s+)?(?:receivables?\s+|factoring\s+|trade\s+)?dilution(?:\s+(?:amount|credits?|memos?))\b/i, /\bcredit\s+memos?\s*(?:&|and)\s*returns?\b/i],
    anti: /(?:\(%?\)|%|pct\b|rate\b|ratio\b|reserve\b|warrant|share|eps|option|esop|equity)/i,
  },
  {
    key: "reservesHoldbacks",
    patterns: [
      /\b(?:factoring\s+|availability\s+)?(?:reserves?\s*(?:&|and|\/)?\s*holdbacks?|holdback\s+reserves?|availability\s+reserves?)\b/i,
      /\bdilution\s+reserve\s*\(?(?:\$|€|£|¥|₹|\b(?:usd|eur|gbp|chf|cad|aud|jpy|sgd|hkd|inr)\b)/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|rate\b)/i,
  },
  {
    key: "netBorrowingBase",
    patterns: [/\b(?:net\s+)?(?:factoring\s+|receivables?\s+)?borrowing\s+base\b/i, /\bfactoring\s+availability\b/i],
    anti: /(?:\(%?\)|%|pct\b|rate\b)/i,
  },
  {
    key: "fundedAdvances",
    patterns: [/\b(?:funded\s+)?(?:factoring|trade\s+finance|supply[\s-]*chain|export)\s+advances?\b/i, /\bfactoring\s+drawn\s+balance\b/i, /\boutstanding\s+factoring\s+advances?\b/i],
    anti: /(?:\(%?\)|%|pct\b|rate\b)/i,
  },
  {
    key: "committedFacilityLimit",
    patterns: [/\bcommitted\s+(?:trade\s+|factoring\s+)?facility\s+(?:limit|size)\b/i, /\btotal\s+trade\s+finance\s+facility\b/i],
    anti: /(?:\(%?\)|%|pct\b|utilization|sub[\s-]*limit|\blc\b|remaining|available|headroom|unused|undrawn|unutilized)/i,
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
  return out || "A";
}

function normalizeLabel(s: string): string {
  return s
    .replace(/[\u00A0\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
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
  if (typeof v === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!)$/i.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return undefined;
}

function isPercentFormat(numFmt?: string): boolean {
  if (!numFmt) return false;
  return /%/.test(numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, ""));
}

const KNOWN_ISO_CCY_RE = new RegExp(`\\b(${KNOWN_ISO_CCY_SRC})\\b`, "i");

function getCellText(cell: XlsxCellModel | undefined): string | undefined {
  if (!cell) return undefined;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  return typeof v === "string" ? v : undefined;
}

function detectCurrencyFromNumFmt(numFmt?: string): string | undefined {
  if (!numFmt) return undefined;
  const cleaned = numFmt.replace(/\\./g, "");
  const bracket = cleaned.match(/\[\$([^-\]]+)/);
  if (bracket?.[1]) {
    const sym = bracket[1].trim();
    if (new RegExp(`^(?:${KNOWN_ISO_CCY_SRC})$`, "i").test(sym)) return sym.toUpperCase();
    if (sym === "$") return "USD";
    if (sym === "€") return "EUR";
    if (sym === "£") return "GBP";
    if (sym === "¥") return "JPY";
    if (sym === "₹") return "INR";
  }
  // RT148-15: Strip `[$-409]` locale tags before checking literal currency symbols!
  const stripped = cleaned.replace(/"[^"]*"/g, "").replace(/\[[^\]]*\]/g, "");
  if (/€/.test(stripped)) return "EUR";
  if (/£/.test(stripped)) return "GBP";
  if (/¥/.test(stripped)) return "JPY";
  if (/₹/.test(stripped)) return "INR";
  if (/\$/.test(stripped)) return "USD";
  return undefined;
}

function detectCurrencyFromHeaderContextual(text: string): string | undefined {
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
  isDays: boolean;
  isMultiple: boolean;
  hasCurrencySymbol: boolean;
  isZeroDash: boolean;
}

function getParsedCellVal(cell: XlsxCellModel | undefined): CellNumericParse | undefined {
  if (!cell) return undefined;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return {
      value: v,
      hasExplicitScale: false,
      isPercent: false,
      isBps: false,
      isDays: false,
      isMultiple: false,
      hasCurrencySymbol: false,
      isZeroDash: false,
    };
  }
  if (typeof v === "string") {
    const trimmed = v.trim();
    if (!trimmed) return undefined;
    if (/^(?:[-—–]+|n\/a)$/i.test(trimmed)) {
      return {
        value: 0,
        hasExplicitScale: false,
        isPercent: false,
        isBps: false,
        isDays: false,
        isMultiple: false,
        hasCurrencySymbol: false,
        isZeroDash: true,
      };
    }
    const isBps = /\bbps\b|\bbasis\s*points?\b/i.test(trimmed);
    const isDays = /(?:\bdays?\b|\d\s*d$)/i.test(trimmed);
    const isMultiple = /\d\s*x$/i.test(trimmed);
    const hasCurrencySymbol = /[$€£¥₹]/.test(trimmed);
    const stripped = trimmed.replace(/\s*(?:bps|basis\s*points?|days?|d|yrs?|years?|x)\s*$/i, "").trim();
    const p = parseFinancialNumber(stripped);
    if (!p) return undefined;
    return {
      value: Number(p.valueMicro) / 1_000_000,
      hasExplicitScale: p.scaleMultiplier > 1n,
      isPercent: Boolean(p.isPercent || /%/.test(trimmed)),
      isBps,
      isDays,
      isMultiple,
      hasCurrencySymbol,
      isZeroDash: Boolean(p.isZeroDash),
    };
  }
  return undefined;
}

function normalizePctValue(raw: number, numFmt: string | undefined, label: string, parsedIsPercent: boolean): number {
  if (parsedIsPercent) return raw;
  if (isPercentFormat(numFmt)) return raw * 100;
  const labelSaysPct = /%|\bpct\b|\bpercent/i.test(label);
  if (!labelSaysPct && raw !== 0 && Math.abs(raw) <= 1.0) return raw * 100;
  return raw;
}

function detectCurrency(xlsx?: XlsxWorkbookModel, pdf?: PdfExtractionResult, override?: string): string {
  if (override) return override.toUpperCase();
  if (xlsx) {
    const activeSheets = xlsx.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    const orderedSheets = [
      ...activeSheets.filter((s) => EXPLICIT_TF_SHEET_RE.test(s.name)),
      ...activeSheets.filter((s) => !EXPLICIT_TF_SHEET_RE.test(s.name)),
    ];
    for (const s of orderedSheets) {
      for (const cell of s.cells.values()) {
        const txt = getCellText(cell);
        if (cell.row <= 6 && txt) {
          const t = detectCurrencyFromHeaderContextual(txt);
          if (t) return t;
        }
      }
    }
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
    // RT148-15: Use contextual currency detection on PDF headers/claims so "CAD Design" doesn't misclassify as CAD!
    const chunks = [
      ...pdf.tables.flatMap((t) => [t.title, t.bannerText ?? "", ...t.headers]),
      ...pdf.narrativeClaims.map((n) => `${n.label} ${n.rawText}`),
    ];
    for (const ch of chunks) {
      const t = detectCurrencyFromHeaderContextual(ch);
      if (t) return t;
    }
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

const PROJECTED_COL_HEADER_RE =
  /\b(?:target|budget|plan|forecast|projected|projection|goal|policy|pro\s*forma|scenario|stress|est(?:imate|imated)?|(?:FY|CY|YE)?\d{2,4}E)\b/i;

const OBLIGOR_SUBTOTAL_SKIP_RE =
  /^(?:(?:sub[\s-]*total|subtotal)(?:\s*[\-–—:(]\s*.*|\s+.*)?|total(?:\s*[\-–—:]\s*|\s+)(?:domestic|export|international|foreign|insured|uninsured|investment[\s-]*grade|sub[\s-]*investment|eu|us|apac|emea|tier\s*\d|top\s*\d+)(?:\s+.*)?)$/i;

const OBLIGOR_TOTAL_STOP_RE =
  /^(?:total(?:\s+(?:obligors?|buyers?|debtors?|counterparties|trade|gross|eligible|net|receivables?|ar|portfolio|pool|book|schedule|all))*|grand\s*total|sum(?:\s+of\s+receivables?)?)(?:\s*\([^)]*\))?$/i;

interface ObligorTableFooting {
  sheet: string;
  tableIdx: number;
  start: number;
  end: number;
  grossReceivables?: ExtractedField;
  eligibleReceivables?: ExtractedField;
  creditInsuranceLimit?: ExtractedField;
  concentrationPct?: ExtractedField;
}

function parseSheetFieldsAndObligors(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  obligors: TradeFinObligorRow[],
  obligorFootings: ObligorTableFooting[],
  tableCounter: { next: number },
  isExplicitSheet: boolean,
): void {
  let maxRow = 0;
  let maxCol = 0;
  let bannerScale = 1;
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    const txt = getCellText(cell);
    if (cell.row <= 6 && txt) {
      const s = Math.max(Number(detectScaleBanner(txt)) || 1, detectRowScaleMultiplier(txt, 1));
      if (s > bannerScale) bannerScale = s;
    }
  }
  if (maxRow === 0 || maxCol === 0) return;

  const obligorRowSet = new Set<number>();

  const parseObligorHeaderRow = (rowIdx: number) => {
    const cand: {
      name?: number;
      country?: number;
      gross?: number;
      elig?: number;
      insLimit?: number;
      conc?: number;
      dpd?: number;
    } = {};
    for (let c = 1; c <= maxCol; c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${rowIdx}`);
      const txt = getCellText(cell);
      if (!txt) continue;
      const h = normalizeLabel(txt);
      if (!h) continue;
      if (
        cand.name === undefined &&
        /\b(?:obligor|buyer|debtor|account\s+debtor|customer|counterparty|supplier)\b/i.test(h) &&
        !/\b(?:concentration|limit|country|days|receivables?|exposure|balance|amount)\b/i.test(h)
      ) {
        cand.name = c;
      } else if (cand.country === undefined && /\b(?:country|jurisdiction|domicile|region)\b/i.test(h)) {
        cand.country = c;
      } else if (cand.elig === undefined && /\beligible\s*(?:receivables?|ar|balance)?\b/i.test(h) && !/(?:%|\bpct\b|\bpercent|\bshare|\bconcentration|\bineligible)/i.test(h)) {
        cand.elig = c;
      } else if (cand.gross === undefined && /\b(?:gross\s*(?:receivables?|ar)|trade\s+receivables?|receivables?\s+balance|exposure)\b/i.test(h) && !/(?:%|\bpct\b|\bpercent|\bshare|\bconcentration|\beligible|\bineligible|\blimit)/i.test(h)) {
        cand.gross = c;
      } else if (cand.insLimit === undefined && /\b(?:credit\s+insurance|insured|insurer|euler|atradius|coface|allianz\s+trade)\s*(?:limit|cap|coverage)?\b/i.test(h) && !/(?:%|\bpct\b|\bpercent|\brate)/i.test(h)) {
        cand.insLimit = c;
      } else if (cand.conc === undefined && /\b(?:concentration|share|weight|%?\s*of\s+(?:pool|ar|receivables?))\b/i.test(h) && !/\b(?:limit|cap|excess|drift)\b/i.test(h)) {
        cand.conc = c;
      } else if (cand.dpd === undefined && /\b(?:days?\s+past\s+due|dpd|aging\s*\(days?\))\b/i.test(h)) {
        cand.dpd = c;
      }
    }
    // RT148-03: On non-explicit sheets, require at least one trade-finance column (eligible AR or credit insurance limit) so generic "Customer | Exposure | Concentration" tables don't trigger!
    const valid =
      cand.name !== undefined &&
      (cand.gross !== undefined || cand.elig !== undefined) &&
      (cand.elig !== undefined || cand.insLimit !== undefined || (isExplicitSheet && cand.conc !== undefined));
    return valid ? cand : undefined;
  };

  // Detect Obligor / Buyer Receivables Concentration Schedule
  let rScan = 1;
  while (rScan <= maxRow) {
    const cand = parseObligorHeaderRow(rScan);

    if (cand && cand.name !== undefined) {
      obligorRowSet.add(rScan);
      const curTableIdx = tableCounter.next++;
      const start = obligors.length;
      const getHdr = (ci?: number) => (ci !== undefined ? String(getCellText(sheet.cells.get(`${colIndexToLetter(ci)}${rScan}`)) ?? "") : "");
      const grossScale = detectRowScaleMultiplier(getHdr(cand.gross), bannerScale);
      const eligScale = detectRowScaleMultiplier(getHdr(cand.elig), bannerScale);
      const insScale = detectRowScaleMultiplier(getHdr(cand.insLimit), bannerScale);
      const concHdr = getHdr(cand.conc);

      let totGross: ExtractedField | undefined;
      let totElig: ExtractedField | undefined;
      let totIns: ExtractedField | undefined;
      let totConc: ExtractedField | undefined;

      let r = rScan + 1;
      for (; r <= maxRow; r++) {
        // RT148-07: Break cleanly if an adjacent table starts with a repeated header row!
        if (parseObligorHeaderRow(r)) {
          r--;
          break;
        }
        const nameCell = sheet.cells.get(`${colIndexToLetter(cand.name)}${r}`);
        const nameTxt = getCellText(nameCell);
        const rawName = nameTxt ? normalizeLabel(nameTxt) : "";
        if (!rawName) {
          const probeCol = cand.gross ?? cand.elig;
          const hasAny = probeCol !== undefined && getParsedCellVal(sheet.cells.get(`${colIndexToLetter(probeCol)}${r}`));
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
          if (isPercentFormat(cell?.numFmt) || p.isPercent || p.isBps || p.isDays || p.isMultiple) return { val: undefined, ref: undefined };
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
          if (p.isDays || p.isMultiple) return { val: undefined, ref: undefined };
          if (!p.isPercent && !isPercentFormat(cell?.numFmt)) {
            if (p.hasExplicitScale || p.hasCurrencySymbol || (cell?.numFmt && detectCurrencyFromNumFmt(cell.numFmt))) return { val: undefined, ref: undefined };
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
        const readDays = (colIdx: number | undefined) => {
          if (colIdx === undefined) return { val: undefined, ref: undefined };
          const addr = `${colIndexToLetter(colIdx)}${r}`;
          const cell = sheet.cells.get(addr);
          const p = getParsedCellVal(cell);
          if (!p) return { val: undefined, ref: undefined };
          if (p.isZeroDash) return { val: 0, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
          if (isPercentFormat(cell?.numFmt) || p.isPercent || p.isBps || p.hasExplicitScale || p.hasCurrencySymbol || (cell?.numFmt && detectCurrencyFromNumFmt(cell.numFmt))) {
            return { val: undefined, ref: undefined };
          }
          return { val: p.value, ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const } };
        };

        if (OBLIGOR_SUBTOTAL_SKIP_RE.test(rawName)) {
          obligorRowSet.add(r);
          continue;
        }
        if (OBLIGOR_TOTAL_STOP_RE.test(rawName)) {
          obligorRowSet.add(r);
          const gr = readMoney(cand.gross, grossScale);
          const el = readMoney(cand.elig, eligScale);
          const ins = readMoney(cand.insLimit, insScale);
          const co = readPct(cand.conc, concHdr);
          if (gr.val !== undefined && gr.ref) totGross = { value: gr.val, ref: gr.ref, score: 10 };
          if (el.val !== undefined && el.ref) totElig = { value: el.val, ref: el.ref, score: 10 };
          if (ins.val !== undefined && ins.ref) totIns = { value: ins.val, ref: ins.ref, score: 10 };
          if (co.val !== undefined && co.ref) totConc = { value: co.val, ref: co.ref, score: 10 };
          break;
        }
        obligorRowSet.add(r);

        const gr = readMoney(cand.gross, grossScale);
        const el = readMoney(cand.elig, eligScale);
        const ins = readMoney(cand.insLimit, insScale);
        const co = readPct(cand.conc, concHdr);
        const dpd = readDays(cand.dpd);
        const ctryTxt = cand.country !== undefined ? getCellText(sheet.cells.get(`${colIndexToLetter(cand.country)}${r}`)) : undefined;
        const country = ctryTxt ? normalizeLabel(ctryTxt) : undefined;

        if (gr.val !== undefined || el.val !== undefined) {
          const refs: TradeFinObligorRow["refs"] = {};
          if (gr.ref) refs.grossReceivables = gr.ref;
          if (el.ref) refs.eligibleReceivables = el.ref;
          if (ins.ref) refs.creditInsuranceLimit = ins.ref;
          if (co.ref) refs.concentrationPct = co.ref;
          if (dpd.ref) refs.daysPastDue = dpd.ref;
          obligors.push({
            obligorName: rawName,
            row: r,
            tableIdx: curTableIdx,
            country,
            grossReceivables: gr.val,
            eligibleReceivables: el.val,
            creditInsuranceLimit: ins.val,
            concentrationPct: co.val,
            daysPastDue: dpd.val,
            refs,
          });
        }
      }
      if (obligors.length > start && (totGross || totElig || totIns || totConc)) {
        obligorFootings.push({
          sheet: sheet.name,
          tableIdx: curTableIdx,
          start,
          end: obligors.length,
          grossReceivables: totGross,
          eligibleReceivables: totElig,
          creditInsuranceLimit: totIns,
          concentrationPct: totConc,
        });
      }
      rScan = r + 1;
      continue;
    }
    rScan++;
  }

  // Latest-period column detection (excluding Target/Budget/Plan columns unless all are projected)
  let preferredPeriodCol: number | undefined;
  let periodHeaderCols: number[] = [];
  let bestPeriodCount = 0;
  for (let r = 1; r <= Math.min(12, maxRow); r++) {
    if (obligorRowSet.has(r)) continue;
    const actualCols: Array<{ c: number; rank: number }> = [];
    const projCols: Array<{ c: number; rank: number }> = [];
    for (let c = 1; c <= maxCol; c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${r}`);
      const txt = getCellText(cell);
      if (!txt) continue;
      const rank = parsePeriodSortRank(txt);
      if (rank !== undefined) {
        if (PROJECTED_COL_HEADER_RE.test(txt)) projCols.push({ c, rank });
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
    if (obligorRowSet.has(r)) continue;
    for (let c = 1; c <= Math.min(6, maxCol); c++) {
      const lblCell = sheet.cells.get(`${colIndexToLetter(c)}${r}`);
      const lblTxt = getCellText(lblCell);
      if (!lblTxt) continue;
      const label = normalizeLabel(lblTxt);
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
          const otherPeriodPopulated = periodHeaderCols.some(
            (pc) => pc !== preferredPeriodCol && pc > c + 1 && getParsedCellVal(sheet.cells.get(`${colIndexToLetter(pc)}${r}`)) !== undefined,
          );
          if (otherPeriodPopulated) continue;
          const prevPeriodCol = periodHeaderCols.find((pc) => pc === c + 1);
          if (prevPeriodCol !== undefined) {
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
              !/^\(?(?:\$|€|£|¥|₹|%|pct|bps|days?|yrs?|years?|x|\$m|\$mm|\$mn|\$b|\$bn|\$k|€m|£m|mm|mn|bn|usd|eur|gbp|jpy|chf|cad|aud|nzd|inr|sgd|hkd|aed|sar)\)?$/i.test(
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

      // RT148-11: Strict cross-type unit rejection across MONETARY, PCT & DAYS fields!
      if (MONETARY_FIELDS.has(key) && (isPercentFormat(valCell.numFmt) || parsedVal.isPercent || parsedVal.isBps || parsedVal.isDays || parsedVal.isMultiple)) continue;
      if (PCT_FIELDS.has(key)) {
        if (parsedVal.isDays || parsedVal.isMultiple) continue;
        if (!parsedVal.isPercent && !isPercentFormat(valCell.numFmt)) {
          if (parsedVal.hasExplicitScale || parsedVal.hasCurrencySymbol || (valCell.numFmt && detectCurrencyFromNumFmt(valCell.numFmt))) continue;
        }
      }
      if (
        DAYS_FIELDS.has(key) &&
        (isPercentFormat(valCell.numFmt) || parsedVal.isPercent || parsedVal.isBps || parsedVal.isMultiple || parsedVal.hasExplicitScale || parsedVal.hasCurrencySymbol || (valCell.numFmt && detectCurrencyFromNumFmt(valCell.numFmt)))
      ) {
        continue;
      }

      let colHeaderScale = bannerScale;
      if (MONETARY_FIELDS.has(key) && !parsedVal.hasExplicitScale) {
        const valColIdx = valCell.col;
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
      } else if (DAYS_FIELDS.has(key)) {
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

function pdfCellUnscaledValue(cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number]): number {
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

function parsePdfTradeFinance(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  obligors: TradeFinObligorRow[],
  obligorFootings: ObligorTableFooting[],
  tableCounter: { next: number },
): void {
  for (const tbl of pdf.tables) {
    const pageLabel = `Page ${tbl.page}`;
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
    const firstIsLabel =
      hdrs.length > 0 &&
      (/\b(?:obligor|buyer|debtor|customer|counterparty|supplier|metric|parameter|item|line\s*item)\b/i.test(hdrs[0]!) ||
        (distinctColCount > 0 && hdrs.length === distinctColCount + 1 && !/\b(?:receivables?|limit|concentration|days?)\b/i.test(hdrs[0]!)));
    const offset = firstIsLabel && minCol === 0 ? -1 : 0;

    const isGrossHdr = (h: string) =>
      /\b(?:gross\s*(?:receivables?|ar)|trade\s+receivables?|receivables?\s+balance|exposure)\b/i.test(h) &&
      !/(?:%|\bpct\b|\bpercent|\bshare|\bconcentration|\beligible|\bineligible|\blimit)/i.test(h);
    const isEligHdr = (h: string) =>
      /\beligible\s*(?:receivables?|ar|balance)?\b/i.test(h) && !/(?:%|\bpct\b|\bpercent|\bshare|\bconcentration|\bineligible)/i.test(h);
    const isInsHdr = (h: string) =>
      /\b(?:credit\s+insurance|insured|insurer|euler|atradius|coface|allianz\s+trade)\s*(?:limit|cap|coverage)?\b/i.test(h) && !/(?:%|\bpct\b|\bpercent|\brate)/i.test(h);
    const isConcHdr = (h: string) =>
      /\b(?:concentration|share|weight|%?\s*of\s+(?:pool|ar|receivables?))\b/i.test(h) && !/\b(?:limit|cap|excess|drift)\b/i.test(h);

    let grossCol = -1;
    let eligCol = -1;
    let insCol = -1;
    let concCol = -1;
    const numIdx = new Map<string, number>();
    let seq = minCol;
    for (let hi = 0; hi < hdrs.length; hi++) {
      const h = hdrs[hi]!;
      const isTextHdr = (hi === 0 && firstIsLabel) || /\b(?:country|jurisdiction|domicile|region|rating|notes?)\b/i.test(h);
      const ci = hi + offset;
      if (ci >= 0) {
        if (eligCol < 0 && isEligHdr(h)) eligCol = ci;
        else if (grossCol < 0 && isGrossHdr(h)) grossCol = ci;
        else if (insCol < 0 && isInsHdr(h)) insCol = ci;
        else if (concCol < 0 && isConcHdr(h)) concCol = ci;
      }
      if (!isTextHdr) {
        if (!numIdx.has("elig") && isEligHdr(h)) numIdx.set("elig", seq);
        else if (!numIdx.has("gross") && isGrossHdr(h)) numIdx.set("gross", seq);
        else if (!numIdx.has("ins") && isInsHdr(h)) numIdx.set("ins", seq);
        else if (!numIdx.has("conc") && isConcHdr(h)) numIdx.set("conc", seq);
        seq++;
      }
    }
    const maxColSeen = allCols.length > 0 ? Math.max(...allCols) : -1;
    if (maxColSeen >= 0 && Math.max(grossCol, eligCol, insCol, concCol) > maxColSeen) {
      grossCol = numIdx.get("gross") ?? grossCol;
      eligCol = numIdx.get("elig") ?? eligCol;
      insCol = numIdx.get("ins") ?? insCol;
      concCol = numIdx.get("conc") ?? concCol;
    }

    if ((grossCol >= 0 || eligCol >= 0) && (eligCol >= 0 || insCol >= 0 || concCol >= 0)) {
      const curIdx = tableCounter.next++;
      const start = obligors.length;
      let totGross: ExtractedField | undefined;
      let totElig: ExtractedField | undefined;
      let totIns: ExtractedField | undefined;
      let totConc: ExtractedField | undefined;
      for (const r of tbl.rows) {
        const name = normalizeLabel(r.label);
        if (!name || OBLIGOR_SUBTOTAL_SKIP_RE.test(name)) continue;
        const byCol = new Map(r.cells.map((c) => [c.colIndex, c]));
        const findByPred = (pred: (h: string) => boolean, fb: number) => {
          const byH = r.cells.find((c) => c.colHeader && pred(normalizeLabel(c.colHeader)));
          return byH ?? (fb >= 0 ? byCol.get(fb) : undefined);
        };
        const parseMoney = (c: (typeof r.cells)[number] | undefined) => {
          if (!c || !c.parsed) return undefined;
          if (c.parsed.isZeroDash) return 0;
          if (c.parsed.isPercent || /%/.test(c.rawText) || c.parsed.isBps || /\bbps\b/i.test(c.rawText)) return undefined;
          return pdfCellMonetaryValue(c, name, tblScale);
        };
        const parseWt = (c: (typeof r.cells)[number] | undefined) => {
          if (!c || !c.parsed) return undefined;
          if (c.parsed.isZeroDash) return 0;
          if (!c.parsed.isPercent && !/%/.test(c.rawText) && c.parsed.scaleMultiplier > 1n && c.scaleSource !== "banner") return undefined;
          if (!c.parsed.isPercent && !/%/.test(c.rawText) && /[$€£¥₹]/.test(c.rawText)) return undefined;
          const v = pdfCellUnscaledValue(c);
          return c.parsed.isPercent || /%/.test(c.rawText) ? v : v !== 0 && Math.abs(v) <= 1 ? v * 100 : v;
        };
        const gr = parseMoney(findByPred(isGrossHdr, grossCol));
        const el = parseMoney(findByPred(isEligHdr, eligCol));
        const ins = parseMoney(findByPred(isInsHdr, insCol));
        const co = parseWt(findByPred(isConcHdr, concCol));
        const refBase: TradeFinCellRef = { sheet: pageLabel, address: `${tbl.id}:R${r.rowIndex + 1}`, label: name, sourceKind: "pdf" };
        if (OBLIGOR_TOTAL_STOP_RE.test(name)) {
          if (gr !== undefined) totGross = { value: gr, ref: refBase, score: 10 };
          if (el !== undefined) totElig = { value: el, ref: refBase, score: 10 };
          if (ins !== undefined) totIns = { value: ins, ref: refBase, score: 10 };
          if (co !== undefined) totConc = { value: co, ref: refBase, score: 10 };
          break;
        }
        if (gr !== undefined || el !== undefined) {
          obligors.push({
            obligorName: name,
            row: r.rowIndex + 1,
            tableIdx: curIdx,
            grossReceivables: gr,
            eligibleReceivables: el,
            creditInsuranceLimit: ins,
            concentrationPct: co,
            refs: {
              ...(gr !== undefined ? { grossReceivables: refBase } : {}),
              ...(el !== undefined ? { eligibleReceivables: refBase } : {}),
              ...(ins !== undefined ? { creditInsuranceLimit: refBase } : {}),
              ...(co !== undefined ? { concentrationPct: refBase } : {}),
            },
          });
        }
      }
      if (obligors.length > start && (totGross || totElig || totIns || totConc)) {
        obligorFootings.push({ sheet: pageLabel, tableIdx: curIdx, start, end: obligors.length, grossReceivables: totGross, eligibleReceivables: totElig, creditInsuranceLimit: totIns, concentrationPct: totConc });
      }
      continue;
    }

    let targetPdfCol: number | undefined;
    let bestRank = -1;
    let pCount = 0;
    for (let hi = 0; hi < hdrs.length; hi++) {
      if (PROJECTED_COL_HEADER_RE.test(hdrs[hi]!)) continue;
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
      const rawIsPct = Boolean(cell.parsed.isPercent || /%/.test(cell.rawText));
      const rawHasCcy = /[$€£¥₹]/.test(cell.rawText);
      const rawIsDays = /(?:\bdays?\b|\d\s*d$)/i.test(cell.rawText.trim());
      const rawIsMult = /\d\s*x$/i.test(cell.rawText.trim());
      if (MONETARY_FIELDS.has(key) && (rawIsPct || rawIsBps || rawIsDays || rawIsMult)) continue;
      if (PCT_FIELDS.has(key)) {
        if (rawIsDays || rawIsMult) continue;
        if (!rawIsPct && (rawHasCcy || (cell.parsed.scaleMultiplier > 1n && cell.scaleSource !== "banner"))) continue;
      }
      if (DAYS_FIELDS.has(key) && (rawIsPct || rawIsBps || rawIsMult || rawHasCcy || (cell.parsed.scaleMultiplier > 1n && cell.scaleSource !== "banner"))) {
        continue;
      }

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
    const ncIsPct = Boolean(nc.parsed.isPercent || /%/.test(nc.rawText));
    const ncHasCcy = /[$€£¥₹]/.test(nc.rawText);
    const ncIsDays = /(?:\bdays?\b|\d\s*d$)/i.test(nc.rawText.trim());
    const ncIsMult = /\d\s*x$/i.test(nc.rawText.trim());
    if (MONETARY_FIELDS.has(key) && (ncIsPct || ncIsBps || ncIsDays || ncIsMult)) continue;
    if (PCT_FIELDS.has(key)) {
      if (ncIsDays || ncIsMult) continue;
      if (!ncIsPct && (ncHasCcy || nc.parsed.scaleMultiplier > 1n)) continue;
    }
    if (DAYS_FIELDS.has(key) && (ncIsPct || ncIsBps || ncIsMult || ncHasCcy || nc.parsed.scaleMultiplier > 1n)) continue;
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

export function formatTradeFinMoney(value: number | undefined, currency = "USD"): string {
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

export function runTradeFinanceAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: TradeFinanceAuditOptions = {},
): TradeFinanceAuditReport {
  const maxDilutionPct = safeOpt(options.maxDilutionPct, 5.0, 1, 25);
  const maxSingleObligorPct = safeOpt(options.maxSingleObligorPct, 15.0, 5, 50);
  const maxScfTenorDays = safeOpt(options.maxScfTenorDays, 120, 30, 360);
  const maxScfApPct = safeOpt(options.maxScfApPct, 30.0, 5, 80);

  let sourceKind: "xlsx" | "pdf" | "none" = input.xlsxModel ? "xlsx" : input.pdfModel ? "pdf" : "none";
  let sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "No source";
  let currency = detectCurrency(input.xlsxModel, input.pdfModel, options.currency);
  const warnings: string[] = [];
  const checks: TradeFinAuditCheck[] = [];
  const fields = new Map<FieldKey, ExtractedField>();
  const obligors: TradeFinObligorRow[] = [];
  const obligorFootings: ObligorTableFooting[] = [];
  const tableCounter = { next: 0 };

  let explicitSheetsCount = 0;
  if (input.xlsxModel) {
    const sheets = input.xlsxModel.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    const explicitSheets = sheets.filter((s) => EXPLICIT_TF_SHEET_RE.test(s.name));
    explicitSheetsCount = explicitSheets.length;

    const parsedSheets = sheets.map((s) => {
      const sFields = new Map<FieldKey, ExtractedField>();
      const sRows: TradeFinObligorRow[] = [];
      const sFootings: ObligorTableFooting[] = [];
      parseSheetFieldsAndObligors(s, sFields, sRows, sFootings, tableCounter, EXPLICIT_TF_SHEET_RE.test(s.name));
      let sCore = 0;
      for (const k of CORE_TF_ANCHORS) if (sFields.has(k)) sCore++;
      const sRank = parsePeriodSortRank(s.name) ?? 0;
      return { sheet: s, sFields, sRows, sFootings, sCore, sRank, isExplicit: EXPLICIT_TF_SHEET_RE.test(s.name) };
    });
    parsedSheets.sort((a, b) => {
      if ((b.isExplicit ? 1 : 0) !== (a.isExplicit ? 1 : 0)) return (b.isExplicit ? 1 : 0) - (a.isExplicit ? 1 : 0);
      if (b.sRank !== a.sRank) return b.sRank - a.sRank;
      return b.sCore - a.sCore;
    });
    const primaryPs = parsedSheets[0];
    const primaryRank = primaryPs?.sRank ?? 0;
    // RT148-08 + RT148-23: Compute maxRank only over explicitSheets when present so an unrelated Notes_FY2026 tab never drops Trade_Finance_FY2025, and scan errors ONLY on selected active sheets!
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
      const offsetStart = obligors.length;
      if (ps.sRows.length > 0) contributed = true;
      obligors.push(...ps.sRows);
      for (const f of ps.sFootings) {
        obligorFootings.push({ ...f, start: f.start + offsetStart, end: f.end + offsetStart });
      }
      if (contributed) activeSheetNames.add(ps.sheet.name);
    }

    const sheetsToScanErrors = activeSheetNames.size > 0 ? sheets.filter((s) => activeSheetNames.has(s.name)) : sheets;
    let errIdx = 0;
    for (const s of sheetsToScanErrors) {
      for (const [addr, cell] of s.cells.entries()) {
        const err = cellHasError(cell);
        if (err) {
          errIdx++;
          if (errIdx <= 20) {
            checks.push({
              id: `TF-ERR-${errIdx}`,
              kind: "TF_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency,
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. Trade finance borrowing base, LC & forfaiting proofs cannot be certified with broken formulas.`,
              refs: [{ sheet: s.name, address: addr, label: err, sourceKind: "xlsx" }],
            });
          }
        }
      }
    }
    if (errIdx > 20) warnings.push(`Formula Integrity Gate truncated after 20 errors (${errIdx} total broken cells detected).`);
  }

  const countAnchors = (keys: FieldKey[], map: Map<FieldKey, ExtractedField> = fields) =>
    keys.reduce((acc, k) => acc + (map.has(k) ? 1 : 0), 0);

  let coreAnchorCount = countAnchors(CORE_TF_ANCHORS);
  let distinctiveCount = countAnchors(DISTINCTIVE_TF_ANCHORS);

  if (input.pdfModel && (!input.xlsxModel || (coreAnchorCount < 2 && obligors.length === 0))) {
    const pdfFields = new Map<FieldKey, ExtractedField>();
    const pdfRows: TradeFinObligorRow[] = [];
    const pdfFootings: ObligorTableFooting[] = [];
    const pdfCounter = { next: 0 };
    parsePdfTradeFinance(input.pdfModel, pdfFields, pdfRows, pdfFootings, pdfCounter);
    const pdfDist = countAnchors(DISTINCTIVE_TF_ANCHORS, pdfFields);
    const pdfCore = countAnchors(CORE_TF_ANCHORS, pdfFields);
    if ((pdfDist >= 1 && (pdfCore >= 2 || pdfRows.length > 0)) || !input.xlsxModel) {
      fields.clear();
      for (const [k, v] of pdfFields.entries()) fields.set(k, v);
      obligors.length = 0;
      obligors.push(...pdfRows);
      obligorFootings.length = 0;
      obligorFootings.push(...pdfFootings);
      if (pdfDist >= 1 && (pdfCore >= 2 || pdfRows.length > 0)) checks.length = 0;
      coreAnchorCount = pdfCore;
      distinctiveCount = pdfDist;
      if (distinctiveCount >= 1 && (coreAnchorCount >= 2 || obligors.length > 0)) {
        sourceKind = "pdf";
        sourceName = input.pdfModel.fileName;
        currency = detectCurrency(undefined, input.pdfModel, options.currency);
      }
    }
  }

  if ((distinctiveCount === 0 && !(explicitSheetsCount > 0 && obligors.length > 0)) || (coreAnchorCount < 2 && obligors.length === 0)) {
    warnings.push(
      "Insufficient Trade Finance / Supply-Chain Factoring / LC / Forfaiting anchors detected (need >= 1 distinctive anchor among Dilution Rate, Net Advance Rate, Sight/Usance/Standby LCs, LC Sublimit, Forfaiting Face Value/Discount/Proceeds, SCF Outstandings/Tenor, or Factoring Advances + >= 1 supporting metric or Obligor Schedule).",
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
        obligorCount: 0,
        tradeFinScore: 0,
        tradeFinGrade: "F",
      },
      checks: keptChecks,
      obligors: [],
      warnings,
    };
  }

  const getVal = (k: FieldKey): number | undefined => fields.get(k)?.value;
  const getRef = (k: FieldKey): TradeFinCellRef | undefined => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): TradeFinCellRef[] =>
    keys.map((k) => getRef(k)).filter((r): r is TradeFinCellRef => r !== undefined);

  const hasExplicitMat = options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0;
  const scaleBase = Math.max(
    Math.abs(getVal("grossReceivables") ?? 0),
    Math.abs(getVal("eligibleReceivables") ?? 0),
    Math.abs(getVal("committedFacilityLimit") ?? 0),
    Math.abs(getVal("forfaitingFaceValue") ?? 0),
    Math.abs(getVal("totalLcOutstandings") ?? 0),
    1,
  );
  const moneyTol = hasExplicitMat ? options.materiality! : Math.max(1000, scaleBase * 0.001);

  const addCheck = (chk: Omit<TradeFinAuditCheck, "severity"> & { severity?: "GREEN" | "AMBER" | "RED" }) => {
    const severity: "GREEN" | "AMBER" | "RED" =
      chk.severity ?? (chk.status === "PASS" ? "GREEN" : chk.status === "WARNING" ? "AMBER" : "RED");
    checks.push({ ...chk, severity });
  };

  const grossReceivables = getVal("grossReceivables");
  const ineligibleReceivables = getVal("ineligibleReceivables");
  const eligibleReceivables = getVal("eligibleReceivables");
  const grossBilledSales = getVal("grossBilledSales");
  const dilutionAmount = getVal("dilutionAmount");
  const dilutionRatePct = getVal("dilutionRatePct");
  const baseAdvanceRatePct = getVal("baseAdvanceRatePct");
  const dilutionReservePct = getVal("dilutionReservePct");
  const netAdvanceRatePct = getVal("netAdvanceRatePct");
  const reservesHoldbacks = getVal("reservesHoldbacks");
  const netBorrowingBase = getVal("netBorrowingBase");
  const fundedAdvances = getVal("fundedAdvances");
  const committedFacilityLimit = getVal("committedFacilityLimit");
  const facilityUtilizationPct = getVal("facilityUtilizationPct");
  const sightLcs = getVal("sightLcs");
  const usanceLcs = getVal("usanceLcs");
  const standbyLcs = getVal("standbyLcs");
  const totalLcOutstandings = getVal("totalLcOutstandings");
  const lcSublimit = getVal("lcSublimit");
  const lcUtilizationPct = getVal("lcUtilizationPct");
  const lcFeeRatePct = getVal("lcFeeRatePct");
  const annualLcFees = getVal("annualLcFees");
  const forfaitingFaceValue = getVal("forfaitingFaceValue");
  const forfaitingDiscountRatePct = getVal("forfaitingDiscountRatePct");
  const forfaitingTenorDays = getVal("forfaitingTenorDays");
  const forfaitingDiscountCharge = getVal("forfaitingDiscountCharge");
  const forfaitingFees = getVal("forfaitingFees");
  const forfaitingNetProceeds = getVal("forfaitingNetProceeds");
  const effectiveDiscountYieldPct = getVal("effectiveDiscountYieldPct");
  const scfOutstandings = getVal("scfOutstandings");
  const totalAccountsPayable = getVal("totalAccountsPayable");
  const scfToApPct = getVal("scfToApPct");
  const scfTenorDays = getVal("scfTenorDays");

  const primarySheet =
    getRef("eligibleReceivables")?.sheet ??
    getRef("totalLcOutstandings")?.sheet ??
    getRef("forfaitingFaceValue")?.sheet ??
    getRef("scfOutstandings")?.sheet ??
    obligors[0]?.refs?.grossReceivables?.sheet ??
    "Trade_Finance";

  // ── 1. RECEIVABLES ELIGIBILITY, DILUTION & FACTORING BORROWING BASE ──
  if (grossReceivables !== undefined && grossReceivables < 0) {
    addCheck({
      id: "TF-GROSS-AR-NEG",
      kind: "TF_ELIGIBILITY_DILUTION",
      sheetName: getRef("grossReceivables")?.sheet ?? primarySheet,
      category: "Receivables Eligibility & Dilution",
      title: "Gross Trade Receivables Cannot Be Negative",
      expectedValue: 0,
      actualValue: grossReceivables,
      variance: grossReceivables,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Gross Trade Receivables (${formatTradeFinMoney(grossReceivables, currency)}) is negative.`,
      refs: collectRefs("grossReceivables"),
    });
  }
  if (eligibleReceivables !== undefined && eligibleReceivables < 0) {
    addCheck({
      id: "TF-ELIG-AR-NEG",
      kind: "TF_ELIGIBILITY_DILUTION",
      sheetName: getRef("eligibleReceivables")?.sheet ?? primarySheet,
      category: "Receivables Eligibility & Dilution",
      title: "Eligible Receivables Cannot Be Negative",
      expectedValue: 0,
      actualValue: eligibleReceivables,
      variance: eligibleReceivables,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Eligible Receivables (${formatTradeFinMoney(eligibleReceivables, currency)}) is negative.`,
      refs: collectRefs("eligibleReceivables"),
    });
  }
  if (grossReceivables !== undefined && ineligibleReceivables !== undefined && eligibleReceivables !== undefined) {
    const expElig = grossReceivables - Math.abs(ineligibleReceivables);
    const variance = eligibleReceivables - expElig;
    addCheck({
      id: "TF-ELIGIBILITY-BRIDGE",
      kind: "TF_ELIGIBILITY_DILUTION",
      sheetName: getRef("eligibleReceivables")?.sheet ?? primarySheet,
      category: "Receivables Eligibility & Dilution",
      title: "Receivables Eligibility Bridge (Gross AR − Ineligibles = Eligible AR)",
      expectedValue: expElig,
      actualValue: eligibleReceivables,
      variance,
      unit: "MONEY",
      currency,
      status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
      detail: `Expected Eligible AR = ${formatTradeFinMoney(expElig, currency)} vs Reported ${formatTradeFinMoney(eligibleReceivables, currency)}.`,
      refs: collectRefs("grossReceivables", "ineligibleReceivables", "eligibleReceivables"),
    });
  }

  let effDilutionPct = dilutionRatePct;
  let computedDilutionPct: number | undefined;
  if (grossBilledSales !== undefined && grossBilledSales <= 0) {
    addCheck({
      id: "TF-SALES-NONPOS",
      kind: "TF_ELIGIBILITY_DILUTION",
      sheetName: getRef("grossBilledSales")?.sheet ?? primarySheet,
      category: "Receivables Eligibility & Dilution",
      title: "Gross Billed Sales Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: grossBilledSales,
      variance: grossBilledSales,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Gross Billed Sales (${formatTradeFinMoney(grossBilledSales, currency)}) is <= 0.`,
      refs: collectRefs("grossBilledSales"),
    });
  }
  if (dilutionAmount !== undefined && grossBilledSales !== undefined && grossBilledSales > 0) {
    const expDil = (Math.abs(dilutionAmount) / grossBilledSales) * 100;
    computedDilutionPct = expDil;
    effDilutionPct = effDilutionPct ?? expDil;
    if (dilutionRatePct !== undefined) {
      const variance = dilutionRatePct - expDil;
      addCheck({
        id: "TF-DILUTION-RATE-PROOF",
        kind: "TF_ELIGIBILITY_DILUTION",
        sheetName: getRef("dilutionRatePct")?.sheet ?? primarySheet,
        category: "Receivables Eligibility & Dilution",
        title: "Receivables Dilution Rate Proof (Dilution Credits / Gross Billed Sales)",
        expectedValue: expDil,
        actualValue: dilutionRatePct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.15 ? "PASS" : "FAIL",
        detail: `Dilution / Gross Billed Sales = ${expDil.toFixed(2)}% vs Reported ${dilutionRatePct.toFixed(2)}%.`,
        refs: collectRefs("dilutionAmount", "grossBilledSales", "dilutionRatePct"),
      });
    }
  }
  // RT148-14: Evaluate dilution gate on worst-case of reported vs computed ratio so a misreported 3% cannot hide true 12.5% dilution!
  const gateDilutionPct =
    effDilutionPct !== undefined && computedDilutionPct !== undefined
      ? effDilutionPct < 0
        ? effDilutionPct
        : Math.max(effDilutionPct, computedDilutionPct)
      : effDilutionPct;
  if (gateDilutionPct !== undefined) {
    const isFail = gateDilutionPct > 10.0 || gateDilutionPct < 0;
    const isWarn = !isFail && gateDilutionPct > maxDilutionPct;
    const effCap = gateDilutionPct > 10.0 ? Math.min(maxDilutionPct, 10.0) : gateDilutionPct < 0 ? 0 : maxDilutionPct;
    addCheck({
      id: "TF-DILUTION-GATE",
      kind: "TF_ELIGIBILITY_DILUTION",
      sheetName: getRef("dilutionRatePct")?.sheet ?? primarySheet,
      category: "Receivables Eligibility & Dilution",
      title: `Receivables Dilution Ceiling (<= ${maxDilutionPct.toFixed(1)}%, non-overridable FAIL > 10.0%)`,
      expectedValue: effCap,
      actualValue: gateDilutionPct,
      variance: gateDilutionPct - effCap,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `DILUTION BREACH: Receivables Dilution (${gateDilutionPct.toFixed(2)}%) exceeds 10.0% collateral integrity ceiling!`
        : isWarn
          ? `WATCH: Receivables Dilution (${gateDilutionPct.toFixed(2)}%) exceeds ${maxDilutionPct.toFixed(1)}% policy threshold.`
          : `PASS: Receivables Dilution (${gateDilutionPct.toFixed(2)}%) is within <= ${maxDilutionPct.toFixed(1)}% cap.`,
      refs: collectRefs("dilutionRatePct", "dilutionAmount", "grossBilledSales"),
    });
  }

  let effNetAdvPct = netAdvanceRatePct;
  if (baseAdvanceRatePct !== undefined && dilutionReservePct !== undefined) {
    const expNetAdv = baseAdvanceRatePct - Math.abs(dilutionReservePct);
    effNetAdvPct = effNetAdvPct ?? expNetAdv;
    if (netAdvanceRatePct !== undefined) {
      const variance = netAdvanceRatePct - expNetAdv;
      addCheck({
        id: "TF-NET-ADVANCE-PROOF",
        kind: "TF_ELIGIBILITY_DILUTION",
        sheetName: getRef("netAdvanceRatePct")?.sheet ?? primarySheet,
        category: "Receivables Eligibility & Dilution",
        title: "Net Factoring Advance Rate Proof (Base Advance Rate % − Dilution Reserve %)",
        expectedValue: expNetAdv,
        actualValue: netAdvanceRatePct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.15 ? "PASS" : "FAIL",
        detail: `Expected Net Advance Rate = ${expNetAdv.toFixed(2)}% vs Reported ${netAdvanceRatePct.toFixed(2)}%.`,
        refs: collectRefs("baseAdvanceRatePct", "dilutionReservePct", "netAdvanceRatePct"),
      });
    }
  }
  const advPctUsed = effNetAdvPct ?? baseAdvanceRatePct;
  if (advPctUsed !== undefined && (advPctUsed > 95 || advPctUsed < 0)) {
    addCheck({
      id: "TF-ADVANCE-BOUNDS",
      kind: "TF_ELIGIBILITY_DILUTION",
      sheetName: getRef("netAdvanceRatePct")?.sheet ?? getRef("baseAdvanceRatePct")?.sheet ?? primarySheet,
      category: "Receivables Eligibility & Dilution",
      title: "Factoring Advance Rate Bounds [0%..95%]",
      expectedValue: advPctUsed < 0 ? 0 : 95,
      actualValue: advPctUsed,
      variance: advPctUsed - (advPctUsed < 0 ? 0 : 95),
      unit: "PCT",
      currency,
      status: "FAIL",
      detail: `Factoring Advance Rate (${advPctUsed.toFixed(2)}%) lies outside institutional [0%, 95%] bounds.`,
      refs: collectRefs("netAdvanceRatePct", "baseAdvanceRatePct"),
    });
  }

  let effBorrowingBase = netBorrowingBase;
  if (eligibleReceivables !== undefined && eligibleReceivables >= 0 && advPctUsed !== undefined && advPctUsed >= 0) {
    const expBb = eligibleReceivables * (advPctUsed / 100) - Math.abs(reservesHoldbacks ?? 0);
    effBorrowingBase = effBorrowingBase ?? expBb;
    if (netBorrowingBase !== undefined) {
      const variance = netBorrowingBase - expBb;
      addCheck({
        id: "TF-BORROWING-BASE-PROOF",
        kind: "TF_ELIGIBILITY_DILUTION",
        sheetName: getRef("netBorrowingBase")?.sheet ?? primarySheet,
        category: "Receivables Eligibility & Dilution",
        title: "Net Factoring Borrowing Base Proof (Eligible AR × Net Advance % − Reserves)",
        expectedValue: expBb,
        actualValue: netBorrowingBase,
        variance,
        unit: "MONEY",
        currency,
        status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
        detail: `Expected Borrowing Base = ${formatTradeFinMoney(expBb, currency)} vs Reported ${formatTradeFinMoney(netBorrowingBase, currency)}.`,
        refs: collectRefs("eligibleReceivables", "netAdvanceRatePct", "baseAdvanceRatePct", "reservesHoldbacks", "netBorrowingBase"),
      });
    }
  }

  if (fundedAdvances !== undefined && fundedAdvances < 0) {
    addCheck({
      id: "TF-ADVANCES-NEG",
      kind: "TF_ELIGIBILITY_DILUTION",
      sheetName: getRef("fundedAdvances")?.sheet ?? primarySheet,
      category: "Receivables Eligibility & Dilution",
      title: "Funded Factoring Advances Cannot Be Negative",
      expectedValue: 0,
      actualValue: fundedAdvances,
      variance: fundedAdvances,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Funded Advances (${formatTradeFinMoney(fundedAdvances, currency)}) is negative.`,
      refs: collectRefs("fundedAdvances"),
    });
  }
  if (fundedAdvances !== undefined && effBorrowingBase !== undefined) {
    const headroom = effBorrowingBase - fundedAdvances;
    addCheck({
      id: "TF-OVERADVANCE-GATE",
      kind: "TF_ELIGIBILITY_DILUTION",
      sheetName: getRef("fundedAdvances")?.sheet ?? primarySheet,
      category: "Receivables Eligibility & Dilution",
      title: "Factoring Overadvance Gate (Funded Advances <= Net Borrowing Base)",
      expectedValue: effBorrowingBase,
      actualValue: fundedAdvances,
      variance: fundedAdvances - effBorrowingBase,
      unit: "MONEY",
      currency,
      status: headroom >= -moneyTol ? "PASS" : "FAIL",
      detail:
        headroom >= -moneyTol
          ? `PASS: Funded Advances (${formatTradeFinMoney(fundedAdvances, currency)}) within Borrowing Base (${formatTradeFinMoney(effBorrowingBase, currency)}; headroom ${formatTradeFinMoney(headroom, currency)}).`
          : `OVERADVANCE BREACH: Funded Advances (${formatTradeFinMoney(fundedAdvances, currency)}) exceed Net Borrowing Base (${formatTradeFinMoney(effBorrowingBase, currency)}) by ${formatTradeFinMoney(-headroom, currency)}!`,
      refs: collectRefs("fundedAdvances", "netBorrowingBase"),
    });
  }

  // ── 2. LETTERS OF CREDIT (LC) & TRADE GUARANTEE EXPOSURE ──
  // RT148-05: Strict non-negativity & positive-limit gates on LC sleeves, Total LCs, Sublimit, Fees & Committed Facility Limit!
  const negLcChecks: Array<[string, FieldKey, string, number | undefined]> = [
    ["TF-SIGHT-LC-NEG", "sightLcs", "Sight LCs", sightLcs],
    ["TF-USANCE-LC-NEG", "usanceLcs", "Usance LCs", usanceLcs],
    ["TF-STANDBY-LC-NEG", "standbyLcs", "Standby LCs (SBLC)", standbyLcs],
    ["TF-TOTAL-LC-NEG", "totalLcOutstandings", "Total LC Outstandings", totalLcOutstandings],
    ["TF-LC-FEE-AMT-NEG", "annualLcFees", "Annual LC Fees", annualLcFees],
  ];
  for (const [id, fk, lbl, val] of negLcChecks) {
    if (val !== undefined && val < 0) {
      addCheck({
        id,
        kind: "TF_LC_EXPOSURE",
        sheetName: getRef(fk)?.sheet ?? primarySheet,
        category: "Letters of Credit (LC) & Guarantees",
        title: `${lbl} Cannot Be Negative`,
        expectedValue: 0,
        actualValue: val,
        variance: val,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `${lbl} (${formatTradeFinMoney(val, currency)}) is negative.`,
        refs: collectRefs(fk),
      });
    }
  }
  if (lcFeeRatePct !== undefined && lcFeeRatePct < 0) {
    addCheck({
      id: "TF-LC-FEE-RATE-NEG",
      kind: "TF_LC_EXPOSURE",
      sheetName: getRef("lcFeeRatePct")?.sheet ?? primarySheet,
      category: "Letters of Credit (LC) & Guarantees",
      title: "LC Fee Rate (%) Cannot Be Negative",
      expectedValue: 0,
      actualValue: lcFeeRatePct,
      variance: lcFeeRatePct,
      unit: "PCT",
      currency,
      status: "FAIL",
      detail: `LC Fee Rate (${lcFeeRatePct.toFixed(2)}%) is negative.`,
      refs: collectRefs("lcFeeRatePct"),
    });
  }
  if (lcSublimit !== undefined && lcSublimit <= 0) {
    addCheck({
      id: "TF-LC-SUBLIMIT-NONPOS",
      kind: "TF_LC_EXPOSURE",
      sheetName: getRef("lcSublimit")?.sheet ?? primarySheet,
      category: "Letters of Credit (LC) & Guarantees",
      title: "LC Sublimit Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: lcSublimit,
      variance: lcSublimit,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `LC Sublimit (${formatTradeFinMoney(lcSublimit, currency)}) is <= 0.`,
      refs: collectRefs("lcSublimit"),
    });
  }
  if (committedFacilityLimit !== undefined && committedFacilityLimit <= 0) {
    addCheck({
      id: "TF-FACILITY-LIMIT-NONPOS",
      kind: "TF_LC_EXPOSURE",
      sheetName: getRef("committedFacilityLimit")?.sheet ?? primarySheet,
      category: "Letters of Credit (LC) & Guarantees",
      title: "Committed Trade Facility Limit Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: committedFacilityLimit,
      variance: committedFacilityLimit,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Committed Facility Limit (${formatTradeFinMoney(committedFacilityLimit, currency)}) is <= 0.`,
      refs: collectRefs("committedFacilityLimit"),
    });
  }

  const lcPartsCount = [sightLcs, usanceLcs, standbyLcs].filter((x) => x !== undefined).length;
  let effTotalLcs = totalLcOutstandings;
  if (lcPartsCount >= 2) {
    const sumLcs = (sightLcs ?? 0) + (usanceLcs ?? 0) + (standbyLcs ?? 0);
    effTotalLcs = effTotalLcs ?? sumLcs;
    if (totalLcOutstandings !== undefined) {
      const variance = totalLcOutstandings - sumLcs;
      addCheck({
        id: "TF-LC-ROLLUP-PROOF",
        kind: "TF_LC_EXPOSURE",
        sheetName: getRef("totalLcOutstandings")?.sheet ?? primarySheet,
        category: "Letters of Credit (LC) & Guarantees",
        title: "Total LC Exposure Roll-Up Proof (Sight + Usance + Standby LCs)",
        expectedValue: sumLcs,
        actualValue: totalLcOutstandings,
        variance,
        unit: "MONEY",
        currency,
        status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
        detail: `Sum of LC Sleeves (${formatTradeFinMoney(sumLcs, currency)}) vs Reported Total LCs (${formatTradeFinMoney(totalLcOutstandings, currency)}).`,
        refs: collectRefs("sightLcs", "usanceLcs", "standbyLcs", "totalLcOutstandings"),
      });
    }
  }

  let effLcUtilPct = lcUtilizationPct;
  if (effTotalLcs !== undefined && effTotalLcs >= 0 && lcSublimit !== undefined && lcSublimit > 0) {
    const expLcUtil = (effTotalLcs / lcSublimit) * 100;
    effLcUtilPct = effLcUtilPct ?? expLcUtil;
    if (lcUtilizationPct !== undefined) {
      const variance = lcUtilizationPct - expLcUtil;
      addCheck({
        id: "TF-LC-UTIL-PROOF",
        kind: "TF_LC_EXPOSURE",
        sheetName: getRef("lcUtilizationPct")?.sheet ?? primarySheet,
        category: "Letters of Credit (LC) & Guarantees",
        title: "LC Sublimit Utilization Proof (Total LC Outstandings / LC Sublimit)",
        expectedValue: expLcUtil,
        actualValue: lcUtilizationPct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.25 ? "PASS" : "FAIL",
        detail: `LC Utilization = ${expLcUtil.toFixed(2)}% vs Reported ${lcUtilizationPct.toFixed(2)}%.`,
        refs: collectRefs("totalLcOutstandings", "lcSublimit", "lcUtilizationPct"),
      });
    }
    const isFail = expLcUtil > 100.05;
    const isWarn = !isFail && expLcUtil > 90.0;
    addCheck({
      id: "TF-LC-SUBLIMIT-GATE",
      kind: "TF_LC_EXPOSURE",
      sheetName: getRef("lcSublimit")?.sheet ?? primarySheet,
      category: "Letters of Credit (LC) & Guarantees",
      title: "LC Sublimit Compliance Gate (Total LCs <= 100% of LC Sublimit)",
      expectedValue: 100,
      actualValue: expLcUtil,
      variance: expLcUtil - 100,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `LC SUBLIMIT BREACH: Total LC Outstandings (${formatTradeFinMoney(effTotalLcs, currency)}) exceed LC Sublimit (${formatTradeFinMoney(lcSublimit, currency)}) at ${expLcUtil.toFixed(1)}%!`
        : isWarn
          ? `WATCH: LC Sublimit Utilization (${expLcUtil.toFixed(1)}%) exceeds 90% warning band.`
          : `PASS: LC Sublimit Utilization (${expLcUtil.toFixed(1)}%) is within authorized sublimit.`,
      refs: collectRefs("totalLcOutstandings", "lcSublimit"),
    });
  }

  let effFacUtilPct = facilityUtilizationPct;
  if (committedFacilityLimit !== undefined && committedFacilityLimit > 0 && (fundedAdvances !== undefined || effTotalLcs !== undefined)) {
    // RT148-05: Clamp negative components to 0 when summing exposure so negative LCs can NEVER mask an over-limit advance!
    const combinedExposure = Math.max(0, fundedAdvances ?? 0) + Math.max(0, effTotalLcs ?? 0);
    const expFacUtil = (combinedExposure / committedFacilityLimit) * 100;
    const advOnlyUtil = fundedAdvances !== undefined ? (Math.max(0, fundedAdvances) / committedFacilityLimit) * 100 : expFacUtil;
    effFacUtilPct = effFacUtilPct ?? expFacUtil;
    if (facilityUtilizationPct !== undefined) {
      const varianceComb = facilityUtilizationPct - expFacUtil;
      // RT148-09: Do NOT silently PASS when LCs > 0 are omitted from reported facility utilization; warn explicitly if it matches advances-only!
      const matchesComb = Math.abs(varianceComb) <= 0.25;
      const matchesAdvOnly = !matchesComb && (effTotalLcs ?? 0) > 0 && Math.abs(facilityUtilizationPct - advOnlyUtil) <= 0.25;
      addCheck({
        id: "TF-FACILITY-UTIL-PROOF",
        kind: "TF_LC_EXPOSURE",
        sheetName: getRef("facilityUtilizationPct")?.sheet ?? primarySheet,
        category: "Letters of Credit (LC) & Guarantees",
        title: "Trade Facility Utilization Proof ((Funded Advances + LCs) / Committed Limit)",
        expectedValue: expFacUtil,
        actualValue: facilityUtilizationPct,
        variance: varianceComb,
        unit: "PCT",
        currency,
        status: matchesComb ? "PASS" : matchesAdvOnly ? "WARNING" : "FAIL",
        detail: matchesAdvOnly
          ? `WATCH: Reported Facility Utilization (${facilityUtilizationPct.toFixed(2)}%) matches Funded Advances only (${advOnlyUtil.toFixed(2)}%) and omits ${formatTradeFinMoney(effTotalLcs, currency)} of LC exposure (combined ${expFacUtil.toFixed(2)}%).`
          : `Implied Combined Facility Utilization = ${expFacUtil.toFixed(2)}% vs Reported ${facilityUtilizationPct.toFixed(2)}%.`,
        refs: collectRefs("fundedAdvances", "totalLcOutstandings", "committedFacilityLimit", "facilityUtilizationPct"),
      });
    }
    if (combinedExposure > committedFacilityLimit + moneyTol) {
      addCheck({
        id: "TF-FACILITY-LIMIT-BREACH",
        kind: "TF_LC_EXPOSURE",
        sheetName: getRef("committedFacilityLimit")?.sheet ?? primarySheet,
        category: "Letters of Credit (LC) & Guarantees",
        title: "Combined Trade Credit Exposure vs Committed Facility Limit",
        expectedValue: committedFacilityLimit,
        actualValue: combinedExposure,
        variance: combinedExposure - committedFacilityLimit,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `FACILITY LIMIT BREACH: Funded Advances + LCs (${formatTradeFinMoney(combinedExposure, currency)}) exceed Committed Facility Limit (${formatTradeFinMoney(committedFacilityLimit, currency)})!`,
        refs: collectRefs("fundedAdvances", "totalLcOutstandings", "committedFacilityLimit"),
      });
    }
  }

  if (effTotalLcs !== undefined && effTotalLcs > 0 && lcFeeRatePct !== undefined && lcFeeRatePct >= 0 && annualLcFees !== undefined && annualLcFees >= 0) {
    const expFees = effTotalLcs * (lcFeeRatePct / 100);
    const variance = annualLcFees - expFees;
    // RT148-12: Scale tolerance to fee magnitude itself (never pool Gross AR scaleBase)!
    const feeTol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(expFees) * 0.02);
    if (annualLcFees > effTotalLcs) {
      warnings.push("Annual LC Fees exceed Total LC Outstandings — verify whether LC Fees are reported in actual units while the sheet banner is in millions.");
    }
    addCheck({
      id: "TF-LC-FEE-PROOF",
      kind: "TF_LC_EXPOSURE",
      sheetName: getRef("annualLcFees")?.sheet ?? primarySheet,
      category: "Letters of Credit (LC) & Guarantees",
      title: "Annualized LC Issuance & Confirmation Fee Proof",
      expectedValue: expFees,
      actualValue: annualLcFees,
      variance,
      unit: "MONEY",
      currency,
      status: Math.abs(variance) <= feeTol ? "PASS" : "FAIL",
      detail: `LC Outstandings × Fee Rate (${lcFeeRatePct.toFixed(2)}%) = ${formatTradeFinMoney(expFees, currency)} vs Reported ${formatTradeFinMoney(annualLcFees, currency)}.`,
      refs: collectRefs("totalLcOutstandings", "lcFeeRatePct", "annualLcFees"),
    });
  }

  // ── 3. FORFAITING, SUPPLY-CHAIN FINANCE (SCF) & DISCOUNT YIELD PROOFS ──
  // RT148-05: Non-positive & negative guards on Forfaiting and SCF balances
  if (forfaitingFaceValue !== undefined && forfaitingFaceValue <= 0) {
    addCheck({
      id: "TF-FORFAIT-FACE-NONPOS",
      kind: "TF_FORFAITING_YIELD",
      sheetName: getRef("forfaitingFaceValue")?.sheet ?? primarySheet,
      category: "Forfaiting & Supply-Chain Finance (SCF)",
      title: "Forfaiting Face Value Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: forfaitingFaceValue,
      variance: forfaitingFaceValue,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Forfaiting Face Value (${formatTradeFinMoney(forfaitingFaceValue, currency)}) is <= 0.`,
      refs: collectRefs("forfaitingFaceValue"),
    });
  }
  if (forfaitingDiscountRatePct !== undefined && forfaitingDiscountRatePct < 0) {
    addCheck({
      id: "TF-FORFAIT-RATE-NEG",
      kind: "TF_FORFAITING_YIELD",
      sheetName: getRef("forfaitingDiscountRatePct")?.sheet ?? primarySheet,
      category: "Forfaiting & Supply-Chain Finance (SCF)",
      title: "Forfaiting Discount Rate (%) Cannot Be Negative",
      expectedValue: 0,
      actualValue: forfaitingDiscountRatePct,
      variance: forfaitingDiscountRatePct,
      unit: "PCT",
      currency,
      status: "FAIL",
      detail: `Forfaiting Discount Rate (${forfaitingDiscountRatePct.toFixed(2)}%) is negative.`,
      refs: collectRefs("forfaitingDiscountRatePct"),
    });
  }
  if (forfaitingTenorDays !== undefined && forfaitingTenorDays <= 0) {
    addCheck({
      id: "TF-FORFAIT-TENOR-NONPOS",
      kind: "TF_FORFAITING_YIELD",
      sheetName: getRef("forfaitingTenorDays")?.sheet ?? primarySheet,
      category: "Forfaiting & Supply-Chain Finance (SCF)",
      title: "Forfaiting Tenor (Days) Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: forfaitingTenorDays,
      variance: forfaitingTenorDays,
      unit: "DAYS",
      currency,
      status: "FAIL",
      detail: `Forfaiting Tenor (${forfaitingTenorDays.toFixed(1)}d) is <= 0.`,
      refs: collectRefs("forfaitingTenorDays"),
    });
  }
  if (forfaitingNetProceeds !== undefined && forfaitingNetProceeds <= 0) {
    addCheck({
      id: "TF-FORFAIT-PROCEEDS-NONPOS",
      kind: "TF_FORFAITING_YIELD",
      sheetName: getRef("forfaitingNetProceeds")?.sheet ?? primarySheet,
      category: "Forfaiting & Supply-Chain Finance (SCF)",
      title: "Forfaiting Net Proceeds Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: forfaitingNetProceeds,
      variance: forfaitingNetProceeds,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Forfaiting Net Proceeds (${formatTradeFinMoney(forfaitingNetProceeds, currency)}) is <= 0.`,
      refs: collectRefs("forfaitingNetProceeds"),
    });
  }
  if (scfOutstandings !== undefined && scfOutstandings < 0) {
    addCheck({
      id: "TF-SCF-NEG",
      kind: "TF_FORFAITING_YIELD",
      sheetName: getRef("scfOutstandings")?.sheet ?? primarySheet,
      category: "Forfaiting & Supply-Chain Finance (SCF)",
      title: "SCF Program Outstandings Cannot Be Negative",
      expectedValue: 0,
      actualValue: scfOutstandings,
      variance: scfOutstandings,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `SCF Program Outstandings (${formatTradeFinMoney(scfOutstandings, currency)}) is negative.`,
      refs: collectRefs("scfOutstandings"),
    });
  }
  if (totalAccountsPayable !== undefined && totalAccountsPayable <= 0) {
    addCheck({
      id: "TF-AP-NONPOS",
      kind: "TF_FORFAITING_YIELD",
      sheetName: getRef("totalAccountsPayable")?.sheet ?? primarySheet,
      category: "Forfaiting & Supply-Chain Finance (SCF)",
      title: "Total Accounts Payable Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: totalAccountsPayable,
      variance: totalAccountsPayable,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Total Accounts Payable (${formatTradeFinMoney(totalAccountsPayable, currency)}) is <= 0.`,
      refs: collectRefs("totalAccountsPayable"),
    });
  }

  if (
    forfaitingFaceValue !== undefined &&
    forfaitingFaceValue > 0 &&
    forfaitingDiscountRatePct !== undefined &&
    forfaitingDiscountRatePct >= 0 &&
    forfaitingTenorDays !== undefined &&
    forfaitingTenorDays > 0 &&
    forfaitingDiscountCharge !== undefined
  ) {
    // RT148-04 + RT148-12: Compare Math.abs(forfaitingDiscountCharge) for outflow sign parity AND scale tolerance to discount magnitude!
    const discAbs = Math.abs(forfaitingDiscountCharge);
    const exp360 = forfaitingFaceValue * (forfaitingDiscountRatePct / 100) * (forfaitingTenorDays / 360);
    const exp365 = forfaitingFaceValue * (forfaitingDiscountRatePct / 100) * (forfaitingTenorDays / 365);
    const bestDisc = Math.abs(discAbs - exp365) < Math.abs(discAbs - exp360) ? exp365 : exp360;
    const variance = discAbs - bestDisc;
    const discTol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(bestDisc) * 0.01);
    addCheck({
      id: "TF-FORFAIT-DISCOUNT-PROOF",
      kind: "TF_FORFAITING_YIELD",
      sheetName: getRef("forfaitingDiscountCharge")?.sheet ?? primarySheet,
      category: "Forfaiting & Supply-Chain Finance (SCF)",
      title: "Forfaiting Discount Charge Proof (Face Value × Discount Rate % × Tenor / 360|365)",
      expectedValue: bestDisc,
      actualValue: discAbs,
      variance,
      unit: "MONEY",
      currency,
      status: Math.abs(variance) <= discTol ? "PASS" : "FAIL",
      detail: `Expected Discount Charge = ${formatTradeFinMoney(bestDisc, currency)} vs Reported ${formatTradeFinMoney(discAbs, currency)}.`,
      refs: collectRefs("forfaitingFaceValue", "forfaitingDiscountRatePct", "forfaitingTenorDays", "forfaitingDiscountCharge"),
    });
  }

  if (forfaitingFaceValue !== undefined && forfaitingFaceValue > 0 && forfaitingDiscountCharge !== undefined && forfaitingNetProceeds !== undefined) {
    const expProc = forfaitingFaceValue - Math.abs(forfaitingDiscountCharge) - Math.abs(forfaitingFees ?? 0);
    const variance = forfaitingNetProceeds - expProc;
    addCheck({
      id: "TF-FORFAIT-PROCEEDS-PROOF",
      kind: "TF_FORFAITING_YIELD",
      sheetName: getRef("forfaitingNetProceeds")?.sheet ?? primarySheet,
      category: "Forfaiting & Supply-Chain Finance (SCF)",
      title: "Forfaiting Net Proceeds Proof (Face Value − Discount Charge − Fees)",
      expectedValue: expProc,
      actualValue: forfaitingNetProceeds,
      variance,
      unit: "MONEY",
      currency,
      status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
      detail: `Expected Net Proceeds = ${formatTradeFinMoney(expProc, currency)} vs Reported ${formatTradeFinMoney(forfaitingNetProceeds, currency)}.`,
      refs: collectRefs("forfaitingFaceValue", "forfaitingDiscountCharge", "forfaitingFees", "forfaitingNetProceeds"),
    });
  }

  let effDiscYieldPct = effectiveDiscountYieldPct;
  if (
    forfaitingNetProceeds !== undefined &&
    forfaitingNetProceeds > 0 &&
    forfaitingDiscountCharge !== undefined &&
    forfaitingTenorDays !== undefined &&
    forfaitingTenorDays > 0
  ) {
    const totalCost = Math.abs(forfaitingDiscountCharge) + Math.abs(forfaitingFees ?? 0);
    const y360 = (totalCost / forfaitingNetProceeds) * (360 / forfaitingTenorDays) * 100;
    const y365 = (totalCost / forfaitingNetProceeds) * (365 / forfaitingTenorDays) * 100;
    const bestY =
      effectiveDiscountYieldPct !== undefined && Math.abs(effectiveDiscountYieldPct - y365) < Math.abs(effectiveDiscountYieldPct - y360) ? y365 : y360;
    effDiscYieldPct = effDiscYieldPct ?? bestY;
    if (effectiveDiscountYieldPct !== undefined) {
      const variance = effectiveDiscountYieldPct - bestY;
      addCheck({
        id: "TF-FORFAIT-YIELD-PROOF",
        kind: "TF_FORFAITING_YIELD",
        sheetName: getRef("effectiveDiscountYieldPct")?.sheet ?? primarySheet,
        category: "Forfaiting & Supply-Chain Finance (SCF)",
        title: "Effective Forfaiting Annualized Yield Proof ((Discount + Fees) / Net Proceeds × 360|365/Tenor)",
        expectedValue: bestY,
        actualValue: effectiveDiscountYieldPct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.25 ? "PASS" : "FAIL",
        detail: `Effective Annualized Yield = ${bestY.toFixed(2)}% vs Reported ${effectiveDiscountYieldPct.toFixed(2)}%.`,
        refs: collectRefs("forfaitingDiscountCharge", "forfaitingFees", "forfaitingNetProceeds", "forfaitingTenorDays", "effectiveDiscountYieldPct"),
      });
    }
  }

  let effScfToApPct = scfToApPct;
  let computedScfApPct: number | undefined;
  if (scfOutstandings !== undefined && scfOutstandings >= 0 && totalAccountsPayable !== undefined && totalAccountsPayable > 0) {
    const expScfAp = (scfOutstandings / totalAccountsPayable) * 100;
    computedScfApPct = expScfAp;
    effScfToApPct = effScfToApPct ?? expScfAp;
    if (scfToApPct !== undefined) {
      const variance = scfToApPct - expScfAp;
      addCheck({
        id: "TF-SCF-AP-PROOF",
        kind: "TF_FORFAITING_YIELD",
        sheetName: getRef("scfToApPct")?.sheet ?? primarySheet,
        category: "Forfaiting & Supply-Chain Finance (SCF)",
        title: "Supply-Chain Finance (SCF) Share of Accounts Payable Proof",
        expectedValue: expScfAp,
        actualValue: scfToApPct,
        variance,
        unit: "PCT",
        currency,
        status: Math.abs(variance) <= 0.25 ? "PASS" : "FAIL",
        detail: `SCF Outstandings / Total AP = ${expScfAp.toFixed(2)}% vs Reported ${scfToApPct.toFixed(2)}%.`,
        refs: collectRefs("scfOutstandings", "totalAccountsPayable", "scfToApPct"),
      });
    }
  }
  const gateScfApPct =
    effScfToApPct !== undefined && computedScfApPct !== undefined
      ? effScfToApPct < 0
        ? effScfToApPct
        : Math.max(effScfToApPct, computedScfApPct)
      : effScfToApPct;
  if (gateScfApPct !== undefined) {
    const isFail = gateScfApPct > 60.0 || gateScfApPct < 0;
    const isWarn = !isFail && gateScfApPct > maxScfApPct;
    const effCap = gateScfApPct > 60.0 ? Math.min(maxScfApPct, 60.0) : gateScfApPct < 0 ? 0 : maxScfApPct;
    addCheck({
      id: "TF-SCF-AP-GATE",
      kind: "TF_FORFAITING_YIELD",
      sheetName: getRef("scfToApPct")?.sheet ?? getRef("scfOutstandings")?.sheet ?? primarySheet,
      category: "Forfaiting & Supply-Chain Finance (SCF)",
      title: `SCF Debt-Reclassification Reliance Gate (<= ${maxScfApPct.toFixed(0)}% of AP, FAIL > 60%)`,
      expectedValue: effCap,
      actualValue: gateScfApPct,
      variance: gateScfApPct - effCap,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `SCF CONCENTRATION BREACH: Reverse-Factoring SCF represents ${gateScfApPct.toFixed(1)}% of Total AP (> 60% ASC 405-50 debt-reclassification trigger)!`
        : isWarn
          ? `WATCH: SCF Outstandings (${gateScfApPct.toFixed(1)}% of AP) exceed ${maxScfApPct.toFixed(0)}% disclosure watch.`
          : `PASS: SCF Program share of AP (${gateScfApPct.toFixed(1)}%) stays within <= ${maxScfApPct.toFixed(0)}% policy band.`,
      refs: collectRefs("scfToApPct", "scfOutstandings", "totalAccountsPayable"),
    });
  }
  if (scfTenorDays !== undefined) {
    const isFail = scfTenorDays > 180 || scfTenorDays < 0;
    const isWarn = !isFail && scfTenorDays > maxScfTenorDays;
    const effCap = scfTenorDays > 180 ? Math.min(maxScfTenorDays, 180) : scfTenorDays < 0 ? 0 : maxScfTenorDays;
    addCheck({
      id: "TF-SCF-TENOR-GATE",
      kind: "TF_FORFAITING_YIELD",
      sheetName: getRef("scfTenorDays")?.sheet ?? primarySheet,
      category: "Forfaiting & Supply-Chain Finance (SCF)",
      title: `SCF Payables Tenor Gate (<= ${maxScfTenorDays.toFixed(0)}d, FAIL > 180d Debt Reclass)`,
      expectedValue: effCap,
      actualValue: scfTenorDays,
      variance: scfTenorDays - effCap,
      unit: "DAYS",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `SCF TENOR BREACH: Reverse-Factoring payment tenor (${scfTenorDays.toFixed(0)} days) exceeds 180-day trade-payable boundary!`
        : isWarn
          ? `WATCH: SCF Payables Tenor (${scfTenorDays.toFixed(0)} days) exceeds ${maxScfTenorDays.toFixed(0)}-day rating-agency watch.`
          : `PASS: SCF Payables Tenor (${scfTenorDays.toFixed(0)} days) stays within <= ${maxScfTenorDays.toFixed(0)} days.`,
      refs: collectRefs("scfTenorDays"),
    });
  }

  // ── 4. OBLIGOR CONCENTRATION & CREDIT INSURANCE SCHEDULE ──
  let bookTotalGross: number | undefined;
  let bookTotalEligible: number | undefined;
  let bookTotalInsuredLimit: number | undefined;
  let maxObligorConcPct: number | undefined;

  if (obligors.length > 0) {
    const seen = new Set<string>();
    const dupes: string[] = [];
    const dupeRefs: TradeFinCellRef[] = [];
    const tableIds = new Set<number>();
    const primaryTableIdx = obligors[0]?.tableIdx ?? 0;
    let sumGross = 0;
    let sumElig = 0;
    let sumIns = 0;
    let hasGross = false;
    let hasElig = false;
    let hasIns = false;

    for (let i = 0; i < obligors.length; i++) {
      const row = obligors[i]!;
      const rSheet = row.refs?.grossReceivables?.sheet ?? row.refs?.eligibleReceivables?.sheet ?? primarySheet;
      const tIdx = row.tableIdx ?? 0;
      tableIds.add(tIdx);
      const key = `${rSheet.toLowerCase()}#${tIdx}:${row.obligorName.toLowerCase().replace(/\s+/g, " ")}`;
      if (seen.has(key)) {
        dupes.push(row.obligorName);
        const rr = row.refs?.grossReceivables ?? row.refs?.eligibleReceivables;
        if (rr) dupeRefs.push(rr);
      }
      seen.add(key);

      if (row.grossReceivables !== undefined && row.grossReceivables < 0) {
        addCheck({
          id: `TF-OBL-NEG-GROSS-${i + 1}`,
          kind: "TF_OBLIGOR_BOOK",
          sheetName: rSheet,
          category: "Obligor Concentration & Credit Insurance",
          title: `Obligor "${row.obligorName}" Gross Receivables Cannot Be Negative`,
          expectedValue: 0,
          actualValue: row.grossReceivables,
          variance: row.grossReceivables,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `"${row.obligorName}" Gross Receivables (${formatTradeFinMoney(row.grossReceivables, currency)}) is negative.`,
          refs: row.refs?.grossReceivables ? [row.refs.grossReceivables] : [],
        });
      }
      // RT148-05 + RT148-17: Strict non-negativity on obligor eligible AR, credit insurance limit, concentration & DPD, plus >90 DPD watch!
      if (row.eligibleReceivables !== undefined && row.eligibleReceivables < 0) {
        addCheck({
          id: `TF-OBL-NEG-ELIG-${i + 1}`,
          kind: "TF_OBLIGOR_BOOK",
          sheetName: rSheet,
          category: "Obligor Concentration & Credit Insurance",
          title: `Obligor "${row.obligorName}" Eligible Receivables Cannot Be Negative`,
          expectedValue: 0,
          actualValue: row.eligibleReceivables,
          variance: row.eligibleReceivables,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `"${row.obligorName}" Eligible Receivables (${formatTradeFinMoney(row.eligibleReceivables, currency)}) is negative.`,
          refs: row.refs?.eligibleReceivables ? [row.refs.eligibleReceivables] : [],
        });
      }
      if (row.creditInsuranceLimit !== undefined && row.creditInsuranceLimit < 0) {
        addCheck({
          id: `TF-OBL-NEG-INS-${i + 1}`,
          kind: "TF_OBLIGOR_BOOK",
          sheetName: rSheet,
          category: "Obligor Concentration & Credit Insurance",
          title: `Obligor "${row.obligorName}" Credit Insurance Limit Cannot Be Negative`,
          expectedValue: 0,
          actualValue: row.creditInsuranceLimit,
          variance: row.creditInsuranceLimit,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `"${row.obligorName}" Credit Insurance Limit (${formatTradeFinMoney(row.creditInsuranceLimit, currency)}) is negative.`,
          refs: row.refs?.creditInsuranceLimit ? [row.refs.creditInsuranceLimit] : [],
        });
      }
      if (row.concentrationPct !== undefined && row.concentrationPct < 0) {
        addCheck({
          id: `TF-OBL-NEG-CONC-${i + 1}`,
          kind: "TF_OBLIGOR_BOOK",
          sheetName: rSheet,
          category: "Obligor Concentration & Credit Insurance",
          title: `Obligor "${row.obligorName}" Concentration (%) Cannot Be Negative`,
          expectedValue: 0,
          actualValue: row.concentrationPct,
          variance: row.concentrationPct,
          unit: "PCT",
          currency,
          status: "FAIL",
          detail: `"${row.obligorName}" Concentration (${row.concentrationPct.toFixed(2)}%) is negative.`,
          refs: row.refs?.concentrationPct ? [row.refs.concentrationPct] : [],
        });
      }
      if (row.daysPastDue !== undefined && row.daysPastDue < 0) {
        addCheck({
          id: `TF-OBL-NEG-DPD-${i + 1}`,
          kind: "TF_OBLIGOR_BOOK",
          sheetName: rSheet,
          category: "Obligor Concentration & Credit Insurance",
          title: `Obligor "${row.obligorName}" Days Past Due Cannot Be Negative`,
          expectedValue: 0,
          actualValue: row.daysPastDue,
          variance: row.daysPastDue,
          unit: "DAYS",
          currency,
          status: "FAIL",
          detail: `"${row.obligorName}" Days Past Due (${row.daysPastDue.toFixed(0)}d) is negative.`,
          refs: row.refs?.daysPastDue ? [row.refs.daysPastDue] : [],
        });
      } else if (row.daysPastDue !== undefined && row.daysPastDue > 90 && (row.eligibleReceivables ?? 0) > 0) {
        addCheck({
          id: `TF-OBL-DPD-WATCH-${i + 1}`,
          kind: "TF_OBLIGOR_BOOK",
          sheetName: rSheet,
          category: "Obligor Concentration & Credit Insurance",
          title: `Past-Due Eligibility Watch (> 90 DPD) — "${row.obligorName}"`,
          expectedValue: 90,
          actualValue: row.daysPastDue,
          variance: row.daysPastDue - 90,
          unit: "DAYS",
          currency,
          status: "WARNING",
          detail: `WATCH: "${row.obligorName}" carries ${formatTradeFinMoney(row.eligibleReceivables, currency)} Eligible AR at ${row.daysPastDue.toFixed(0)} DPD (> 90-day standard ineligibility cutoff).`,
          refs: [row.refs?.daysPastDue, row.refs?.eligibleReceivables].filter((r): r is TradeFinCellRef => r !== undefined),
        });
      }
      if (row.eligibleReceivables !== undefined && row.grossReceivables !== undefined && row.eligibleReceivables > row.grossReceivables + moneyTol) {
        addCheck({
          id: `TF-OBL-ELIG-GT-GROSS-${i + 1}`,
          kind: "TF_OBLIGOR_BOOK",
          sheetName: rSheet,
          category: "Obligor Concentration & Credit Insurance",
          title: `Obligor "${row.obligorName}" Eligible AR Exceeds Gross AR`,
          expectedValue: row.grossReceivables,
          actualValue: row.eligibleReceivables,
          variance: row.eligibleReceivables - row.grossReceivables,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `"${row.obligorName}" Eligible AR (${formatTradeFinMoney(row.eligibleReceivables, currency)}) exceeds Gross AR (${formatTradeFinMoney(row.grossReceivables, currency)})!`,
          refs: [row.refs?.eligibleReceivables, row.refs?.grossReceivables].filter((r): r is TradeFinCellRef => r !== undefined),
        });
      }
      if (row.eligibleReceivables !== undefined && row.creditInsuranceLimit !== undefined && row.creditInsuranceLimit >= 0 && row.eligibleReceivables > row.creditInsuranceLimit + moneyTol) {
        addCheck({
          id: `TF-OBL-UNINSURED-${i + 1}`,
          kind: "TF_OBLIGOR_BOOK",
          sheetName: rSheet,
          category: "Obligor Concentration & Credit Insurance",
          title: `Trade Credit Insurance Excess — "${row.obligorName}"`,
          expectedValue: row.creditInsuranceLimit,
          actualValue: row.eligibleReceivables,
          variance: row.eligibleReceivables - row.creditInsuranceLimit,
          unit: "MONEY",
          currency,
          status: "WARNING",
          detail: `WATCH: "${row.obligorName}" Eligible Exposure (${formatTradeFinMoney(row.eligibleReceivables, currency)}) exceeds Credit Insurance Limit (${formatTradeFinMoney(row.creditInsuranceLimit, currency)}) by ${formatTradeFinMoney(row.eligibleReceivables - row.creditInsuranceLimit, currency)}.`,
          refs: [row.refs?.eligibleReceivables, row.refs?.creditInsuranceLimit].filter((r): r is TradeFinCellRef => r !== undefined),
        });
      }

      if (tIdx === primaryTableIdx) {
        if (row.grossReceivables !== undefined) { sumGross += row.grossReceivables; hasGross = true; }
        if (row.eligibleReceivables !== undefined) { sumElig += row.eligibleReceivables; hasElig = true; }
        if (row.creditInsuranceLimit !== undefined) { sumIns += row.creditInsuranceLimit; hasIns = true; }
      }
    }

    // RT148-17: Run concentration ceiling gate per obligor table with exact breaching obligor ref + per-row concentration proof!
    const groupedTables = new Map<number, TradeFinObligorRow[]>();
    for (const row of obligors) {
      const k = row.tableIdx ?? 0;
      const arr = groupedTables.get(k) ?? [];
      arr.push(row);
      groupedTables.set(k, arr);
    }
    let tblSeq = 0;
    for (const [tKey, tRows] of groupedTables.entries()) {
      tblSeq++;
      const tSumGross = tRows.reduce((a, r) => a + (r.grossReceivables ?? 0), 0);
      const tSumElig = tRows.reduce((a, r) => a + (r.eligibleReceivables ?? 0), 0);
      const denom = tSumGross > 0 ? tSumGross : tSumElig;
      let maxRow: TradeFinObligorRow | undefined;
      let maxPct: number | undefined;
      for (const row of tRows) {
        const baseVal = tSumGross > 0 ? row.grossReceivables : row.eligibleReceivables;
        const impliedPct = denom > 0 && baseVal !== undefined && baseVal >= 0 ? (baseVal / denom) * 100 : undefined;
        if (row.concentrationPct !== undefined && impliedPct !== undefined && Math.abs(row.concentrationPct - impliedPct) > 0.75) {
          addCheck({
            id: `TF-OBL-CONC-PROOF-${tblSeq}-${row.row}`,
            kind: "TF_OBLIGOR_BOOK",
            sheetName: row.refs?.concentrationPct?.sheet ?? row.refs?.grossReceivables?.sheet ?? primarySheet,
            category: "Obligor Concentration & Credit Insurance",
            title: `Obligor "${row.obligorName}" Concentration % Proof`,
            expectedValue: impliedPct,
            actualValue: row.concentrationPct,
            variance: row.concentrationPct - impliedPct,
            unit: "PCT",
            currency,
            status: "FAIL",
            detail: `"${row.obligorName}" implied share = ${impliedPct.toFixed(2)}% vs Reported ${row.concentrationPct.toFixed(2)}%.`,
            refs: [row.refs?.concentrationPct, row.refs?.grossReceivables, row.refs?.eligibleReceivables].filter((r): r is TradeFinCellRef => r !== undefined),
          });
        }
        const effPct =
          row.concentrationPct !== undefined && impliedPct !== undefined
            ? Math.max(row.concentrationPct, impliedPct)
            : (row.concentrationPct ?? impliedPct);
        if (effPct !== undefined && (maxPct === undefined || effPct > maxPct)) {
          maxPct = effPct;
          maxRow = row;
        }
      }
      if (tKey === primaryTableIdx && maxPct !== undefined) maxObligorConcPct = maxPct;
      if (maxPct !== undefined) {
        const isFail = maxPct > 30.0;
        const isWarn = !isFail && maxPct > maxSingleObligorPct;
        const effCap = isFail ? Math.min(maxSingleObligorPct, 30.0) : maxSingleObligorPct;
        const idSuf = groupedTables.size > 1 ? `-${tblSeq}` : "";
        const topRef = maxRow?.refs?.concentrationPct ?? maxRow?.refs?.grossReceivables ?? maxRow?.refs?.eligibleReceivables;
        addCheck({
          id: `TF-OBL-CONC-GATE${idSuf}`,
          kind: "TF_OBLIGOR_BOOK",
          sheetName: topRef?.sheet ?? primarySheet,
          category: "Obligor Concentration & Credit Insurance",
          title: `Single-Obligor Concentration Cap (<= ${maxSingleObligorPct.toFixed(1)}%, FAIL > 30.0%)${groupedTables.size > 1 ? ` (Schedule ${tblSeq})` : ""}`,
          expectedValue: effCap,
          actualValue: maxPct,
          variance: maxPct - effCap,
          unit: "PCT",
          currency,
          status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
          detail: isFail
            ? `CONCENTRATION BREACH: Largest obligor (${maxRow?.obligorName ?? "Top"}) represents ${maxPct.toFixed(1)}% of pool (> 30.0% hard cap)!`
            : isWarn
              ? `WATCH: Largest obligor (${maxRow?.obligorName ?? "Top"}) concentration (${maxPct.toFixed(1)}%) exceeds ${maxSingleObligorPct.toFixed(1)}% policy cap.`
              : `PASS: Max single-obligor concentration (${maxPct.toFixed(1)}%) stays within <= ${maxSingleObligorPct.toFixed(1)}% cap.`,
          refs: topRef ? [topRef] : [],
        });
      }
    }

    if (tableIds.size > 1) {
      warnings.push(`Detected ${tableIds.size} separate obligor schedules; headline totals reflect the primary schedule only.`);
    }
    if (dupes.length > 0) {
      addCheck({
        id: "TF-OBL-DUPES",
        kind: "TF_OBLIGOR_BOOK",
        sheetName: dupeRefs[0]?.sheet ?? primarySheet,
        category: "Obligor Concentration & Credit Insurance",
        title: "Duplicate Obligor Names Detected",
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Duplicate obligor entries (${dupes.join(", ")}) risk double-counting receivables borrowing base & concentration.`,
        refs: dupeRefs,
      });
    }

    if (hasGross) bookTotalGross = sumGross;
    if (hasElig) bookTotalEligible = sumElig;
    if (hasIns) bookTotalInsuredLimit = sumIns;

    for (let ti = 0; ti < obligorFootings.length; ti++) {
      const of = obligorFootings[ti]!;
      const slice = obligors.slice(of.start, of.end);
      const idSuf = obligorFootings.length > 1 ? `-${ti + 1}` : "";
      if (of.grossReceivables) {
        const sG = slice.reduce((a, r) => a + (r.grossReceivables ?? 0), 0);
        const variance = sG - of.grossReceivables.value;
        const gTol = hasExplicitMat ? moneyTol : Math.max(1e-3, Math.max(Math.abs(sG), Math.abs(of.grossReceivables.value)) * 0.001);
        addCheck({
          id: `TF-OBL-FOOT-GROSS${idSuf}`,
          kind: "TF_OBLIGOR_BOOK",
          sheetName: of.grossReceivables.ref.sheet,
          category: "Obligor Concentration & Credit Insurance",
          title: `Obligor Schedule Gross Receivables Footing${obligorFootings.length > 1 ? ` (${of.sheet})` : ""}`,
          expectedValue: sG,
          actualValue: of.grossReceivables.value,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= gTol ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} obligors (${formatTradeFinMoney(sG, currency)}) vs Reported Total (${formatTradeFinMoney(of.grossReceivables.value, currency)}).`,
          refs: [of.grossReceivables.ref],
        });
      }
      if (of.eligibleReceivables) {
        const sE = slice.reduce((a, r) => a + (r.eligibleReceivables ?? 0), 0);
        const variance = sE - of.eligibleReceivables.value;
        const eTol = hasExplicitMat ? moneyTol : Math.max(1e-3, Math.max(Math.abs(sE), Math.abs(of.eligibleReceivables.value)) * 0.001);
        addCheck({
          id: `TF-OBL-FOOT-ELIG${idSuf}`,
          kind: "TF_OBLIGOR_BOOK",
          sheetName: of.eligibleReceivables.ref.sheet,
          category: "Obligor Concentration & Credit Insurance",
          title: `Obligor Schedule Eligible Receivables Footing${obligorFootings.length > 1 ? ` (${of.sheet})` : ""}`,
          expectedValue: sE,
          actualValue: of.eligibleReceivables.value,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= eTol ? "PASS" : "FAIL",
          detail: `Sum of eligible obligors (${formatTradeFinMoney(sE, currency)}) vs Reported Total (${formatTradeFinMoney(of.eligibleReceivables.value, currency)}).`,
          refs: [of.eligibleReceivables.ref],
        });
      }
      if (of.creditInsuranceLimit && slice.some((r) => r.creditInsuranceLimit !== undefined)) {
        const sI = slice.reduce((a, r) => a + (r.creditInsuranceLimit ?? 0), 0);
        const variance = sI - of.creditInsuranceLimit.value;
        const iTol = hasExplicitMat ? moneyTol : Math.max(1e-3, Math.max(Math.abs(sI), Math.abs(of.creditInsuranceLimit.value)) * 0.001);
        addCheck({
          id: `TF-OBL-FOOT-INS${idSuf}`,
          kind: "TF_OBLIGOR_BOOK",
          sheetName: of.creditInsuranceLimit.ref.sheet,
          category: "Obligor Concentration & Credit Insurance",
          title: `Obligor Schedule Credit Insurance Limit Footing${obligorFootings.length > 1 ? ` (${of.sheet})` : ""}`,
          expectedValue: sI,
          actualValue: of.creditInsuranceLimit.value,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= iTol ? "PASS" : "FAIL",
          detail: `Sum of obligor credit insurance limits (${formatTradeFinMoney(sI, currency)}) vs Reported Total (${formatTradeFinMoney(of.creditInsuranceLimit.value, currency)}).`,
          refs: [of.creditInsuranceLimit.ref],
        });
      }
      if (of.concentrationPct) {
        const sC = slice.reduce((a, r) => a + (r.concentrationPct ?? 0), 0);
        const variance = sC - of.concentrationPct.value;
        addCheck({
          id: `TF-OBL-FOOT-CONC${idSuf}`,
          kind: "TF_OBLIGOR_BOOK",
          sheetName: of.concentrationPct.ref.sheet,
          category: "Obligor Concentration & Credit Insurance",
          title: `Obligor Schedule Concentration Footing (= 100%)${obligorFootings.length > 1 ? ` (${of.sheet})` : ""}`,
          expectedValue: sC,
          actualValue: of.concentrationPct.value,
          variance,
          unit: "PCT",
          currency,
          status: Math.abs(variance) <= 0.5 && Math.abs(sC - 100) <= 1.0 ? "PASS" : "FAIL",
          detail: `Sum of concentrations (${sC.toFixed(2)}%) vs Reported Total (${of.concentrationPct.value.toFixed(2)}%).`,
          refs: [of.concentrationPct.ref],
        });
      }
    }

    if (tableIds.size === 1 && hasGross && grossReceivables !== undefined) {
      const variance = sumGross - grossReceivables;
      addCheck({
        id: "TF-OBL-TO-GROSS",
        kind: "TF_OBLIGOR_BOOK",
        sheetName: getRef("grossReceivables")?.sheet ?? primarySheet,
        category: "Obligor Concentration & Credit Insurance",
        title: "Obligor Book Reconciliation to Headline Gross Receivables",
        expectedValue: grossReceivables,
        actualValue: sumGross,
        variance,
        unit: "MONEY",
        currency,
        status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
        detail: `Obligor Book Gross (${formatTradeFinMoney(sumGross, currency)}) vs Headline Gross AR (${formatTradeFinMoney(grossReceivables, currency)}).`,
        refs: collectRefs("grossReceivables"),
      });
    }
    if (tableIds.size === 1 && hasElig && eligibleReceivables !== undefined) {
      const variance = sumElig - eligibleReceivables;
      addCheck({
        id: "TF-OBL-TO-ELIG",
        kind: "TF_OBLIGOR_BOOK",
        sheetName: getRef("eligibleReceivables")?.sheet ?? primarySheet,
        category: "Obligor Concentration & Credit Insurance",
        title: "Obligor Book Reconciliation to Headline Eligible Receivables",
        expectedValue: eligibleReceivables,
        actualValue: sumElig,
        variance,
        unit: "MONEY",
        currency,
        status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
        detail: `Obligor Book Eligible (${formatTradeFinMoney(sumElig, currency)}) vs Headline Eligible AR (${formatTradeFinMoney(eligibleReceivables, currency)}).`,
        refs: collectRefs("eligibleReceivables"),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const totalChecks = checks.length;

  if (totalChecks === 0) {
    if (warnings.length === 0) {
      warnings.push("Insufficient verifiable Trade Finance / Factoring / LC / Forfaiting proofs detected (0 checks evaluated).");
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
        obligorCount: 0,
        tradeFinScore: 0,
        tradeFinGrade: "F",
      },
      checks: [],
      obligors: [],
      warnings,
    };
  }

  const failPenalty = failCount * Math.max(12, Math.round(65 / Math.max(totalChecks, 1)));
  const warnPenalty = warningCount * 4;
  let tradeFinScore = Math.max(0, Math.min(100, 100 - failPenalty - warnPenalty));
  // RT148-14: Any deterministic accounting/bound/negative/reconciliation FAIL caps grade at <= 55 (D/F)!
  const hasCritical = checks.some(
    (c) =>
      c.status === "FAIL" &&
      (c.kind === "TF_EVAL_ERROR" ||
        c.id.endsWith("-GATE") ||
        c.id.endsWith("-BREACH") ||
        c.id.endsWith("-NEG") ||
        c.id.endsWith("-NONPOS") ||
        c.id.endsWith("-BOUNDS") ||
        c.id.endsWith("-PROOF") ||
        c.id === "TF-ELIGIBILITY-BRIDGE" ||
        c.id === "TF-OBL-DUPES" ||
        c.id === "TF-OBL-TO-GROSS" ||
        c.id === "TF-OBL-TO-ELIG" ||
        c.id.startsWith("TF-OBL-CONC-GATE") ||
        c.id.startsWith("TF-OBL-CONC-PROOF") ||
        c.id.startsWith("TF-OBL-NEG-") ||
        c.id.startsWith("TF-OBL-ELIG-GT-GROSS-") ||
        c.id.startsWith("TF-OBL-FOOT-")),
  );
  if (hasCritical) tradeFinScore = Math.min(tradeFinScore, 55);

  const tradeFinGrade: TradeFinanceMetrics["tradeFinGrade"] =
    tradeFinScore >= 95 ? "A+" : tradeFinScore >= 88 ? "A" : tradeFinScore >= 80 ? "B+" : tradeFinScore >= 70 ? "B" : tradeFinScore >= 58 ? "C" : tradeFinScore >= 45 ? "D" : "F";
  const overallStatus: TradeFinanceAuditReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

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
      grossReceivables,
      ineligibleReceivables,
      eligibleReceivables,
      grossBilledSales,
      dilutionAmount,
      dilutionRatePct: effDilutionPct,
      baseAdvanceRatePct,
      dilutionReservePct,
      netAdvanceRatePct: effNetAdvPct,
      reservesHoldbacks,
      netBorrowingBase: effBorrowingBase,
      fundedAdvances,
      committedFacilityLimit,
      facilityUtilizationPct: effFacUtilPct,
      sightLcs,
      usanceLcs,
      standbyLcs,
      totalLcOutstandings: effTotalLcs,
      lcSublimit,
      lcUtilizationPct: effLcUtilPct,
      lcFeeRatePct,
      annualLcFees,
      forfaitingFaceValue,
      forfaitingDiscountRatePct,
      forfaitingTenorDays,
      forfaitingDiscountCharge,
      forfaitingFees,
      forfaitingNetProceeds,
      effectiveDiscountYieldPct: effDiscYieldPct,
      scfOutstandings,
      totalAccountsPayable,
      scfToApPct: effScfToApPct,
      scfTenorDays,
      obligorCount: obligors.length,
      bookTotalGross,
      bookTotalEligible,
      bookTotalInsuredLimit,
      maxObligorConcentrationPct: maxObligorConcPct,
      tradeFinScore,
      tradeFinGrade,
    },
    checks,
    obligors,
    warnings,
  };
}

function escMdInline(s: string | undefined): string {
  return String(s ?? "")
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/`/g, "'")
    .replace(/[<>]/g, "")
    .replace(/([[\]|])/g, "\\$1")
    .replace(/\s+/g, " ")
    .trim();
}

export function renderTradeFinanceMarkdown(
  report: TradeFinanceAuditReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const fm = (v?: number) => formatTradeFinMoney(v, m.currency);
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fd = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(0)}d` : "—");

  const lines: string[] = [
    `# Crossfoot Institutional Trade Finance, Factoring, LC & Forfaiting Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${escMdInline(report.version)} (Enterprise Super-Engine #36 · 1,710 Canonical Functions!)`,
    `- **Source:** \`${escMdInline(report.sourceName)}\` (${report.sourceKind.toUpperCase()})`,
    ...(engagement?.clientName ? [`- **Borrower / Program:** ${escMdInline(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Period:** ${escMdInline(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${escMdInline(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${escMdInline(engagement.reviewer)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.tradeFinScore}/100 (${m.tradeFinGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive Trade Finance, Receivables Borrowing Base, LC & SCF Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| Gross AR / Ineligible AR / Eligible AR | ${fm(m.grossReceivables)} / ${fm(m.ineligibleReceivables)} / ${fm(m.eligibleReceivables)} |`,
    `| Dilution Rate / Net Advance Rate / Borrowing Base | ${fp(m.dilutionRatePct)} / ${fp(m.netAdvanceRatePct)} / ${fm(m.netBorrowingBase)} |`,
    `| Funded Advances / Committed Limit / Utilization | ${fm(m.fundedAdvances)} / ${fm(m.committedFacilityLimit)} / ${fp(m.facilityUtilizationPct)} |`,
    `| Total LCs (Sight / Usance / SBLC) & LC Utilization | ${fm(m.totalLcOutstandings)} (${fm(m.sightLcs)} / ${fm(m.usanceLcs)} / ${fm(m.standbyLcs)}) · ${fp(m.lcUtilizationPct)} |`,
    `| Forfaiting Face / Net Proceeds / Effective Yield | ${fm(m.forfaitingFaceValue)} / ${fm(m.forfaitingNetProceeds)} / ${fp(m.effectiveDiscountYieldPct)} |`,
    `| SCF Outstandings / % of AP / SCF Tenor | ${fm(m.scfOutstandings)} / ${fp(m.scfToApPct)} / ${fd(m.scfTenorDays)} |`,
    "",
  ];

  if (report.obligors.length > 0) {
    lines.push("## Obligor Concentration & Trade Credit Insurance Schedule", "");
    lines.push("| Obligor / Buyer | Country | Gross AR | Eligible AR | Insured Limit | Concentration (%) |");
    lines.push("|---|---|---:|---:|---:|---:|");
    for (const r of report.obligors) {
      lines.push(
        `| ${escMdInline(r.obligorName)} | ${escMdInline(r.country ?? "—")} | ${fm(r.grossReceivables)} | ${fm(r.eligibleReceivables)} | ${fm(r.creditInsuranceLimit)} | ${fp(r.concentrationPct)} |`,
      );
    }
    lines.push(
      `| **Total** | — | **${fm(m.bookTotalGross)}** | **${fm(m.bookTotalEligible)}** | **${fm(m.bookTotalInsuredLimit)}** | — |`,
      "",
    );
  }

  lines.push("## Deterministic Trade Finance, LC, Forfaiting & Concentration Proofs", "");
  lines.push("| ID | Status | Category | Check | Detail |");
  lines.push("|---|---|---|---|---|");
  for (const c of report.checks) {
    lines.push(`| ${escMdInline(c.id)} | **${c.status}** | ${escMdInline(c.category)} | ${escMdInline(c.title)} | ${escMdInline(c.detail)} |`);
  }

  if (report.warnings.length > 0) {
    lines.push("", "## Scope Notes & Warnings", "");
    for (const w of report.warnings) lines.push(`- ${escMdInline(w)}`);
  }

  lines.push(
    "",
    "---",
    "*Automated deterministic tie-out by Crossfoot (100% local, zero-upload). Not legal, credit, or accounting advice.*",
  );
  return lines.join("\n");
}
