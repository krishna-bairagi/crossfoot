/**
 * Crossfoot v15.4.0 — Enterprise Platform Super-Engine #32 (1,670 CANONICAL FUNCTIONS!):
 * Institutional Insurance Asset-Liability Management (ALM), Key Rate Duration (KRD) Gap,
 * Redington Convexity Surplus Immunization, Cash-Flow Testing (CFT) & NAIC RBC / Solvency II Stress Engine
 *
 * Deterministic, zero-upload verification of Life, Annuity & P&C Insurer ALM Valuation Models,
 * Key Rate Duration Profiles, Statutory Capital Adequacy & Interest-Rate Shock Testing:
 *  1. Statutory Surplus & Asset-to-Liability Solvency Proofs:
 *     Statutory Surplus = Invested Assets − Policyholder Liabilities;
 *     Asset-to-Liability Coverage (%) = Invested Assets / Liabilities × 100 (Watch < 105%, FAIL < 100%);
 *     Surplus-to-Liabilities Ratio (%) = Surplus / Liabilities × 100
 *  2. Modified Duration Gap, Surplus DV01 & Redington Convexity Immunization Proofs:
 *     Surplus-Weighted Duration Gap = D_A − (L/A)·D_L (and simple D_A − D_L tolerance);
 *     Asset DV01 ≈ A·D_A / 10,000, Liability DV01 ≈ L·D_L / 10,000, Net Surplus DV01 = Asset DV01 − Liability DV01;
 *     Net Convexity Gap = C_A − (L/A)·C_L (Redington Immunization Gate: positive convexity surplus!)
 *  3. Interest-Rate Shock (±100 bps) & Investment Yield Spread Compression Proofs:
 *     ΔSurplus(Δy) = (−D_A·A + D_L·L)·Δy + 0.5·(C_A·A − C_L·L)·(Δy)²;
 *     Post-Shock Surplus Solvency Gate (Watch > 25% surplus drawdown, FAIL if post-shock surplus <= 0);
 *     Portfolio Book Yield vs Credited Guarantee Rate Spread (bps) = (Yield − Credited) × 100
 *  4. Regulatory Capital & Cash-Flow Testing (CFT) Liquidity Gates:
 *     NAIC RBC Ratio (%) = Total Adjusted Capital / ACL RBC × 100 (Watch < 300%, FAIL < 200% CAL);
 *     Solvency II SCR Ratio (%) = Eligible Own Funds / SCR × 100 (Watch < 150%, FAIL < 100%);
 *     CFT 12M Liquidity Coverage (%) = Liquid Assets / 12M Net Cash Outflows × 100
 *  5. Key Rate Duration (KRD) Tenor Bucket Schedule (2Y / 5Y / 10Y / 20Y / 30Y):
 *     Per-Bucket KRD Gap Footing, Asset KRD Sum ≈ Total Asset Duration,
 *     Liability KRD Sum ≈ Total Liability Duration, Duplicate Bucket Guard & Max Bucket Mismatch Gate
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

export interface AlmCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type AlmCheckKind =
  | "ALM_EVAL_ERROR"
  | "ALM_SURPLUS_SOLVENCY"
  | "ALM_DURATION_CONVEXITY"
  | "ALM_SHOCK_SPREAD"
  | "ALM_CAPITAL_CFT"
  | "ALM_KRD_SCHEDULE";

export interface AlmAuditCheck {
  id: string;
  kind: AlmCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "BPS" | "YRS" | "CONV";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: AlmCellRef[];
}

export interface AlmKrdBucketRow {
  tenor: string;
  row: number;
  tableIdx?: number;
  assetKrd?: number;
  liabilityKrd?: number;
  krdGap?: number;
  assetDv01?: number;
  liabilityDv01?: number;
  netDv01?: number;
  refs?: Partial<Record<"assetKrd" | "liabilityKrd" | "krdGap" | "assetDv01" | "liabilityDv01" | "netDv01", AlmCellRef>>;
}

export interface InsuranceAlmMetrics {
  currency: string;
  // Balance Sheet & Solvency
  investedAssets?: number;
  policyholderLiabilities?: number;
  statutorySurplus?: number;
  assetToLiabilityPct?: number;
  surplusToLiabilitiesPct?: number;
  // Duration, DV01 & Convexity
  assetDurationYrs?: number;
  liabilityDurationYrs?: number;
  durationGapYrs?: number;
  assetConvexity?: number;
  liabilityConvexity?: number;
  convexityGap?: number;
  assetDv01?: number;
  liabilityDv01?: number;
  netSurplusDv01?: number;
  // Yield Spread & Rate Shocks
  portfolioYieldPct?: number;
  creditedRatePct?: number;
  netInvestmentSpreadBps?: number;
  surplusImpactUp100?: number;
  surplusImpactDown100?: number;
  // Regulatory Capital & CFT Liquidity
  totalAdjustedCapital?: number;
  aclRbc?: number;
  naicRbcRatioPct?: number;
  eligibleOwnFunds?: number;
  solvencyScr?: number;
  solvency2RatioPct?: number;
  liquidAssets?: number;
  netCashOutflows12m?: number;
  cftLiquidityPct?: number;
  // KRD Schedule
  krdBucketCount: number;
  sumAssetKrd?: number;
  sumLiabilityKrd?: number;
  maxAbsKrdGap?: number;
  // Score
  almScore: number;
  almGrade: "A+" | "A" | "B+" | "B" | "C" | "D" | "F";
}

export interface InsuranceAlmAuditOptions {
  maxDurationGapYrs?: number; // Default 1.5 yrs (FAIL > 3.0 yrs), range [0.1, 15]
  minAssetLiabPct?: number; // Default 105% (FAIL < 100%), range [80, 200]
  minSpreadBps?: number; // Default 50 bps (FAIL < 0 bps), range [-200, 1000]
  minRbcPct?: number; // Default 300% (FAIL < 200%), range [100, 1000]
  minScrPct?: number; // Default 150% (FAIL < 100%), range [100, 500]
  maxKrdBucketGapYrs?: number; // Default 1.0 yr (FAIL > 2.5 yrs), range [0.1, 10]
  currency?: string;
  materiality?: number;
}

export interface InsuranceAlmAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "none";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: InsuranceAlmMetrics;
  checks: AlmAuditCheck[];
  krdBuckets: AlmKrdBucketRow[];
  warnings: string[];
}

type FieldKey =
  | "investedAssets"
  | "policyholderLiabilities"
  | "statutorySurplus"
  | "assetToLiabilityPct"
  | "surplusToLiabilitiesPct"
  | "assetDurationYrs"
  | "liabilityDurationYrs"
  | "durationGapYrs"
  | "assetConvexity"
  | "liabilityConvexity"
  | "convexityGap"
  | "assetDv01"
  | "liabilityDv01"
  | "netSurplusDv01"
  | "portfolioYieldPct"
  | "creditedRatePct"
  | "netInvestmentSpreadBps"
  | "surplusImpactUp100"
  | "surplusImpactDown100"
  | "totalAdjustedCapital"
  | "aclRbc"
  | "naicRbcRatioPct"
  | "eligibleOwnFunds"
  | "solvencyScr"
  | "solvency2RatioPct"
  | "liquidAssets"
  | "netCashOutflows12m"
  | "cftLiquidityPct";

interface ExtractedField {
  value: number;
  ref: AlmCellRef;
  score: number;
}

const KNOWN_ISO_CCY_SRC =
  "(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|INR|KRW|BRL|MXN|TWD|SEK|NOK|DKK|ZAR|PLN|AED|SAR|NZD)";

const EXPLICIT_ALM_SHEET_RE =
  /\b(?:alm|asset[\s_-]*liab|krd|key[\s_-]*rate|immuniz|cash[\s_-]*flow[\s_-]*test|cft|duration[\s_-]*gap|surplus[\s_-]*stress|solvency[\s_-]*alm|rbc[\s_-]*alm|life[\s_-]*alm|annuity[\s_-]*alm)\b/i;

const CORE_UNAMBIGUOUS_ALM_ANCHORS = new Set<FieldKey>([
  "assetDurationYrs",
  "liabilityDurationYrs",
  "durationGapYrs",
  "assetConvexity",
  "liabilityConvexity",
  "convexityGap",
  "assetDv01",
  "liabilityDv01",
  "netSurplusDv01",
  "creditedRatePct",
  "netInvestmentSpreadBps",
  "surplusImpactUp100",
  "surplusImpactDown100",
  "naicRbcRatioPct",
  "solvency2RatioPct",
  "cftLiquidityPct",
  "policyholderLiabilities",
]);

const PCT_FIELDS = new Set<FieldKey>([
  "assetToLiabilityPct",
  "surplusToLiabilitiesPct",
  "portfolioYieldPct",
  "creditedRatePct",
  "naicRbcRatioPct",
  "solvency2RatioPct",
  "cftLiquidityPct",
]);

const BPS_FIELDS = new Set<FieldKey>(["netInvestmentSpreadBps"]);

const MONETARY_FIELDS = new Set<FieldKey>([
  "investedAssets",
  "policyholderLiabilities",
  "statutorySurplus",
  "assetDv01",
  "liabilityDv01",
  "netSurplusDv01",
  "surplusImpactUp100",
  "surplusImpactDown100",
  "totalAdjustedCapital",
  "aclRbc",
  "eligibleOwnFunds",
  "solvencyScr",
  "liquidAssets",
  "netCashOutflows12m",
]);

const FIELD_PATTERNS: Array<{ key: FieldKey; patterns: RegExp[]; anti?: RegExp }> = [
  // Duration & Convexity
  {
    key: "durationGapYrs",
    patterns: [
      /\b(?:modified\s+)?duration\s+gap\b/i,
      /\balm\s+duration\s+(?:gap|mismatch)\b/i,
      /\b(?:asset[\s-]*liability|a[\s\/-]*l)\s+duration\s+(?:gap|mismatch)\b/i,
    ],
    anti: /\b(?:dv01|pv01|convexity|krd|bucket)\b/i,
  },
  {
    key: "assetDurationYrs",
    patterns: [
      /\b(?:invested\s+|general\s+account\s+|portfolio\s+)?asset(?:s)?\s+(?:modified\s+|effective\s+|option[\s-]*adjusted\s+)?duration\b/i,
      /\bmodified\s+duration\s+of\s+assets?\b/i,
    ],
    anti: /\b(?:gap|mismatch|dv01|pv01|convexity|liability|liabilities|krd)\b/i,
  },
  {
    key: "liabilityDurationYrs",
    patterns: [
      /\b(?:policyholder\s+|reserve\s+|insurance\s+)?liabilit(?:y|ies)\s+(?:modified\s+|effective\s+|option[\s-]*adjusted\s+)?duration\b/i,
      /\bmodified\s+duration\s+of\s+liabilit(?:y|ies)\b/i,
    ],
    anti: /\b(?:gap|mismatch|dv01|pv01|convexity|asset|krd)\b/i,
  },
  {
    key: "convexityGap",
    patterns: [
      /\b(?:net\s+|surplus\s+|alm\s+)?convexity\s+(?:gap|surplus|mismatch)\b/i,
      /\b(?:asset[\s-]*liability|a[\s\/-]*l)\s+convexity\s+gap\b/i,
    ],
  },
  {
    key: "assetConvexity",
    patterns: [/\b(?:invested\s+|portfolio\s+)?asset(?:s)?\s+(?:effective\s+|modified\s+)?convexity\b/i],
    anti: /\b(?:gap|mismatch|liability|liabilities)\b/i,
  },
  {
    key: "liabilityConvexity",
    patterns: [/\b(?:policyholder\s+|reserve\s+)?liabilit(?:y|ies)\s+(?:effective\s+|modified\s+)?convexity\b/i],
    anti: /\b(?:gap|mismatch|asset)\b/i,
  },
  // DV01
  {
    key: "netSurplusDv01",
    patterns: [
      /\b(?:net\s+|surplus\s+|alm\s+)?(?:dv01|pv01)\s*(?:gap|mismatch|net|surplus)?\b/i,
      /\bnet\s+(?:surplus\s+)?(?:dv01|pv01)\b/i,
    ],
    anti: /\b(?:asset\s+(?:dv01|pv01)|liabilit(?:y|ies)\s+(?:dv01|pv01))\b/i,
  },
  {
    key: "assetDv01",
    patterns: [/\b(?:invested\s+|portfolio\s+)?asset(?:s)?\s+(?:dv01|pv01)\b/i],
    anti: /\b(?:net|gap|surplus|liability|liabilities)\b/i,
  },
  {
    key: "liabilityDv01",
    patterns: [/\b(?:policyholder\s+|reserve\s+)?liabilit(?:y|ies)\s+(?:dv01|pv01)\b/i],
    anti: /\b(?:net|gap|surplus|asset)\b/i,
  },
  // Yield & Credited Rate Spread
  {
    key: "netInvestmentSpreadBps",
    patterns: [
      /\b(?:net\s+)?(?:investment|alm|earned[\s-]*vs[\s-]*credited|interest)\s+spread\b/i,
      /\bportfolio\s+yield\s+spread\b/i,
    ],
  },
  {
    key: "portfolioYieldPct",
    patterns: [
      /\b(?:earned\s+|net\s+|book\s+|invested\s+)?(?:portfolio|asset)\s+(?:book\s+)?yield\b/i,
      /\bnet\s+investment\s+yield\b/i,
    ],
    anti: /\b(?:spread|credited|guarantee|min(?:imum)?)\b/i,
  },
  {
    key: "creditedRatePct",
    patterns: [
      /\b(?:average\s+|weighted\s+average\s+|policyholder\s+|minimum\s+)?credited\s+(?:interest\s+)?rate\b/i,
      /\b(?:liability\s+|policyholder\s+)?guarantee(?:d)?\s+(?:crediting\s+)?rate\b/i,
    ],
    anti: /\b(?:spread|yield)\b/i,
  },
  // Rate Shocks (±100 bps)
  {
    key: "surplusImpactUp100",
    patterns: [
      /\b(?:surplus|nav|economic\s+value)\s+(?:impact|change|shock|delta)\s*(?:\(\s*)?(?:\+\s*100\s*bps?|up\s*100\s*bps?)/i,
      /\b(?:\+\s*100\s*bps?|up\s*100\s*bps?)\s*(?:rate\s+)?(?:shock\s+)?(?:surplus|alm)\s+(?:impact|change|delta)\b/i,
    ],
    anti: /(?:%|pct\b|ratio\b)/i,
  },
  {
    key: "surplusImpactDown100",
    patterns: [
      /\b(?:surplus|nav|economic\s+value)\s+(?:impact|change|shock|delta)\s*(?:\(\s*)?(?:[-−]\s*100\s*bps?|down\s*100\s*bps?)/i,
      /\b(?:[-−]\s*100\s*bps?|down\s*100\s*bps?)\s*(?:rate\s+)?(?:shock\s+)?(?:surplus|alm)\s+(?:impact|change|delta)\b/i,
    ],
    anti: /(?:%|pct\b|ratio\b)/i,
  },
  // Regulatory Capital & CFT Liquidity
  {
    key: "naicRbcRatioPct",
    patterns: [/\b(?:naic\s+)?(?:cal\s+|acl\s+)?rbc\s+ratio\b/i, /\brisk[\s-]*based\s+capital\s+ratio\b/i],
  },
  {
    key: "totalAdjustedCapital",
    patterns: [/\btotal\s+adjusted\s+capital\b/i, /\bnaic\s+tac\b/i],
    anti: /(?:%|pct\b|ratio\b)/i,
  },
  {
    key: "aclRbc",
    patterns: [/\bauthorized\s+control\s+level\s+(?:rbc|risk[\s-]*based\s+capital)\b/i, /\bacl\s+rbc\b/i],
    anti: /(?:%|pct\b|ratio\b)/i,
  },
  {
    key: "solvency2RatioPct",
    patterns: [/\bsolvency\s*(?:ii|2)\s+(?:scr\s+)?(?:coverage\s+)?ratio\b/i, /\bscr\s+coverage\s+ratio\b/i],
  },
  {
    key: "eligibleOwnFunds",
    patterns: [/\beligible\s+own\s+funds\b/i, /\bsolvency\s*(?:ii|2)\s+own\s+funds\b/i],
    anti: /(?:%|pct\b|ratio\b)/i,
  },
  {
    key: "solvencyScr",
    patterns: [/\bsolvency\s+capital\s+requirement\b/i, /\bsolvency\s*(?:ii|2)\s+scr\b/i],
    anti: /(?:%|pct\b|ratio\b)/i,
  },
  {
    key: "cftLiquidityPct",
    patterns: [
      /\b(?:cft|alm|12m)\s+liquidity\s+(?:coverage\s+)?ratio\b/i,
      /\bliquidity\s+coverage\s+ratio\b/i,
    ],
  },
  {
    key: "liquidAssets",
    patterns: [/\b(?:highly\s+|unencumbered\s+)?liquid\s+(?:invested\s+)?assets?\b/i, /\bhqla\s+assets?\b/i],
    anti: /(?:%|pct\b|ratio\b|duration|convexity|dv01)/i,
  },
  {
    key: "netCashOutflows12m",
    patterns: [
      /\b(?:12[\s-]*month|12m|annual|stressed)\s+net\s+cash\s+outflows?\b/i,
      /\bcft\s+(?:stressed\s+)?cash\s+outflows?\b/i,
    ],
    anti: /(?:%|pct\b|ratio\b)/i,
  },
  // Balance sheet & solvency ratios
  {
    key: "assetToLiabilityPct",
    patterns: [
      /\basset[\s-]*to[\s-]*liabilit(?:y|ies)\s+(?:coverage\s+)?ratio\b/i,
      /\ba\s*\/\s*l\s+(?:coverage\s+)?ratio\b/i,
      /\bassets?\s+to\s+reserves?\s+ratio\b/i,
    ],
  },
  {
    key: "surplusToLiabilitiesPct",
    patterns: [
      /\bsurplus[\s-]*to[\s-]*liabilit(?:y|ies)\s+ratio\b/i,
      /\bstatutory\s+surplus\s+ratio\b/i,
    ],
  },
  {
    key: "investedAssets",
    patterns: [
      /\b(?:total\s+)?(?:general\s+account\s+)?invested\s+assets?\b/i,
      /\balm\s+asset\s+(?:portfolio|market\s+value)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio\b|duration|convexity|dv01|pv01|yield|liquid)/i,
  },
  {
    key: "policyholderLiabilities",
    patterns: [
      /\b(?:total\s+)?(?:policyholder|insurance|statutory|actuarial)\s+(?:liabilit(?:y|ies)|reserves?)\b/i,
      /\bgeneral\s+account\s+liabilit(?:y|ies)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio\b|duration|convexity|dv01|pv01|rate)/i,
  },
  {
    key: "statutorySurplus",
    patterns: [
      /\b(?:statutory|economic|alm|policyholder)\s+surplus\b/i,
      /\bnet\s+surplus\s+(?:capital|equity)\b/i,
    ],
    anti: /(?:\(%?\)|%|pct\b|ratio\b|dv01|pv01|impact|change|shock|delta|convexity|duration)/i,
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
    // RT144-10: Strip trailing "yrs" / "years" / "y" duration unit suffix before parsing!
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
  if (key === "naicRbcRatioPct" || key === "solvency2RatioPct" || key === "assetToLiabilityPct" || key === "cftLiquidityPct") {
    if (!labelSaysPct && Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 10.0) return rawVal * 100;
    return rawVal;
  }
  if (!labelSaysPct && Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 1.0) return rawVal * 100;
  return rawVal;
}

function normalizeBpsValue(
  rawVal: number,
  numFmt: string | undefined,
  label: string,
  parsedIsPercent = false,
  parsedIsBps = false,
): number {
  if (parsedIsBps) return rawVal;
  if (parsedIsPercent) return rawVal * 100;
  if (isPercentFormat(numFmt)) return rawVal * 10000;
  if (/\bbps\b|\bbasis\s*points?\b/i.test(label)) return rawVal;
  if (/%|\bpct\b|\bpercent/i.test(label)) return rawVal * 100;
  // RT144-10: Only auto-scale unlabeled decimal fractions < 0.05 (500 bps) by 10,000 so 0.15 isn't inflated to 1500 bps!
  if (Math.abs(rawVal) > 0 && Math.abs(rawVal) < 0.05) return rawVal * 10000;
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
      .sort((a, b) => (EXPLICIT_ALM_SHEET_RE.test(b.name) ? 1 : 0) - (EXPLICIT_ALM_SHEET_RE.test(a.name) ? 1 : 0));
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
  const bannerFromLbl = Number(detectScaleBanner(label));
  if (Number.isFinite(bannerFromLbl) && bannerFromLbl > 1) return bannerFromLbl;
  const l = label.toLowerCase();
  if (/\(\s*(?:\$|€|£|usd|eur|gbp)?\s*(?:in\s+)?(?:bn|b|billions?)\s*\)/i.test(l)) return 1e9;
  if (/\(\s*(?:\$|€|£|usd|eur|gbp)?\s*(?:in\s+)?(?:mm|m|mn|millions?)\s*\)/i.test(l)) return 1e6;
  if (/\(\s*(?:\$|€|£|usd|eur|gbp)?\s*(?:in\s+)?(?:k|thousands?|000s?)\s*\)/i.test(l)) return 1e3;
  // RT144-10: Explicit unscaled currency/unit parenthetical like "Asset DV01 ($)" or "(USD)" / "(actual)" overrides sheet banner scale!
  if (/\(\s*(?:\$|€|£|¥|usd|eur|gbp|cad|aud|chf|jpy|actual|units?|exact|dollars?)\s*\)/i.test(l)) return 1;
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
  const s = normalizeLabel(header);
  if (!s) return undefined;
  const q1 = s.match(/\bQ([1-4])[\s'\-]*(?:20)?(\d{2})\b/i) ?? s.match(/\b([1-4])Q[\s'\-]*(?:20)?(\d{2})\b/i);
  if (q1) return (2000 + Number(q1[2])) * 10 + Number(q1[1]);
  const fy = s.match(/\b(?:FY|CY|YE)[\s'\-]*(?:20)?(\d{2})(?:E|A|P)?\b/i);
  if (fy) return (2000 + Number(fy[1])) * 10 + 5;
  const yr = s.match(/\b(20\d{2}|199\d)\b/);
  if (yr) return Number(yr[1]) * 10 + 5;
  return undefined;
}

const KRD_TOTAL_STOP_RE =
  /^(?:total(?:\s+(?:krd|duration|dv01|pv01|portfolio|all))?|subtotal|grand\s*total|sum(?:\s+of\s+krd)?)(?:\s*\([^)]*\))?$/i;

interface KrdTableFooting {
  sheet: string;
  tableIdx: number;
  start: number;
  end: number;
  assetKrd?: ExtractedField;
  liabilityKrd?: ExtractedField;
  krdGap?: ExtractedField;
  assetDv01?: ExtractedField;
  liabilityDv01?: ExtractedField;
  netDv01?: ExtractedField;
}

function parseSheetFieldsAndKrd(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  krdBuckets: AlmKrdBucketRow[],
  krdFootings: KrdTableFooting[],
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

  const krdRowSet = new Set<number>();
  type KrdColsMap = Partial<Record<"tenor" | "assetKrd" | "liabKrd" | "krdGap" | "assetDv01" | "liabDv01" | "netDv01", number>>;

  let rScan = 1;
  while (rScan <= maxRow) {
    const cand: KrdColsMap = {};
    let hits = 0;
    for (let c = 1; c <= maxCol; c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${rScan}`);
      const txt = typeof cell?.cachedValue === "string" ? normalizeLabel(cell.cachedValue) : "";
      if (!txt || txt.length > 60) continue;
      if (cand.tenor === undefined && /\b(?:tenor|bucket|key[\s-]*rate|maturity\s*bucket|vertex)\b/i.test(txt)) {
        cand.tenor = c;
      } else if (cand.assetKrd === undefined && /\basset(?:s)?\s+(?:krd|key[\s-]*rate|dur(?:ation)?)\b/i.test(txt)) {
        cand.assetKrd = c;
        hits++;
      } else if (cand.liabKrd === undefined && /\bliab(?:ilit(?:y|ies))?\s+(?:krd|key[\s-]*rate|dur(?:ation)?)\b/i.test(txt)) {
        cand.liabKrd = c;
        hits++;
      } else if (cand.krdGap === undefined && /\b(?:krd|duration)\s+(?:gap|net|mismatch)\b/i.test(txt)) {
        cand.krdGap = c;
        hits++;
      } else if (cand.assetDv01 === undefined && /\basset(?:s)?\s+(?:dv01|pv01)\b/i.test(txt)) {
        cand.assetDv01 = c;
        hits++;
      } else if (cand.liabDv01 === undefined && /\bliab(?:ilit(?:y|ies))?\s+(?:dv01|pv01)\b/i.test(txt)) {
        cand.liabDv01 = c;
        hits++;
      } else if (cand.netDv01 === undefined && /\b(?:net|surplus)\s+(?:dv01|pv01)\b/i.test(txt)) {
        cand.netDv01 = c;
        hits++;
      }
    }

    if (cand.tenor !== undefined && hits >= 2 && (cand.assetKrd !== undefined || cand.liabKrd !== undefined)) {
      const hdrRow = rScan;
      krdRowSet.add(hdrRow);
      const colScale = (colIdx?: number): number => {
        if (colIdx === undefined) return bannerScale;
        const hCell = sheet.cells.get(`${colIndexToLetter(colIdx)}${hdrRow}`);
        const hTxt = typeof hCell?.cachedValue === "string" ? hCell.cachedValue : "";
        return detectRowScaleMultiplier(hTxt, bannerScale);
      };
      const aDvScale = colScale(cand.assetDv01);
      const lDvScale = colScale(cand.liabDv01);
      const nDvScale = colScale(cand.netDv01);
      const start = krdBuckets.length;
      const curTableIdx = tableCounter.next++;
      let totAssetKrd: ExtractedField | undefined;
      let totLiabKrd: ExtractedField | undefined;
      let totGap: ExtractedField | undefined;
      let totAssetDv01: ExtractedField | undefined;
      let totLiabDv01: ExtractedField | undefined;
      let totNetDv01: ExtractedField | undefined;

      let blankStreak = 0;
      let r = hdrRow + 1;
      for (; r <= maxRow; r++) {
        const tCell = sheet.cells.get(`${colIndexToLetter(cand.tenor)}${r}`);
        const rawTenor = typeof tCell?.cachedValue === "string" ? normalizeLabel(tCell.cachedValue) : "";
        if (!rawTenor) {
          blankStreak++;
          if (blankStreak >= 2) break;
          continue;
        }
        blankStreak = 0;
        const readKrd = (colIdx?: number) => {
          if (colIdx === undefined) return { val: undefined, ref: undefined };
          const addr = `${colIndexToLetter(colIdx)}${r}`;
          const cell = sheet.cells.get(addr);
          const p = getParsedCellVal(cell);
          if (!p) return { val: undefined, ref: undefined };
          return { val: p.isZeroDash ? 0 : p.value, ref: { sheet: sheet.name, address: addr, label: rawTenor, sourceKind: "xlsx" as const } };
        };
        const readDv = (colIdx: number | undefined, scale: number) => {
          if (colIdx === undefined) return { val: undefined, ref: undefined };
          const addr = `${colIndexToLetter(colIdx)}${r}`;
          const cell = sheet.cells.get(addr);
          const p = getParsedCellVal(cell);
          if (!p) return { val: undefined, ref: undefined };
          if (p.isZeroDash) return { val: 0, ref: { sheet: sheet.name, address: addr, label: rawTenor, sourceKind: "xlsx" as const } };
          return { val: p.hasExplicitScale ? p.value : p.value * scale, ref: { sheet: sheet.name, address: addr, label: rawTenor, sourceKind: "xlsx" as const } };
        };

        if (KRD_TOTAL_STOP_RE.test(rawTenor)) {
          krdRowSet.add(r);
          const ak = readKrd(cand.assetKrd);
          const lk = readKrd(cand.liabKrd);
          const kg = readKrd(cand.krdGap);
          const ad = readDv(cand.assetDv01, aDvScale);
          const ld = readDv(cand.liabDv01, lDvScale);
          const nd = readDv(cand.netDv01, nDvScale);
          if (ak.val !== undefined && ak.ref) totAssetKrd = { value: ak.val, ref: ak.ref, score: 10 };
          if (lk.val !== undefined && lk.ref) totLiabKrd = { value: lk.val, ref: lk.ref, score: 10 };
          if (kg.val !== undefined && kg.ref) totGap = { value: kg.val, ref: kg.ref, score: 10 };
          if (ad.val !== undefined && ad.ref) totAssetDv01 = { value: ad.val, ref: ad.ref, score: 10 };
          if (ld.val !== undefined && ld.ref) totLiabDv01 = { value: ld.val, ref: ld.ref, score: 10 };
          if (nd.val !== undefined && nd.ref) totNetDv01 = { value: nd.val, ref: nd.ref, score: 10 };
          break;
        }
        krdRowSet.add(r);

        const ak = readKrd(cand.assetKrd);
        const lk = readKrd(cand.liabKrd);
        const kg = readKrd(cand.krdGap);
        const ad = readDv(cand.assetDv01, aDvScale);
        const ld = readDv(cand.liabDv01, lDvScale);
        const nd = readDv(cand.netDv01, nDvScale);

        if (ak.val !== undefined || lk.val !== undefined || kg.val !== undefined) {
          const refs: AlmKrdBucketRow["refs"] = {};
          if (ak.ref) refs.assetKrd = ak.ref;
          if (lk.ref) refs.liabilityKrd = lk.ref;
          if (kg.ref) refs.krdGap = kg.ref;
          if (ad.ref) refs.assetDv01 = ad.ref;
          if (ld.ref) refs.liabilityDv01 = ld.ref;
          if (nd.ref) refs.netDv01 = nd.ref;
          krdBuckets.push({
            tenor: rawTenor,
            row: r,
            tableIdx: curTableIdx,
            assetKrd: ak.val,
            liabilityKrd: lk.val,
            krdGap: kg.val,
            assetDv01: ad.val,
            liabilityDv01: ld.val,
            netDv01: nd.val,
            refs,
          });
        }
      }
      if (krdBuckets.length > start && (totAssetKrd || totLiabKrd || totGap || totAssetDv01 || totLiabDv01 || totNetDv01)) {
        krdFootings.push({
          sheet: sheet.name,
          tableIdx: curTableIdx,
          start,
          end: krdBuckets.length,
          assetKrd: totAssetKrd,
          liabilityKrd: totLiabKrd,
          krdGap: totGap,
          assetDv01: totAssetDv01,
          liabilityDv01: totLiabDv01,
          netDv01: totNetDv01,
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
    if (krdRowSet.has(r)) continue;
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
    if (krdRowSet.has(r)) continue;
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

      let finalVal = parsedVal.value;
      if (PCT_FIELDS.has(key)) {
        finalVal = normalizePctValue(parsedVal.value, valCell.numFmt, label, key, parsedVal.isPercent);
      } else if (BPS_FIELDS.has(key)) {
        finalVal = normalizeBpsValue(parsedVal.value, valCell.numFmt, label, parsedVal.isPercent, parsedVal.isBps);
      } else if (MONETARY_FIELDS.has(key)) {
        const scale = parsedVal.hasExplicitScale ? 1 : detectRowScaleMultiplier(label, bannerScale);
        finalVal = parsedVal.value * scale;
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

function parsePdfAlm(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  krdBuckets: AlmKrdBucketRow[],
  krdFootings: KrdTableFooting[],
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
    // RT144-04: Recognize Maturity / Term / Vertex / Years / Line Item as label column 0!
    const firstIsLabel = hdrs.length > 0 && /\b(?:tenor|bucket|key[\s-]*rate|maturity|term|vertex|years?|metric|parameter|item|line\s*item)\b/i.test(hdrs[0]!);
    const offset = firstIsLabel && minCol === 0 ? -1 : 0;

    let aKrdCol = -1;
    let lKrdCol = -1;
    let gKrdCol = -1;
    let aDvCol = -1;
    let lDvCol = -1;
    let nDvCol = -1;
    for (let hi = 0; hi < hdrs.length; hi++) {
      const h = hdrs[hi]!;
      const ci = hi + offset;
      if (ci < 0) continue;
      if (aKrdCol < 0 && /\basset(?:s)?\s+(?:krd|dur(?:ation)?)\b/i.test(h)) aKrdCol = ci;
      else if (lKrdCol < 0 && /\bliab(?:ilit(?:y|ies))?\s+(?:krd|dur(?:ation)?)\b/i.test(h)) lKrdCol = ci;
      else if (gKrdCol < 0 && /\b(?:krd|dur(?:ation)?)\s+(?:gap|net)\b/i.test(h)) gKrdCol = ci;
      else if (aDvCol < 0 && /\basset(?:s)?\s+(?:dv01|pv01)\b/i.test(h)) aDvCol = ci;
      else if (lDvCol < 0 && /\bliab(?:ilit(?:y|ies))?\s+(?:dv01|pv01)\b/i.test(h)) lDvCol = ci;
      else if (nDvCol < 0 && /\b(?:net|surplus)\s+(?:dv01|pv01)\b/i.test(h)) nDvCol = ci;
    }

    if (aKrdCol >= 0 && lKrdCol >= 0) {
      const curTableIdx = tableCounter.next++;
      const start = krdBuckets.length;
      let totA: ExtractedField | undefined;
      let totL: ExtractedField | undefined;
      let totG: ExtractedField | undefined;
      let totADv: ExtractedField | undefined;
      let totLDv: ExtractedField | undefined;
      let totNDv: ExtractedField | undefined;
      for (const r of tbl.rows) {
        const tenor = normalizeLabel(r.label);
        if (!tenor) continue;
        const byCol = new Map(r.cells.map((c) => [c.colIndex, c]));
        const akC = byCol.get(aKrdCol);
        const lkC = byCol.get(lKrdCol);
        const gC = gKrdCol >= 0 ? byCol.get(gKrdCol) : undefined;
        const aDvC = aDvCol >= 0 ? byCol.get(aDvCol) : undefined;
        const lDvC = lDvCol >= 0 ? byCol.get(lDvCol) : undefined;
        const nDvC = nDvCol >= 0 ? byCol.get(nDvCol) : undefined;
        const ak = akC ? pdfCellUnscaledValue(akC) : undefined;
        const lk = lkC ? pdfCellUnscaledValue(lkC) : undefined;
        const kg = gC ? pdfCellUnscaledValue(gC) : undefined;
        const ad = aDvC ? (aDvC.parsed.isZeroDash ? 0 : pdfCellMonetaryValue(aDvC, tenor, tblScale)) : undefined;
        const ld = lDvC ? (lDvC.parsed.isZeroDash ? 0 : pdfCellMonetaryValue(lDvC, tenor, tblScale)) : undefined;
        const nd = nDvC ? (nDvC.parsed.isZeroDash ? 0 : pdfCellMonetaryValue(nDvC, tenor, tblScale)) : undefined;
        const refBase: AlmCellRef = { sheet: pageLabel, address: `${tbl.id}:R${r.rowIndex + 1}`, label: tenor, sourceKind: "pdf" };
        if (KRD_TOTAL_STOP_RE.test(tenor)) {
          if (ak !== undefined) totA = { value: ak, ref: refBase, score: 10 };
          if (lk !== undefined) totL = { value: lk, ref: refBase, score: 10 };
          if (kg !== undefined) totG = { value: kg, ref: refBase, score: 10 };
          if (ad !== undefined) totADv = { value: ad, ref: refBase, score: 10 };
          if (ld !== undefined) totLDv = { value: ld, ref: refBase, score: 10 };
          if (nd !== undefined) totNDv = { value: nd, ref: refBase, score: 10 };
          continue;
        }
        if (ak !== undefined || lk !== undefined || kg !== undefined) {
          krdBuckets.push({
            tenor,
            row: r.rowIndex + 1,
            tableIdx: curTableIdx,
            assetKrd: ak,
            liabilityKrd: lk,
            krdGap: kg,
            assetDv01: ad,
            liabilityDv01: ld,
            netDv01: nd,
            refs: {
              ...(ak !== undefined ? { assetKrd: refBase } : {}),
              ...(lk !== undefined ? { liabilityKrd: refBase } : {}),
              ...(kg !== undefined ? { krdGap: refBase } : {}),
              ...(ad !== undefined ? { assetDv01: refBase } : {}),
              ...(ld !== undefined ? { liabilityDv01: refBase } : {}),
              ...(nd !== undefined ? { netDv01: refBase } : {}),
            },
          });
        }
      }
      if (krdBuckets.length > start && (totA || totL || totG || totADv || totLDv || totNDv)) {
        krdFootings.push({
          sheet: pageLabel,
          tableIdx: curTableIdx,
          start,
          end: krdBuckets.length,
          assetKrd: totA,
          liabilityKrd: totL,
          krdGap: totG,
          assetDv01: totADv,
          liabilityDv01: totLDv,
          netDv01: totNDv,
        });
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
      const rawIsBps = /\bbps\b|\bbasis\s*points?\b/i.test(cell.rawText);
      if (MONETARY_FIELDS.has(key) && (cell.parsed.isPercent || /%/.test(cell.rawText) || rawIsBps)) continue;

      let finalVal = rawNum;
      if (PCT_FIELDS.has(key)) {
        finalVal = normalizePctValue(rawNum, undefined, lbl, key, Boolean(cell.parsed.isPercent || /%/.test(cell.rawText)));
      } else if (BPS_FIELDS.has(key)) {
        finalVal = normalizeBpsValue(rawNum, undefined, `${lbl} ${cell.rawText}`, Boolean(cell.parsed.isPercent || /%/.test(cell.rawText)), rawIsBps);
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

  // RT144-04: Extract ALM narrative claims when present in PDF disclosures!
  for (const nc of pdf.narrativeClaims) {
    const lbl = normalizeLabel(nc.label || nc.contextSnippet);
    const key = matchFieldKey(lbl);
    if (!key || nc.parsed.isZeroDash) continue;
    const rawNum = MONETARY_FIELDS.has(key)
      ? Number(nc.parsed.valueMicro) / 1_000_000
      : Number(nc.parsed.displayedValueMicro) / 1_000_000;
    if (!Number.isFinite(rawNum)) continue;
    const rawIsBps = /\bbps\b|\bbasis\s*points?\b/i.test(nc.rawText);
    if (MONETARY_FIELDS.has(key) && (nc.parsed.isPercent || /%/.test(nc.rawText) || rawIsBps)) continue;
    let finalVal = rawNum;
    if (PCT_FIELDS.has(key)) {
      finalVal = normalizePctValue(rawNum, undefined, lbl, key, Boolean(nc.parsed.isPercent || /%/.test(nc.rawText)));
    } else if (BPS_FIELDS.has(key)) {
      finalVal = normalizeBpsValue(rawNum, undefined, `${lbl} ${nc.rawText}`, Boolean(nc.parsed.isPercent || /%/.test(nc.rawText)), rawIsBps);
    } else if (MONETARY_FIELDS.has(key)) {
      finalVal = nc.parsed.scaleMultiplier > 1n ? rawNum : rawNum * detectRowScaleMultiplier(lbl, docScale);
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

export function formatAlmMoney(value: number | undefined, currency = "USD"): string {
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

export function runInsuranceAlmAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: InsuranceAlmAuditOptions = {},
): InsuranceAlmAuditReport {
  const maxDurationGapYrs = safeOpt(options.maxDurationGapYrs, 1.5, 0.1, 15);
  const minAssetLiabPct = safeOpt(options.minAssetLiabPct, 105, 80, 200);
  const minSpreadBps = safeOpt(options.minSpreadBps, 50, -200, 1000);
  const minRbcPct = safeOpt(options.minRbcPct, 300, 100, 1000);
  const minScrPct = safeOpt(options.minScrPct, 150, 100, 500);
  const maxKrdBucketGapYrs = safeOpt(options.maxKrdBucketGapYrs, 1.0, 0.1, 10);

  let sourceKind: "xlsx" | "pdf" | "none" = input.xlsxModel ? "xlsx" : input.pdfModel ? "pdf" : "none";
  let sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "No source";
  let currency = detectCurrency(input.xlsxModel, input.pdfModel, options.currency);
  const warnings: string[] = [];
  const checks: AlmAuditCheck[] = [];
  const fields = new Map<FieldKey, ExtractedField>();
  const krdBuckets: AlmKrdBucketRow[] = [];
  const krdFootings: KrdTableFooting[] = [];
  const tableCounter = { next: 0 };

  if (input.xlsxModel) {
    const sheets = input.xlsxModel.sheets
      .filter((s) => !/^_crossfoot_/i.test(s.name))
      .sort((a, b) => (EXPLICIT_ALM_SHEET_RE.test(b.name) ? 1 : 0) - (EXPLICIT_ALM_SHEET_RE.test(a.name) ? 1 : 0));
    const explicitSheets = sheets.filter((s) => EXPLICIT_ALM_SHEET_RE.test(s.name));
    const sheetsToScanErrors = explicitSheets.length > 0 ? explicitSheets : sheets;

    for (const s of sheets) {
      parseSheetFieldsAndKrd(s, fields, krdBuckets, krdFootings, tableCounter, EXPLICIT_ALM_SHEET_RE.test(s.name), warnings);
    }

    let errIdx = 0;
    for (const s of sheetsToScanErrors) {
      for (const [addr, cell] of s.cells.entries()) {
        const err = cellHasError(cell);
        if (err) {
          errIdx++;
          if (errIdx <= 20) {
            checks.push({
              id: `ALM-ERR-${errIdx}`,
              kind: "ALM_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency,
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. ALM immunization, KRD & solvency ratios cannot rely on broken formulas.`,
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
    for (const k of CORE_UNAMBIGUOUS_ALM_ANCHORS) if (map.has(k)) n++;
    return n;
  };
  let coreAnchorCount = countCoreAnchors();

  if (input.pdfModel && (!input.xlsxModel || (coreAnchorCount < 2 && krdBuckets.length === 0))) {
    const pdfFields = new Map<FieldKey, ExtractedField>();
    const pdfKrd: AlmKrdBucketRow[] = [];
    const pdfFootings: KrdTableFooting[] = [];
    const pdfCounter = { next: 0 };
    parsePdfAlm(input.pdfModel, pdfFields, pdfKrd, pdfFootings, pdfCounter);
    const pdfCoreCount = countCoreAnchors(pdfFields);
    if (pdfCoreCount >= 2 || pdfKrd.length > 0 || !input.xlsxModel) {
      fields.clear();
      for (const [k, v] of pdfFields.entries()) fields.set(k, v);
      krdBuckets.length = 0;
      krdBuckets.push(...pdfKrd);
      krdFootings.length = 0;
      krdFootings.push(...pdfFootings);
      if (pdfCoreCount >= 2 || pdfKrd.length > 0) checks.length = 0;
      coreAnchorCount = pdfCoreCount;
      if (coreAnchorCount >= 2 || krdBuckets.length > 0) {
        sourceKind = "pdf";
        sourceName = input.pdfModel.fileName;
        currency = detectCurrency(undefined, input.pdfModel, options.currency);
      }
    }
  }

  const getVal = (k: FieldKey): number | undefined => fields.get(k)?.value;
  const getRef = (k: FieldKey): AlmCellRef | undefined => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): AlmCellRef[] =>
    keys.map((k) => getRef(k)).filter((r): r is AlmCellRef => r !== undefined);

  if (coreAnchorCount < 2 && !(krdBuckets.length > 0 && coreAnchorCount >= 1) && krdBuckets.length < 2) {
    warnings.push(
      "Insufficient Insurance ALM anchors detected (need >= 2 among Asset/Liability Duration, Duration Gap, Convexity, DV01, Credited Rate Spread, ±100 bps Surplus Shock, NAIC RBC / Solvency II SCR, CFT Liquidity, or a Key Rate Duration schedule).",
    );
    const hasErrors = checks.some((c) => c.status === "FAIL");
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: hasErrors ? "FAIL" : "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: checks.filter((c) => c.status === "FAIL").length,
      metrics: {
        currency,
        krdBucketCount: 0,
        almScore: 0,
        almGrade: "F",
      },
      checks,
      krdBuckets: [],
      warnings,
    };
  }

  const scaleBase = Math.max(
    Math.abs(getVal("investedAssets") ?? 0),
    Math.abs(getVal("policyholderLiabilities") ?? 0),
    Math.abs(getVal("statutorySurplus") ?? 0),
    1,
  );
  const moneyTol =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : Math.max(1000, scaleBase * 0.001);

  const addCheck = (chk: Omit<AlmAuditCheck, "severity"> & { severity?: "GREEN" | "AMBER" | "RED" }) => {
    const severity: "GREEN" | "AMBER" | "RED" =
      chk.severity ?? (chk.status === "PASS" ? "GREEN" : chk.status === "WARNING" ? "AMBER" : "RED");
    checks.push({ ...chk, severity });
  };

  const investedAssets = getVal("investedAssets");
  const policyholderLiabilities = getVal("policyholderLiabilities");
  const statutorySurplus = getVal("statutorySurplus");
  const assetToLiabilityPct = getVal("assetToLiabilityPct");
  const surplusToLiabilitiesPct = getVal("surplusToLiabilitiesPct");
  const assetDurationYrs = getVal("assetDurationYrs");
  const liabilityDurationYrs = getVal("liabilityDurationYrs");
  const durationGapYrs = getVal("durationGapYrs");
  const assetConvexity = getVal("assetConvexity");
  const liabilityConvexity = getVal("liabilityConvexity");
  const convexityGap = getVal("convexityGap");
  const assetDv01 = getVal("assetDv01");
  const liabilityDv01 = getVal("liabilityDv01");
  const netSurplusDv01 = getVal("netSurplusDv01");
  const portfolioYieldPct = getVal("portfolioYieldPct");
  const creditedRatePct = getVal("creditedRatePct");
  const netInvestmentSpreadBps = getVal("netInvestmentSpreadBps");
  const surplusImpactUp100 = getVal("surplusImpactUp100");
  const surplusImpactDown100 = getVal("surplusImpactDown100");
  const totalAdjustedCapital = getVal("totalAdjustedCapital");
  const aclRbc = getVal("aclRbc");
  const naicRbcRatioPct = getVal("naicRbcRatioPct");
  const eligibleOwnFunds = getVal("eligibleOwnFunds");
  const solvencyScr = getVal("solvencyScr");
  const solvency2RatioPct = getVal("solvency2RatioPct");
  const liquidAssets = getVal("liquidAssets");
  const netCashOutflows12m = getVal("netCashOutflows12m");
  const cftLiquidityPct = getVal("cftLiquidityPct");

  const primarySheet =
    getRef("assetDurationYrs")?.sheet ??
    getRef("investedAssets")?.sheet ??
    getRef("naicRbcRatioPct")?.sheet ??
    krdBuckets[0]?.refs?.assetKrd?.sheet ??
    "Insurance_ALM";

  // ── 1. STATUTORY SURPLUS & ASSET-TO-LIABILITY SOLVENCY ──
  // RT144-01: Explicit data-integrity FAIL gates for non-positive assets/liabilities/denominators & negative durations!
  if (investedAssets !== undefined && investedAssets <= 0) {
    addCheck({
      id: "ALM-ASSETS-NONPOS",
      kind: "ALM_SURPLUS_SOLVENCY",
      sheetName: getRef("investedAssets")?.sheet ?? primarySheet,
      category: "Statutory Surplus & Solvency",
      title: "Invested Assets Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: investedAssets,
      variance: investedAssets,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Invested Assets (${formatAlmMoney(investedAssets, currency)}) is <= 0 — ALM balance sheet & duration weighting are invalid.`,
      refs: collectRefs("investedAssets"),
    });
  }
  if (policyholderLiabilities !== undefined && policyholderLiabilities <= 0) {
    addCheck({
      id: "ALM-LIAB-NONPOS",
      kind: "ALM_SURPLUS_SOLVENCY",
      sheetName: getRef("policyholderLiabilities")?.sheet ?? primarySheet,
      category: "Statutory Surplus & Solvency",
      title: "Policyholder Liabilities Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: policyholderLiabilities,
      variance: policyholderLiabilities,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Policyholder Liabilities (${formatAlmMoney(policyholderLiabilities, currency)}) is <= 0 — statutory coverage ratios cannot be validated.`,
      refs: collectRefs("policyholderLiabilities"),
    });
  }
  if (assetDurationYrs !== undefined && assetDurationYrs < 0) {
    addCheck({
      id: "ALM-ASSET-DUR-NEG",
      kind: "ALM_DURATION_CONVEXITY",
      sheetName: getRef("assetDurationYrs")?.sheet ?? primarySheet,
      category: "Duration & Convexity Immunization",
      title: "Asset Modified Duration Sanity Gate (>= 0 yrs)",
      expectedValue: 0,
      actualValue: assetDurationYrs,
      variance: assetDurationYrs,
      unit: "YRS",
      currency,
      status: "FAIL",
      detail: `Asset Modified Duration (${assetDurationYrs.toFixed(2)} yrs) is negative — verify fixed-income valuation / sign convention.`,
      refs: collectRefs("assetDurationYrs"),
    });
  }
  if (liabilityDurationYrs !== undefined && liabilityDurationYrs < 0) {
    addCheck({
      id: "ALM-LIAB-DUR-NEG",
      kind: "ALM_DURATION_CONVEXITY",
      sheetName: getRef("liabilityDurationYrs")?.sheet ?? primarySheet,
      category: "Duration & Convexity Immunization",
      title: "Liability Modified Duration Sanity Gate (>= 0 yrs)",
      expectedValue: 0,
      actualValue: liabilityDurationYrs,
      variance: liabilityDurationYrs,
      unit: "YRS",
      currency,
      status: "FAIL",
      detail: `Liability Modified Duration (${liabilityDurationYrs.toFixed(2)} yrs) is negative — verify actuarial reserve duration sign.`,
      refs: collectRefs("liabilityDurationYrs"),
    });
  }

  const effSurplus =
    statutorySurplus ??
    (investedAssets !== undefined && policyholderLiabilities !== undefined ? investedAssets - policyholderLiabilities : undefined);

  if (investedAssets !== undefined && policyholderLiabilities !== undefined && statutorySurplus !== undefined) {
    const expSurplus = investedAssets - policyholderLiabilities;
    const variance = statutorySurplus - expSurplus;
    const pass = Math.abs(variance) <= moneyTol;
    addCheck({
      id: "ALM-SURPLUS-BRIDGE",
      kind: "ALM_SURPLUS_SOLVENCY",
      sheetName: getRef("statutorySurplus")?.sheet ?? primarySheet,
      category: "Statutory Surplus & Solvency",
      title: "Statutory Surplus Balance-Sheet Bridge (Invested Assets − Policyholder Liabilities)",
      expectedValue: expSurplus,
      actualValue: statutorySurplus,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Invested Assets (${formatAlmMoney(investedAssets, currency)}) − Policyholder Liabilities (${formatAlmMoney(policyholderLiabilities, currency)}) = ${formatAlmMoney(expSurplus, currency)} vs Reported Surplus ${formatAlmMoney(statutorySurplus, currency)}.`,
      refs: collectRefs("investedAssets", "policyholderLiabilities", "statutorySurplus"),
    });
  }

  let effAlPct = assetToLiabilityPct;
  if (investedAssets !== undefined && policyholderLiabilities !== undefined && policyholderLiabilities > 0) {
    const expAl = (investedAssets / policyholderLiabilities) * 100;
    effAlPct = effAlPct ?? expAl;
    if (assetToLiabilityPct !== undefined) {
      const variance = assetToLiabilityPct - expAl;
      const pass = Math.abs(variance) <= 0.15;
      addCheck({
        id: "ALM-AL-RATIO-PROOF",
        kind: "ALM_SURPLUS_SOLVENCY",
        sheetName: getRef("assetToLiabilityPct")?.sheet ?? primarySheet,
        category: "Statutory Surplus & Solvency",
        title: "Asset-to-Liability Coverage Ratio Proof (Invested Assets / Liabilities)",
        expectedValue: expAl,
        actualValue: assetToLiabilityPct,
        variance,
        unit: "PCT",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `Assets / Liabilities = ${expAl.toFixed(2)}% vs Reported ${assetToLiabilityPct.toFixed(2)}%.`,
        refs: collectRefs("investedAssets", "policyholderLiabilities", "assetToLiabilityPct"),
      });
    }
  }

  if (effAlPct !== undefined) {
    const isFail = effAlPct < 100;
    const isWarn = !isFail && effAlPct < minAssetLiabPct;
    addCheck({
      id: "ALM-SOLVENCY-GATE",
      kind: "ALM_SURPLUS_SOLVENCY",
      sheetName: getRef("assetToLiabilityPct")?.sheet ?? getRef("investedAssets")?.sheet ?? primarySheet,
      category: "Statutory Surplus & Solvency",
      title: `Statutory Solvency Coverage Gate (>= ${minAssetLiabPct.toFixed(0)}%, FAIL < 100%)`,
      expectedValue: minAssetLiabPct,
      actualValue: effAlPct,
      variance: effAlPct - minAssetLiabPct,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `INSOLVENCY BREACH: Asset-to-Liability Ratio (${effAlPct.toFixed(2)}%) is below 100% (negative statutory surplus!).`
        : isWarn
          ? `WATCH: Asset-to-Liability Ratio (${effAlPct.toFixed(2)}%) is below target ${minAssetLiabPct.toFixed(0)}% buffer.`
          : `PASS: Asset-to-Liability Ratio (${effAlPct.toFixed(2)}%) exceeds ${minAssetLiabPct.toFixed(0)}% solvency floor.`,
      refs: collectRefs("assetToLiabilityPct", "investedAssets", "policyholderLiabilities"),
    });
  }

  if (effSurplus !== undefined && policyholderLiabilities !== undefined && policyholderLiabilities > 0 && surplusToLiabilitiesPct !== undefined) {
    const expSl = (effSurplus / policyholderLiabilities) * 100;
    const variance = surplusToLiabilitiesPct - expSl;
    const pass = Math.abs(variance) <= 0.15;
    addCheck({
      id: "ALM-SURPLUS-RATIO",
      kind: "ALM_SURPLUS_SOLVENCY",
      sheetName: getRef("surplusToLiabilitiesPct")?.sheet ?? primarySheet,
      category: "Statutory Surplus & Solvency",
      title: "Surplus-to-Liabilities Ratio Proof (Surplus / Policyholder Liabilities)",
      expectedValue: expSl,
      actualValue: surplusToLiabilitiesPct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Surplus / Liabilities = ${expSl.toFixed(2)}% vs Reported ${surplusToLiabilitiesPct.toFixed(2)}%.`,
      refs: collectRefs("statutorySurplus", "policyholderLiabilities", "surplusToLiabilitiesPct"),
    });
  }

  // ── 2. MODIFIED DURATION GAP, DV01 & REDINGTON CONVEXITY IMMUNIZATION ──
  // RT144-01: Never silently default laRatio=1 when investedAssets<=0 or policyholderLiabilities<=0!
  const hasInvalidBalanceSheet =
    (investedAssets !== undefined && investedAssets <= 0) ||
    (policyholderLiabilities !== undefined && policyholderLiabilities <= 0);
  const laRatio =
    investedAssets !== undefined && investedAssets > 0 && policyholderLiabilities !== undefined && policyholderLiabilities > 0
      ? policyholderLiabilities / investedAssets
      : !hasInvalidBalanceSheet
        ? 1
        : undefined;

  let effDurationGap = durationGapYrs;
  if (assetDurationYrs !== undefined && liabilityDurationYrs !== undefined && laRatio !== undefined) {
    const weightedGap = assetDurationYrs - laRatio * liabilityDurationYrs;
    const simpleGap = assetDurationYrs - liabilityDurationYrs;
    const durGapLabel = getRef("durationGapYrs")?.label ?? "";
    const labelRequiresWeighted = /\b(?:weighted|surplus)\b/i.test(durGapLabel);
    if (durationGapYrs !== undefined) {
      const diffWeighted = Math.abs(durationGapYrs - weightedGap);
      const diffSimple = Math.abs(durationGapYrs - simpleGap);
      // RT144-08: Require exact L/A-weighted formula when explicitly labeled weighted/surplus; warn when falling back to unweighted simple gap!
      if (!labelRequiresWeighted && diffSimple < diffWeighted && Math.abs(weightedGap - simpleGap) > 0.08) {
        const variance = durationGapYrs - simpleGap;
        const simpleOk = Math.abs(variance) <= 0.08;
        addCheck({
          id: "ALM-DUR-GAP-PROOF",
          kind: "ALM_DURATION_CONVEXITY",
          sheetName: getRef("durationGapYrs")?.sheet ?? primarySheet,
          category: "Duration & Convexity Immunization",
          title: "Modified Duration Gap Proof (D_A − (L/A)·D_L)",
          expectedValue: weightedGap,
          actualValue: durationGapYrs,
          variance: durationGapYrs - weightedGap,
          unit: "YRS",
          currency,
          status: simpleOk ? "WARNING" : "FAIL",
          detail: simpleOk
            ? `WATCH: Reported Duration Gap (${durationGapYrs.toFixed(2)}y) matches unweighted D_A − D_L (${simpleGap.toFixed(2)}y) rather than surplus-weighted D_A − (L/A)·D_L (${weightedGap.toFixed(2)}y, L/A=${laRatio.toFixed(3)}).`
            : `Asset Dur (${assetDurationYrs.toFixed(2)}y) vs Liability Dur (${liabilityDurationYrs.toFixed(2)}y, L/A=${laRatio.toFixed(3)}) -> Expected Weighted Gap ${weightedGap.toFixed(2)}y vs Reported ${durationGapYrs.toFixed(2)}y.`,
          refs: collectRefs("assetDurationYrs", "liabilityDurationYrs", "durationGapYrs"),
        });
      } else {
        const variance = durationGapYrs - weightedGap;
        const pass = Math.abs(variance) <= 0.08;
        addCheck({
          id: "ALM-DUR-GAP-PROOF",
          kind: "ALM_DURATION_CONVEXITY",
          sheetName: getRef("durationGapYrs")?.sheet ?? primarySheet,
          category: "Duration & Convexity Immunization",
          title: "Modified Duration Gap Proof (D_A − (L/A)·D_L)",
          expectedValue: weightedGap,
          actualValue: durationGapYrs,
          variance,
          unit: "YRS",
          currency,
          status: pass ? "PASS" : "FAIL",
          detail: `Asset Dur (${assetDurationYrs.toFixed(2)}y) vs Liability Dur (${liabilityDurationYrs.toFixed(2)}y, L/A=${laRatio.toFixed(3)}) -> Expected Gap ${weightedGap.toFixed(2)}y vs Reported ${durationGapYrs.toFixed(2)}y.`,
          refs: collectRefs("assetDurationYrs", "liabilityDurationYrs", "durationGapYrs"),
        });
      }
    } else {
      effDurationGap = weightedGap;
    }
  }

  if (effDurationGap !== undefined) {
    const absGap = Math.abs(effDurationGap);
    const failCap = Math.max(3.0, maxDurationGapYrs * 2);
    const isFail = absGap > failCap;
    const isWarn = !isFail && absGap > maxDurationGapYrs;
    addCheck({
      id: "ALM-DUR-GAP-GATE",
      kind: "ALM_DURATION_CONVEXITY",
      sheetName: getRef("durationGapYrs")?.sheet ?? getRef("assetDurationYrs")?.sheet ?? primarySheet,
      category: "Duration & Convexity Immunization",
      title: `ALM Duration Gap Immunization Gate (|Gap| <= ${maxDurationGapYrs.toFixed(2)} yrs, FAIL > ${failCap.toFixed(1)} yrs)`,
      expectedValue: maxDurationGapYrs,
      actualValue: absGap,
      variance: absGap - maxDurationGapYrs,
      unit: "YRS",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `BREACH: Duration Gap (${effDurationGap.toFixed(2)} yrs) exceeds ${failCap.toFixed(1)} yr immunization limit — severe rate exposure!`
        : isWarn
          ? `WATCH: Duration Gap (${effDurationGap.toFixed(2)} yrs) exceeds ${maxDurationGapYrs.toFixed(2)} yr policy band.`
          : `PASS: Duration Gap (${effDurationGap >= 0 ? "+" : ""}${effDurationGap.toFixed(2)} yrs) sits cleanly within ±${maxDurationGapYrs.toFixed(2)} yr immunization band.`,
      refs: collectRefs("durationGapYrs", "assetDurationYrs", "liabilityDurationYrs"),
    });
  }

  // DV01 checks
  if (investedAssets !== undefined && assetDurationYrs !== undefined && assetDv01 !== undefined) {
    const expAssetDv01 = (investedAssets * assetDurationYrs) / 10000;
    const variance = assetDv01 - expAssetDv01;
    const dvTol = Math.max(500, Math.abs(expAssetDv01) * 0.02);
    const pass = Math.abs(variance) <= dvTol;
    addCheck({
      id: "ALM-ASSET-DV01",
      kind: "ALM_DURATION_CONVEXITY",
      sheetName: getRef("assetDv01")?.sheet ?? primarySheet,
      category: "Duration & Convexity Immunization",
      title: "Asset Portfolio DV01 Proof (Invested Assets × Asset Duration / 10,000)",
      expectedValue: expAssetDv01,
      actualValue: assetDv01,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Expected Asset DV01 = ${formatAlmMoney(expAssetDv01, currency)} vs Reported ${formatAlmMoney(assetDv01, currency)}.`,
      refs: collectRefs("investedAssets", "assetDurationYrs", "assetDv01"),
    });
  }
  if (policyholderLiabilities !== undefined && liabilityDurationYrs !== undefined && liabilityDv01 !== undefined) {
    const expLiabDv01 = (policyholderLiabilities * liabilityDurationYrs) / 10000;
    const variance = liabilityDv01 - expLiabDv01;
    const dvTol = Math.max(500, Math.abs(expLiabDv01) * 0.02);
    const pass = Math.abs(variance) <= dvTol;
    addCheck({
      id: "ALM-LIAB-DV01",
      kind: "ALM_DURATION_CONVEXITY",
      sheetName: getRef("liabilityDv01")?.sheet ?? primarySheet,
      category: "Duration & Convexity Immunization",
      title: "Liability Reserve DV01 Proof (Policyholder Liabilities × Liability Duration / 10,000)",
      expectedValue: expLiabDv01,
      actualValue: liabilityDv01,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Expected Liability DV01 = ${formatAlmMoney(expLiabDv01, currency)} vs Reported ${formatAlmMoney(liabilityDv01, currency)}.`,
      refs: collectRefs("policyholderLiabilities", "liabilityDurationYrs", "liabilityDv01"),
    });
  }
  if (assetDv01 !== undefined && liabilityDv01 !== undefined && netSurplusDv01 !== undefined) {
    const expNet = assetDv01 - liabilityDv01;
    const variance = netSurplusDv01 - expNet;
    const dvTol = Math.max(500, Math.max(Math.abs(assetDv01), Math.abs(liabilityDv01)) * 0.01);
    const pass = Math.abs(variance) <= dvTol;
    addCheck({
      id: "ALM-NET-DV01",
      kind: "ALM_DURATION_CONVEXITY",
      sheetName: getRef("netSurplusDv01")?.sheet ?? primarySheet,
      category: "Duration & Convexity Immunization",
      title: "Net Surplus DV01 Proof (Asset DV01 − Liability DV01)",
      expectedValue: expNet,
      actualValue: netSurplusDv01,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Asset DV01 (${formatAlmMoney(assetDv01, currency)}) − Liability DV01 (${formatAlmMoney(liabilityDv01, currency)}) = ${formatAlmMoney(expNet, currency)} vs Reported ${formatAlmMoney(netSurplusDv01, currency)}.`,
      refs: collectRefs("assetDv01", "liabilityDv01", "netSurplusDv01"),
    });
  }

  // Redington Convexity Immunization
  let effConvGap = convexityGap;
  if (assetConvexity !== undefined && liabilityConvexity !== undefined && laRatio !== undefined) {
    const wConvGap = assetConvexity - laRatio * liabilityConvexity;
    const sConvGap = assetConvexity - liabilityConvexity;
    const convLabel = getRef("convexityGap")?.label ?? "";
    const labelReqW = /\b(?:weighted|surplus)\b/i.test(convLabel);
    if (convexityGap !== undefined) {
      const diffW = Math.abs(convexityGap - wConvGap);
      const diffS = Math.abs(convexityGap - sConvGap);
      const convTol = Math.max(1.0, Math.abs(wConvGap) * 0.02);
      if (!labelReqW && diffS < diffW && Math.abs(wConvGap - sConvGap) > convTol) {
        const simpleOk = diffS <= Math.max(1.0, Math.abs(sConvGap) * 0.02);
        addCheck({
          id: "ALM-CONVEXITY-PROOF",
          kind: "ALM_DURATION_CONVEXITY",
          sheetName: getRef("convexityGap")?.sheet ?? primarySheet,
          category: "Duration & Convexity Immunization",
          title: "Net Convexity Gap Proof (C_A − (L/A)·C_L)",
          expectedValue: wConvGap,
          actualValue: convexityGap,
          variance: convexityGap - wConvGap,
          unit: "CONV",
          currency,
          status: simpleOk ? "WARNING" : "FAIL",
          detail: simpleOk
            ? `WATCH: Reported Convexity Gap (${convexityGap.toFixed(2)}) uses unweighted C_A − C_L (${sConvGap.toFixed(2)}) instead of surplus-weighted C_A − (L/A)·C_L (${wConvGap.toFixed(2)}).`
            : `Expected Weighted Convexity Gap = ${wConvGap.toFixed(2)} vs Reported ${convexityGap.toFixed(2)}.`,
          refs: collectRefs("assetConvexity", "liabilityConvexity", "convexityGap"),
        });
      } else {
        const variance = convexityGap - wConvGap;
        const pass = Math.abs(variance) <= convTol;
        addCheck({
          id: "ALM-CONVEXITY-PROOF",
          kind: "ALM_DURATION_CONVEXITY",
          sheetName: getRef("convexityGap")?.sheet ?? primarySheet,
          category: "Duration & Convexity Immunization",
          title: "Net Convexity Gap Proof (C_A − (L/A)·C_L)",
          expectedValue: wConvGap,
          actualValue: convexityGap,
          variance,
          unit: "CONV",
          currency,
          status: pass ? "PASS" : "FAIL",
          detail: `Expected Convexity Gap = ${wConvGap.toFixed(2)} vs Reported ${convexityGap.toFixed(2)}.`,
          refs: collectRefs("assetConvexity", "liabilityConvexity", "convexityGap"),
        });
      }
    } else {
      effConvGap = wConvGap;
    }
  }
  if (effConvGap !== undefined) {
    const isFail = effConvGap < -25;
    const isWarn = !isFail && effConvGap < 0;
    addCheck({
      id: "ALM-REDINGTON-CONVEXITY",
      kind: "ALM_DURATION_CONVEXITY",
      sheetName: getRef("convexityGap")?.sheet ?? getRef("assetConvexity")?.sheet ?? primarySheet,
      category: "Duration & Convexity Immunization",
      title: "Redington Surplus Convexity Immunization Gate (Net Convexity >= 0, FAIL < -25)",
      expectedValue: 0,
      actualValue: effConvGap,
      variance: effConvGap,
      unit: "CONV",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `BREACH: Severe negative convexity gap (${effConvGap.toFixed(2)}) — callable/MBS asset prepayment risk exposes surplus to large parallel shifts!`
        : isWarn
          ? `WATCH: Modest negative convexity gap (${effConvGap.toFixed(2)}) violates strict Redington positive-convexity immunization.`
          : `PASS: Positive convexity surplus (${effConvGap >= 0 ? "+" : ""}${effConvGap.toFixed(2)}) satisfies Redington immunization.`,
      refs: collectRefs("convexityGap", "assetConvexity", "liabilityConvexity"),
    });
  }

  // ── 3. INVESTMENT SPREAD COMPRESSION & ±100 BPS INTEREST-RATE SHOCKS ──
  let effSpreadBps = netInvestmentSpreadBps;
  if (portfolioYieldPct !== undefined && creditedRatePct !== undefined) {
    const expSpread = (portfolioYieldPct - creditedRatePct) * 100;
    effSpreadBps = effSpreadBps ?? expSpread;
    if (netInvestmentSpreadBps !== undefined) {
      const variance = netInvestmentSpreadBps - expSpread;
      const pass = Math.abs(variance) <= 2.0;
      addCheck({
        id: "ALM-SPREAD-PROOF",
        kind: "ALM_SHOCK_SPREAD",
        sheetName: getRef("netInvestmentSpreadBps")?.sheet ?? primarySheet,
        category: "Yield Spread & Rate Shocks",
        title: "Net Investment Spread Proof ((Portfolio Yield − Credited Rate) × 100 bps)",
        expectedValue: expSpread,
        actualValue: netInvestmentSpreadBps,
        variance,
        unit: "BPS",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `(${portfolioYieldPct.toFixed(2)}% − ${creditedRatePct.toFixed(2)}%) × 100 = ${expSpread.toFixed(1)} bps vs Reported ${netInvestmentSpreadBps.toFixed(1)} bps.`,
        refs: collectRefs("portfolioYieldPct", "creditedRatePct", "netInvestmentSpreadBps"),
      });
    }
  }
  if (effSpreadBps !== undefined) {
    const isFail = effSpreadBps < 0;
    const isWarn = !isFail && effSpreadBps < minSpreadBps;
    addCheck({
      id: "ALM-SPREAD-GATE",
      kind: "ALM_SHOCK_SPREAD",
      sheetName: getRef("netInvestmentSpreadBps")?.sheet ?? getRef("portfolioYieldPct")?.sheet ?? primarySheet,
      category: "Yield Spread & Rate Shocks",
      title: `Earned-vs-Credited Spread Cushion Gate (>= ${minSpreadBps.toFixed(0)} bps, FAIL < 0 bps)`,
      expectedValue: minSpreadBps,
      actualValue: effSpreadBps,
      variance: effSpreadBps - minSpreadBps,
      unit: "BPS",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `SPREAD INVERSION BREACH: Net Investment Spread (${effSpreadBps.toFixed(1)} bps) is negative — portfolio earns less than policyholder credited guarantees!`
        : isWarn
          ? `WATCH: Net Investment Spread (${effSpreadBps.toFixed(1)} bps) is compressed below ${minSpreadBps.toFixed(0)} bps target.`
          : `PASS: Positive Net Investment Spread (${effSpreadBps.toFixed(1)} bps >= ${minSpreadBps.toFixed(0)} bps).`,
      refs: collectRefs("netInvestmentSpreadBps", "portfolioYieldPct", "creditedRatePct"),
    });
  }

  // ±100 bps Taylor-2nd-Order Surplus Impact proofs
  const hasAsymmetricConvexity = (assetConvexity !== undefined) !== (liabilityConvexity !== undefined);
  if (hasAsymmetricConvexity && (surplusImpactUp100 !== undefined || surplusImpactDown100 !== undefined)) {
    warnings.push(
      `Only one side of convexity (${assetConvexity !== undefined ? "Asset Convexity" : "Liability Convexity"}) was disclosed; ±100 bps shock proofs omitted the partial convexity term.`,
    );
  }
  const hasExplicitMat = options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0;
  const checkShock = (dy: number, actual: number | undefined, id: string, label: string, key: FieldKey) => {
    if (actual === undefined) return;
    if (
      investedAssets !== undefined &&
      investedAssets > 0 &&
      policyholderLiabilities !== undefined &&
      policyholderLiabilities > 0 &&
      assetDurationYrs !== undefined &&
      liabilityDurationYrs !== undefined
    ) {
      const lin = (-assetDurationYrs * investedAssets + liabilityDurationYrs * policyholderLiabilities) * dy;
      const conv =
        assetConvexity !== undefined && liabilityConvexity !== undefined
          ? 0.5 * (assetConvexity * investedAssets - liabilityConvexity * policyholderLiabilities) * dy * dy
          : 0;
      const exp = lin + conv;
      const variance = actual - exp;
      // RT144-09: Respect explicit options.materiality when tighter than auto-scaled floor; downgrade to WARNING when convexity is asymmetric!
      const tol = hasExplicitMat ? moneyTol : Math.max(moneyTol, Math.abs(exp) * 0.05, scaleBase * 0.0005);
      const pass = Math.abs(variance) <= tol;
      addCheck({
        id,
        kind: "ALM_SHOCK_SPREAD",
        sheetName: getRef(key)?.sheet ?? primarySheet,
        category: "Yield Spread & Rate Shocks",
        title: `${label} Surplus Impact Proof (Duration + Convexity Taylor Expansion)`,
        expectedValue: exp,
        actualValue: actual,
        variance,
        unit: "MONEY",
        currency,
        status: !pass ? "FAIL" : hasAsymmetricConvexity ? "WARNING" : "PASS",
        detail: `${label} Analytical ΔSurplus = ${formatAlmMoney(exp, currency)} vs Reported ${formatAlmMoney(actual, currency)}${hasAsymmetricConvexity ? " (WARNING: only one convexity side disclosed; 2nd-order convexity term omitted)" : ""}.`,
        refs: collectRefs(key, "investedAssets", "policyholderLiabilities", "assetDurationYrs", "liabilityDurationYrs"),
      });
    }
    // RT144-03: Always evaluate post-shock solvency whenever effSurplus is known, including when starting surplus <= 0!
    if (effSurplus !== undefined) {
      const postSurplus = effSurplus + actual;
      const drawdownPct = effSurplus > 0 ? (-actual / effSurplus) * 100 : 100;
      const isFail = postSurplus <= 0;
      const isWarn = !isFail && drawdownPct > 25;
      addCheck({
        id: `${id}-SOLVENCY`,
        kind: "ALM_SHOCK_SPREAD",
        sheetName: getRef(key)?.sheet ?? primarySheet,
        category: "Yield Spread & Rate Shocks",
        title: `Post-${label} Shock Statutory Surplus Solvency Gate`,
        expectedValue: Math.max(0, effSurplus * 0.75),
        actualValue: postSurplus,
        variance: postSurplus - Math.max(0, effSurplus * 0.75),
        unit: "MONEY",
        currency,
        status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
        detail: isFail
          ? `STRESS INSOLVENCY: ${label} shock leaves statutory surplus <= 0 (post-shock surplus ${formatAlmMoney(postSurplus, currency)})!`
          : isWarn
            ? `WATCH: ${label} shock reduces statutory surplus by ${drawdownPct.toFixed(1)}% (> 25% guideline).`
            : `PASS: Post-${label} surplus remains healthy at ${formatAlmMoney(postSurplus, currency)}.`,
        refs: collectRefs(key, "statutorySurplus"),
      });
    }
  };
  checkShock(0.01, surplusImpactUp100, "ALM-SHOCK-UP100", "+100 bps", "surplusImpactUp100");
  checkShock(-0.01, surplusImpactDown100, "ALM-SHOCK-DN100", "-100 bps", "surplusImpactDown100");

  // ── 4. REGULATORY CAPITAL (NAIC RBC / SOLVENCY II SCR) & CFT LIQUIDITY ──
  // RT144-01: Explicit FAIL checks on non-positive regulatory denominators!
  if (aclRbc !== undefined && aclRbc <= 0) {
    addCheck({
      id: "ALM-RBC-DENOM-NONPOS",
      kind: "ALM_CAPITAL_CFT",
      sheetName: getRef("aclRbc")?.sheet ?? primarySheet,
      category: "Regulatory Capital & CFT Liquidity",
      title: "Authorized Control Level (ACL) RBC Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: aclRbc,
      variance: aclRbc,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `ACL RBC (${formatAlmMoney(aclRbc, currency)}) is <= 0 — NAIC RBC ratio cannot be validated.`,
      refs: collectRefs("aclRbc"),
    });
  }
  if (solvencyScr !== undefined && solvencyScr <= 0) {
    addCheck({
      id: "ALM-SCR-DENOM-NONPOS",
      kind: "ALM_CAPITAL_CFT",
      sheetName: getRef("solvencyScr")?.sheet ?? primarySheet,
      category: "Regulatory Capital & CFT Liquidity",
      title: "Solvency II SCR Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: solvencyScr,
      variance: solvencyScr,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Solvency Capital Requirement (${formatAlmMoney(solvencyScr, currency)}) is <= 0 — Solvency II coverage ratio cannot be validated.`,
      refs: collectRefs("solvencyScr"),
    });
  }
  if (netCashOutflows12m !== undefined && netCashOutflows12m <= 0) {
    addCheck({
      id: "ALM-CFT-DENOM-NONPOS",
      kind: "ALM_CAPITAL_CFT",
      sheetName: getRef("netCashOutflows12m")?.sheet ?? primarySheet,
      category: "Regulatory Capital & CFT Liquidity",
      title: "CFT 12M Stressed Net Cash Outflows Must Be Strictly Positive",
      expectedValue: 1,
      actualValue: netCashOutflows12m,
      variance: netCashOutflows12m,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `12M Net Cash Outflows (${formatAlmMoney(netCashOutflows12m, currency)}) is <= 0 — CFT liquidity coverage ratio cannot be validated.`,
      refs: collectRefs("netCashOutflows12m"),
    });
  }
  let effRbcPct = naicRbcRatioPct;
  if (totalAdjustedCapital !== undefined && aclRbc !== undefined && aclRbc > 0) {
    const expRbc = (totalAdjustedCapital / aclRbc) * 100;
    effRbcPct = effRbcPct ?? expRbc;
    if (naicRbcRatioPct !== undefined) {
      const variance = naicRbcRatioPct - expRbc;
      const pass = Math.abs(variance) <= 1.0;
      addCheck({
        id: "ALM-RBC-PROOF",
        kind: "ALM_CAPITAL_CFT",
        sheetName: getRef("naicRbcRatioPct")?.sheet ?? primarySheet,
        category: "Regulatory Capital & CFT Liquidity",
        title: "NAIC RBC Ratio Proof (Total Adjusted Capital / ACL RBC)",
        expectedValue: expRbc,
        actualValue: naicRbcRatioPct,
        variance,
        unit: "PCT",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `TAC (${formatAlmMoney(totalAdjustedCapital, currency)}) / ACL RBC (${formatAlmMoney(aclRbc, currency)}) = ${expRbc.toFixed(1)}% vs Reported ${naicRbcRatioPct.toFixed(1)}%.`,
        refs: collectRefs("totalAdjustedCapital", "aclRbc", "naicRbcRatioPct"),
      });
    }
  }
  if (effRbcPct !== undefined) {
    const isFail = effRbcPct < 200;
    const isWarn = !isFail && effRbcPct < minRbcPct;
    addCheck({
      id: "ALM-RBC-GATE",
      kind: "ALM_CAPITAL_CFT",
      sheetName: getRef("naicRbcRatioPct")?.sheet ?? primarySheet,
      category: "Regulatory Capital & CFT Liquidity",
      title: `NAIC Risk-Based Capital (RBC) Gate (>= ${minRbcPct.toFixed(0)}%, FAIL < 200% CAL)`,
      expectedValue: minRbcPct,
      actualValue: effRbcPct,
      variance: effRbcPct - minRbcPct,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `NAIC COMPANY ACTION LEVEL BREACH: RBC Ratio (${effRbcPct.toFixed(1)}%) < 200% statutory threshold!`
        : isWarn
          ? `WATCH: NAIC RBC Ratio (${effRbcPct.toFixed(1)}%) is below internal target ${minRbcPct.toFixed(0)}%.`
          : `PASS: NAIC RBC Ratio (${effRbcPct.toFixed(1)}%) exceeds ${minRbcPct.toFixed(0)}% target.`,
      refs: collectRefs("naicRbcRatioPct", "totalAdjustedCapital", "aclRbc"),
    });
  }

  let effScrPct = solvency2RatioPct;
  if (eligibleOwnFunds !== undefined && solvencyScr !== undefined && solvencyScr > 0) {
    const expScr = (eligibleOwnFunds / solvencyScr) * 100;
    effScrPct = effScrPct ?? expScr;
    if (solvency2RatioPct !== undefined) {
      const variance = solvency2RatioPct - expScr;
      const pass = Math.abs(variance) <= 1.0;
      addCheck({
        id: "ALM-SCR-PROOF",
        kind: "ALM_CAPITAL_CFT",
        sheetName: getRef("solvency2RatioPct")?.sheet ?? primarySheet,
        category: "Regulatory Capital & CFT Liquidity",
        title: "Solvency II SCR Coverage Proof (Eligible Own Funds / SCR)",
        expectedValue: expScr,
        actualValue: solvency2RatioPct,
        variance,
        unit: "PCT",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `Own Funds (${formatAlmMoney(eligibleOwnFunds, currency)}) / SCR (${formatAlmMoney(solvencyScr, currency)}) = ${expScr.toFixed(1)}% vs Reported ${solvency2RatioPct.toFixed(1)}%.`,
        refs: collectRefs("eligibleOwnFunds", "solvencyScr", "solvency2RatioPct"),
      });
    }
  }
  if (effScrPct !== undefined) {
    const isFail = effScrPct < 100;
    const isWarn = !isFail && effScrPct < minScrPct;
    addCheck({
      id: "ALM-SCR-GATE",
      kind: "ALM_CAPITAL_CFT",
      sheetName: getRef("solvency2RatioPct")?.sheet ?? primarySheet,
      category: "Regulatory Capital & CFT Liquidity",
      title: `Solvency II SCR Coverage Gate (>= ${minScrPct.toFixed(0)}%, FAIL < 100%)`,
      expectedValue: minScrPct,
      actualValue: effScrPct,
      variance: effScrPct - minScrPct,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `SOLVENCY II BREACH: SCR Coverage (${effScrPct.toFixed(1)}%) < 100% regulatory minimum!`
        : isWarn
          ? `WATCH: Solvency II SCR Coverage (${effScrPct.toFixed(1)}%) is below target ${minScrPct.toFixed(0)}%.`
          : `PASS: Solvency II SCR Coverage (${effScrPct.toFixed(1)}%) exceeds ${minScrPct.toFixed(0)}% target.`,
      refs: collectRefs("solvency2RatioPct", "eligibleOwnFunds", "solvencyScr"),
    });
  }

  let effCftLiqPct = cftLiquidityPct;
  if (liquidAssets !== undefined && netCashOutflows12m !== undefined && netCashOutflows12m > 0) {
    const expLiq = (liquidAssets / netCashOutflows12m) * 100;
    effCftLiqPct = effCftLiqPct ?? expLiq;
    if (cftLiquidityPct !== undefined) {
      const variance = cftLiquidityPct - expLiq;
      const pass = Math.abs(variance) <= 1.0;
      addCheck({
        id: "ALM-CFT-LIQ-PROOF",
        kind: "ALM_CAPITAL_CFT",
        sheetName: getRef("cftLiquidityPct")?.sheet ?? primarySheet,
        category: "Regulatory Capital & CFT Liquidity",
        title: "CFT 12M Liquidity Coverage Proof (Liquid Assets / 12M Net Cash Outflows)",
        expectedValue: expLiq,
        actualValue: cftLiquidityPct,
        variance,
        unit: "PCT",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `Liquid Assets (${formatAlmMoney(liquidAssets, currency)}) / 12M Net Outflows (${formatAlmMoney(netCashOutflows12m, currency)}) = ${expLiq.toFixed(1)}% vs Reported ${cftLiquidityPct.toFixed(1)}%.`,
        refs: collectRefs("liquidAssets", "netCashOutflows12m", "cftLiquidityPct"),
      });
    }
  }
  if (effCftLiqPct !== undefined) {
    const isFail = effCftLiqPct < 100;
    const isWarn = !isFail && effCftLiqPct < 120;
    addCheck({
      id: "ALM-CFT-LIQ-GATE",
      kind: "ALM_CAPITAL_CFT",
      sheetName: getRef("cftLiquidityPct")?.sheet ?? primarySheet,
      category: "Regulatory Capital & CFT Liquidity",
      title: "Cash-Flow Testing (CFT) 12M Liquidity Gate (>= 120%, FAIL < 100%)",
      expectedValue: 120,
      actualValue: effCftLiqPct,
      variance: effCftLiqPct - 120,
      unit: "PCT",
      currency,
      status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
      detail: isFail
        ? `LIQUIDITY DEFICIT: CFT 12M Liquidity Coverage (${effCftLiqPct.toFixed(1)}%) < 100% — forced asset liquidation risk under surrender stress!`
        : isWarn
          ? `WATCH: CFT 12M Liquidity Coverage (${effCftLiqPct.toFixed(1)}%) is below 120% prudent cushion.`
          : `PASS: CFT 12M Liquidity Coverage (${effCftLiqPct.toFixed(1)}%) covers stressed policyholder outflows.`,
      refs: collectRefs("cftLiquidityPct", "liquidAssets", "netCashOutflows12m"),
    });
  }

  // ── 5. KEY RATE DURATION (KRD) TENOR BUCKET SCHEDULE ──
  let sumAssetKrd: number | undefined;
  let sumLiabilityKrd: number | undefined;
  let maxAbsKrdGap: number | undefined;
  if (krdBuckets.length > 0) {
    const seenTenors = new Set<string>();
    const dupes: string[] = [];
    const dupeRefs: AlmCellRef[] = [];
    const tableIds = new Set<number>();
    let sAsset = 0;
    let sLiab = 0;
    let hasAsset = false;
    let hasLiab = false;
    let worstGap = 0;
    let worstTenor = "";
    let worstRefs: AlmCellRef[] = [];

    for (let i = 0; i < krdBuckets.length; i++) {
      const b = krdBuckets[i]!;
      const bSheet = b.refs?.assetKrd?.sheet ?? b.refs?.liabilityKrd?.sheet ?? b.refs?.krdGap?.sheet ?? primarySheet;
      const tIdx = b.tableIdx ?? 0;
      tableIds.add(tIdx);
      // RT144-05: Scope duplicate tenor checks per tableIdx so 2 KRD tables on the same sheet don't collide!
      const tKey = `${bSheet.toLowerCase()}#${tIdx}:${b.tenor.toLowerCase().replace(/\s+/g, "")}`;
      if (seenTenors.has(tKey)) {
        dupes.push(b.tenor);
        const rRef = b.refs?.assetKrd ?? b.refs?.liabilityKrd ?? b.refs?.krdGap;
        if (rRef) dupeRefs.push(rRef);
      }
      seenTenors.add(tKey);

      if (b.assetKrd !== undefined) {
        sAsset += b.assetKrd;
        hasAsset = true;
      }
      if (b.liabilityKrd !== undefined) {
        sLiab += b.liabilityKrd;
        hasLiab = true;
      }

      // RT144-02: Verify per-bucket Net DV01 = Asset DV01 - Liability DV01 whenever all three are present!
      if (b.assetDv01 !== undefined && b.liabilityDv01 !== undefined && b.netDv01 !== undefined) {
        const expRowDv = b.assetDv01 - b.liabilityDv01;
        const varDv = b.netDv01 - expRowDv;
        const dvTol = Math.max(500, Math.max(Math.abs(b.assetDv01), Math.abs(b.liabilityDv01)) * 0.01);
        if (Math.abs(varDv) > dvTol) {
          addCheck({
            id: `ALM-KRD-ROW-DV01-${i + 1}`,
            kind: "ALM_KRD_SCHEDULE",
            sheetName: bSheet,
            category: "Key Rate Duration (KRD) Profile",
            title: `KRD Bucket "${b.tenor}" Net DV01 Footing Mismatch`,
            expectedValue: expRowDv,
            actualValue: b.netDv01,
            variance: varDv,
            unit: "MONEY",
            currency,
            status: "FAIL",
            detail: `Tenor ${b.tenor}: Asset DV01 (${formatAlmMoney(b.assetDv01, currency)}) − Liability DV01 (${formatAlmMoney(b.liabilityDv01, currency)}) = ${formatAlmMoney(expRowDv, currency)} vs Reported Net DV01 ${formatAlmMoney(b.netDv01, currency)}.`,
            refs: [b.refs?.assetDv01, b.refs?.liabilityDv01, b.refs?.netDv01].filter((x): x is AlmCellRef => Boolean(x)),
          });
        }
      }

      const effRowGap =
        b.krdGap ??
        (b.assetKrd !== undefined && b.liabilityKrd !== undefined ? b.assetKrd - b.liabilityKrd : undefined);

      if (b.assetKrd !== undefined && b.liabilityKrd !== undefined && b.krdGap !== undefined) {
        const expSimple = b.assetKrd - b.liabilityKrd;
        const expWeighted = laRatio !== undefined ? b.assetKrd - laRatio * b.liabilityKrd : expSimple;
        const bestExp = Math.abs(b.krdGap - expWeighted) < Math.abs(b.krdGap - expSimple) ? expWeighted : expSimple;
        const variance = b.krdGap - bestExp;
        if (Math.abs(variance) > 0.05) {
          addCheck({
            id: `ALM-KRD-ROW-GAP-${i + 1}`,
            kind: "ALM_KRD_SCHEDULE",
            sheetName: bSheet,
            category: "Key Rate Duration (KRD) Profile",
            title: `KRD Bucket "${b.tenor}" Gap Mismatch`,
            expectedValue: bestExp,
            actualValue: b.krdGap,
            variance,
            unit: "YRS",
            currency,
            status: "FAIL",
            detail: `Tenor ${b.tenor}: Expected KRD Gap ${bestExp.toFixed(2)}y vs Reported ${b.krdGap.toFixed(2)}y.`,
            refs: [b.refs?.assetKrd, b.refs?.liabilityKrd, b.refs?.krdGap].filter((x): x is AlmCellRef => Boolean(x)),
          });
        }
      }

      // RT144-02 + RT144-11: Track standalone krdGap too AND preserve cell refs for worst tenor!
      if (effRowGap !== undefined && Math.abs(effRowGap) >= Math.abs(worstGap)) {
        worstGap = effRowGap;
        worstTenor = b.tenor;
        worstRefs = [b.refs?.krdGap, b.refs?.assetKrd, b.refs?.liabilityKrd].filter((x): x is AlmCellRef => Boolean(x));
      }
    }

    if (dupes.length > 0) {
      addCheck({
        id: "ALM-KRD-DUPES",
        kind: "ALM_KRD_SCHEDULE",
        sheetName: krdBuckets[0]?.refs?.assetKrd?.sheet ?? primarySheet,
        category: "Key Rate Duration (KRD) Profile",
        title: "Duplicate Key Rate Duration Tenor Buckets Detected",
        unit: "YRS",
        currency,
        status: "FAIL",
        detail: `Duplicate KRD tenor buckets (${dupes.join(", ")}) double-count yield curve sensitivity.`,
        refs: dupeRefs,
      });
    }

    if (hasAsset) sumAssetKrd = sAsset;
    if (hasLiab) sumLiabilityKrd = sLiab;
    maxAbsKrdGap = Math.abs(worstGap);

    if (worstTenor) {
      const failCap = Math.max(2.5, maxKrdBucketGapYrs * 2.5);
      const isFail = maxAbsKrdGap > failCap;
      const isWarn = !isFail && maxAbsKrdGap > maxKrdBucketGapYrs;
      addCheck({
        id: "ALM-KRD-BUCKET-GATE",
        kind: "ALM_KRD_SCHEDULE",
        sheetName: worstRefs[0]?.sheet ?? krdBuckets[0]?.refs?.assetKrd?.sheet ?? primarySheet,
        category: "Key Rate Duration (KRD) Profile",
        title: `Max Single-Tenor KRD Twist Exposure Gate (<= ${maxKrdBucketGapYrs.toFixed(2)} yrs, FAIL > ${failCap.toFixed(1)} yrs)`,
        expectedValue: maxKrdBucketGapYrs,
        actualValue: maxAbsKrdGap,
        variance: maxAbsKrdGap - maxKrdBucketGapYrs,
        unit: "YRS",
        currency,
        status: isFail ? "FAIL" : isWarn ? "WARNING" : "PASS",
        detail: isFail
          ? `CURVE TWIST BREACH: Tenor "${worstTenor}" KRD gap (${worstGap.toFixed(2)}y) exceeds ${failCap.toFixed(1)}y — unhedged yield-curve steepening/flattening exposure!`
          : isWarn
            ? `WATCH: Tenor "${worstTenor}" KRD gap (${worstGap.toFixed(2)}y) exceeds ${maxKrdBucketGapYrs.toFixed(2)}y bucket limit.`
            : `PASS: Largest KRD bucket mismatch is "${worstTenor}" (${worstGap >= 0 ? "+" : ""}${worstGap.toFixed(2)}y) across ${krdBuckets.length} tenors.`,
        refs: worstRefs,
      });
    }

    // Per-table KRD Total footings (Asset KRD, Liability KRD, KRD Gap, Asset/Liab/Net DV01!)
    for (let ti = 0; ti < krdFootings.length; ti++) {
      const kf = krdFootings[ti]!;
      const slice = krdBuckets.slice(kf.start, kf.end);
      const idSuf = krdFootings.length > 1 ? `-${ti + 1}` : "";
      if (kf.assetKrd) {
        const sA = slice.reduce((a, b) => a + (b.assetKrd ?? 0), 0);
        const variance = sA - kf.assetKrd.value;
        addCheck({
          id: `ALM-KRD-FOOT-ASSET${idSuf}`,
          kind: "ALM_KRD_SCHEDULE",
          sheetName: kf.assetKrd.ref.sheet,
          category: "Key Rate Duration (KRD) Profile",
          title: `Asset KRD Bucket Sum Footing${krdFootings.length > 1 ? ` (${kf.sheet})` : ""}`,
          expectedValue: sA,
          actualValue: kf.assetKrd.value,
          variance,
          unit: "YRS",
          currency,
          status: Math.abs(variance) <= 0.08 ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} Asset KRDs (${sA.toFixed(2)}y) vs Reported Total (${kf.assetKrd.value.toFixed(2)}y).`,
          refs: [kf.assetKrd.ref],
        });
      }
      if (kf.liabilityKrd) {
        const sL = slice.reduce((a, b) => a + (b.liabilityKrd ?? 0), 0);
        const variance = sL - kf.liabilityKrd.value;
        addCheck({
          id: `ALM-KRD-FOOT-LIAB${idSuf}`,
          kind: "ALM_KRD_SCHEDULE",
          sheetName: kf.liabilityKrd.ref.sheet,
          category: "Key Rate Duration (KRD) Profile",
          title: `Liability KRD Bucket Sum Footing${krdFootings.length > 1 ? ` (${kf.sheet})` : ""}`,
          expectedValue: sL,
          actualValue: kf.liabilityKrd.value,
          variance,
          unit: "YRS",
          currency,
          status: Math.abs(variance) <= 0.08 ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} Liability KRDs (${sL.toFixed(2)}y) vs Reported Total (${kf.liabilityKrd.value.toFixed(2)}y).`,
          refs: [kf.liabilityKrd.ref],
        });
      }
      // RT144-02: Verify Total KRD Gap & Total Asset/Liab/Net DV01 footings!
      if (kf.krdGap) {
        const sG = slice.reduce((a, b) => a + (b.krdGap ?? ((b.assetKrd ?? 0) - (b.liabilityKrd ?? 0))), 0);
        const variance = sG - kf.krdGap.value;
        addCheck({
          id: `ALM-KRD-FOOT-GAP${idSuf}`,
          kind: "ALM_KRD_SCHEDULE",
          sheetName: kf.krdGap.ref.sheet,
          category: "Key Rate Duration (KRD) Profile",
          title: `Total KRD Gap Bucket Sum Footing${krdFootings.length > 1 ? ` (${kf.sheet})` : ""}`,
          expectedValue: sG,
          actualValue: kf.krdGap.value,
          variance,
          unit: "YRS",
          currency,
          status: Math.abs(variance) <= 0.08 ? "PASS" : "FAIL",
          detail: `Sum of ${slice.length} KRD Gaps (${sG.toFixed(2)}y) vs Reported Total Gap (${kf.krdGap.value.toFixed(2)}y).`,
          refs: [kf.krdGap.ref],
        });
      }
      if (kf.assetDv01 && slice.some((b) => b.assetDv01 !== undefined)) {
        const sADv = slice.reduce((a, b) => a + (b.assetDv01 ?? 0), 0);
        const variance = sADv - kf.assetDv01.value;
        const dvTol = Math.max(500, Math.abs(sADv) * 0.01);
        addCheck({
          id: `ALM-KRD-FOOT-ASSET-DV01${idSuf}`,
          kind: "ALM_KRD_SCHEDULE",
          sheetName: kf.assetDv01.ref.sheet,
          category: "Key Rate Duration (KRD) Profile",
          title: `Total KRD Asset DV01 Footing${krdFootings.length > 1 ? ` (${kf.sheet})` : ""}`,
          expectedValue: sADv,
          actualValue: kf.assetDv01.value,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= dvTol ? "PASS" : "FAIL",
          detail: `Sum of bucket Asset DV01s (${formatAlmMoney(sADv, currency)}) vs Reported Total (${formatAlmMoney(kf.assetDv01.value, currency)}).`,
          refs: [kf.assetDv01.ref],
        });
      }
      if (kf.liabilityDv01 && slice.some((b) => b.liabilityDv01 !== undefined)) {
        const sLDv = slice.reduce((a, b) => a + (b.liabilityDv01 ?? 0), 0);
        const variance = sLDv - kf.liabilityDv01.value;
        const dvTol = Math.max(500, Math.abs(sLDv) * 0.01);
        addCheck({
          id: `ALM-KRD-FOOT-LIAB-DV01${idSuf}`,
          kind: "ALM_KRD_SCHEDULE",
          sheetName: kf.liabilityDv01.ref.sheet,
          category: "Key Rate Duration (KRD) Profile",
          title: `Total KRD Liability DV01 Footing${krdFootings.length > 1 ? ` (${kf.sheet})` : ""}`,
          expectedValue: sLDv,
          actualValue: kf.liabilityDv01.value,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= dvTol ? "PASS" : "FAIL",
          detail: `Sum of bucket Liability DV01s (${formatAlmMoney(sLDv, currency)}) vs Reported Total (${formatAlmMoney(kf.liabilityDv01.value, currency)}).`,
          refs: [kf.liabilityDv01.ref],
        });
      }
      if (kf.netDv01 && slice.some((b) => b.netDv01 !== undefined)) {
        const sNDv = slice.reduce((a, b) => a + (b.netDv01 ?? 0), 0);
        const variance = sNDv - kf.netDv01.value;
        const dvTol = Math.max(500, Math.max(Math.abs(sNDv), Math.abs(kf.netDv01.value)) * 0.01);
        addCheck({
          id: `ALM-KRD-FOOT-NET-DV01${idSuf}`,
          kind: "ALM_KRD_SCHEDULE",
          sheetName: kf.netDv01.ref.sheet,
          category: "Key Rate Duration (KRD) Profile",
          title: `Total KRD Net DV01 Footing${krdFootings.length > 1 ? ` (${kf.sheet})` : ""}`,
          expectedValue: sNDv,
          actualValue: kf.netDv01.value,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= dvTol ? "PASS" : "FAIL",
          detail: `Sum of bucket Net DV01s (${formatAlmMoney(sNDv, currency)}) vs Reported Total (${formatAlmMoney(kf.netDv01.value, currency)}).`,
          refs: [kf.netDv01.ref],
        });
      }
    }

    // RT144-05: Reconcile KRD sum to top-level Modified Duration ONLY when there is a single KRD table (`tableIds.size === 1`)!
    if (tableIds.size === 1 && hasAsset && assetDurationYrs !== undefined) {
      const variance = sAsset - assetDurationYrs;
      addCheck({
        id: "ALM-KRD-TO-ASSET-DUR",
        kind: "ALM_KRD_SCHEDULE",
        sheetName: getRef("assetDurationYrs")?.sheet ?? primarySheet,
        category: "Key Rate Duration (KRD) Profile",
        title: "Sum of Asset KRDs Reconciliation to Total Asset Modified Duration",
        expectedValue: assetDurationYrs,
        actualValue: sAsset,
        variance,
        unit: "YRS",
        currency,
        status: Math.abs(variance) <= 0.15 ? "PASS" : "FAIL",
        detail: `Sum of Asset KRDs (${sAsset.toFixed(2)}y) vs Total Asset Modified Duration (${assetDurationYrs.toFixed(2)}y).`,
        refs: collectRefs("assetDurationYrs"),
      });
    }
    if (tableIds.size === 1 && hasLiab && liabilityDurationYrs !== undefined) {
      const variance = sLiab - liabilityDurationYrs;
      addCheck({
        id: "ALM-KRD-TO-LIAB-DUR",
        kind: "ALM_KRD_SCHEDULE",
        sheetName: getRef("liabilityDurationYrs")?.sheet ?? primarySheet,
        category: "Key Rate Duration (KRD) Profile",
        title: "Sum of Liability KRDs Reconciliation to Total Liability Modified Duration",
        expectedValue: liabilityDurationYrs,
        actualValue: sLiab,
        variance,
        unit: "YRS",
        currency,
        status: Math.abs(variance) <= 0.15 ? "PASS" : "FAIL",
        detail: `Sum of Liability KRDs (${sLiab.toFixed(2)}y) vs Total Liability Modified Duration (${liabilityDurationYrs.toFixed(2)}y).`,
        refs: collectRefs("liabilityDurationYrs"),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const totalChecks = checks.length;

  let almScore = 100;
  if (totalChecks === 0) {
    almScore = 0;
  } else {
    const failPenalty = failCount * Math.max(12, Math.round(65 / Math.max(totalChecks, 1)));
    const warnPenalty = warningCount * 4;
    almScore = Math.max(0, Math.min(100, 100 - failPenalty - warnPenalty));
    const hasCritical = checks.some(
      (c) =>
        c.status === "FAIL" &&
        (c.id === "ALM-SOLVENCY-GATE" ||
          c.id === "ALM-SPREAD-GATE" ||
          c.id === "ALM-RBC-GATE" ||
          c.id === "ALM-SCR-GATE" ||
          c.id === "ALM-CFT-LIQ-GATE" ||
          c.id.endsWith("-SOLVENCY") ||
          c.kind === "ALM_EVAL_ERROR"),
    );
    if (hasCritical) almScore = Math.min(almScore, 55);
  }

  const almGrade: InsuranceAlmMetrics["almGrade"] =
    almScore >= 95 ? "A+" : almScore >= 88 ? "A" : almScore >= 80 ? "B+" : almScore >= 70 ? "B" : almScore >= 58 ? "C" : almScore >= 45 ? "D" : "F";
  const overallStatus: InsuranceAlmAuditReport["overallStatus"] =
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
      investedAssets,
      policyholderLiabilities,
      statutorySurplus: effSurplus,
      assetToLiabilityPct: effAlPct,
      surplusToLiabilitiesPct,
      assetDurationYrs,
      liabilityDurationYrs,
      durationGapYrs: effDurationGap,
      assetConvexity,
      liabilityConvexity,
      convexityGap: effConvGap,
      assetDv01,
      liabilityDv01,
      netSurplusDv01,
      portfolioYieldPct,
      creditedRatePct,
      netInvestmentSpreadBps: effSpreadBps,
      surplusImpactUp100,
      surplusImpactDown100,
      totalAdjustedCapital,
      aclRbc,
      naicRbcRatioPct: effRbcPct,
      eligibleOwnFunds,
      solvencyScr,
      solvency2RatioPct: effScrPct,
      liquidAssets,
      netCashOutflows12m,
      cftLiquidityPct: effCftLiqPct,
      krdBucketCount: krdBuckets.length,
      sumAssetKrd,
      sumLiabilityKrd,
      maxAbsKrdGap,
      almScore,
      almGrade,
    },
    checks,
    krdBuckets,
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
  // RT144-11: Escape backslashes BEFORE pipes so trailing "\\" cannot break GFM table delimiters!
  return escMdInline(s).replace(/\\/g, "\\\\").replace(/\|/g, "\\|");
}

export function renderInsuranceAlmMarkdown(
  report: InsuranceAlmAuditReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const fm = (v?: number) => formatAlmMoney(v, m.currency);
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fy = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)} yrs` : "—");
  const fbps = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)} bps` : "—");

  const lines: string[] = [
    `# Crossfoot Institutional Insurance ALM, Key Rate Duration & Solvency Immunization Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${escMdInline(report.version)} (Enterprise Super-Engine #32 · 1,670 Canonical Functions)`,
    `- **Source:** \`${escMdInline(report.sourceName)}\` (${report.sourceKind.toUpperCase()})`,
    ...(engagement?.clientName ? [`- **Insurer / Entity:** ${escMdInline(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Valuation Date / Period:** ${escMdInline(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${escMdInline(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${escMdInline(engagement.reviewer)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.almScore}/100 (${m.almGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive Insurance ALM, Immunization & Capital Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| Invested Assets / Policyholder Liabilities | ${fm(m.investedAssets)} / ${fm(m.policyholderLiabilities)} |`,
    `| Statutory Surplus & Asset/Liab Coverage | ${fm(m.statutorySurplus)} / ${fp(m.assetToLiabilityPct)} |`,
    `| Asset / Liability Modified Duration & Gap | ${fy(m.assetDurationYrs)} / ${fy(m.liabilityDurationYrs)} / ${fy(m.durationGapYrs)} |`,
    `| Net Surplus DV01 & Convexity Gap | ${fm(m.netSurplusDv01)} / ${m.convexityGap !== undefined ? m.convexityGap.toFixed(2) : "—"} |`,
    `| Portfolio Yield / Credited Rate / Spread | ${fp(m.portfolioYieldPct)} / ${fp(m.creditedRatePct)} / ${fbps(m.netInvestmentSpreadBps)} |`,
    `| ±100 bps Surplus Shock Impact (+100 / -100) | ${fm(m.surplusImpactUp100)} / ${fm(m.surplusImpactDown100)} |`,
    `| NAIC RBC / Solvency II SCR / CFT Liquidity | ${fp(m.naicRbcRatioPct)} / ${fp(m.solvency2RatioPct)} / ${fp(m.cftLiquidityPct)} |`,
    "",
  ];

  if (report.krdBuckets.length > 0) {
    lines.push("## Key Rate Duration (KRD) Tenor Bucket Profile", "");
    lines.push("| Tenor Bucket | Asset KRD (yrs) | Liability KRD (yrs) | KRD Gap (yrs) | Net DV01 |");
    lines.push("|---|---:|---:|---:|---:|");
    for (const b of report.krdBuckets) {
      lines.push(
        `| ${escMdCell(b.tenor)} | ${b.assetKrd !== undefined ? b.assetKrd.toFixed(2) : "—"} | ${b.liabilityKrd !== undefined ? b.liabilityKrd.toFixed(2) : "—"} | ${b.krdGap !== undefined ? b.krdGap.toFixed(2) : "—"} | ${fm(b.netDv01)} |`,
      );
    }
    lines.push(
      `| **Total** | **${m.sumAssetKrd !== undefined ? m.sumAssetKrd.toFixed(2) : "—"}** | **${m.sumLiabilityKrd !== undefined ? m.sumLiabilityKrd.toFixed(2) : "—"}** | — | — |`,
      "",
    );
  }

  lines.push("## Deterministic Immunization, Stress & Regulatory Proofs", "");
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
    "*Automated deterministic tie-out by Crossfoot (100% local, zero-upload). Not an actuarial certification or statutory opinion.*",
  );
  return lines.join("\n");
}
