/**
 * Crossfoot v15.1.0 — Enterprise Platform Super-Engine #29 (1,640 CANONICAL FUNCTIONS!):
 * Institutional Basel III / IV Bank Capital Adequacy, CET1 / Tier 1 / Total Capital Waterfall,
 * RWA Density & 72.5% Output Floor, SLR / LCR / NSFR & CCAR Stress Capital Buffer (SCB) Engine
 *
 * Deterministic, zero-upload verification of Bank Pillar 3 Disclosures, FR Y-9C / Call Report
 * Capital Models, CCAR / DFAST Stress Test Submissions & Multi-Portfolio RWA Schedules:
 *  1. Regulatory Capital Stack & Ratio Proofs (Basel III / CRR3 / US Reg Q):
 *     CET1 Capital = Common Equity − Regulatory Deductions (Goodwill / Intangibles / DTAs);
 *     Tier 1 Capital = CET1 Capital + Additional Tier 1 (AT1 / CoCo / Perpetual Preferred);
 *     Total Regulatory Capital = Tier 1 Capital + Tier 2 Capital (Subordinated Debt + Qualifying ACL);
 *     CET1 Ratio = CET1 / Total RWA × 100; Tier 1 Ratio = Tier 1 / Total RWA × 100;
 *     Total Capital Ratio = Total Capital / Total RWA × 100;
 *     Combined Buffer Requirement = max(CCB 2.5%, SCB) + G-SIB Surcharge + Countercyclical Buffer (CCyB);
 *     CET1 MDA Headroom (bps) = (CET1 Ratio − (4.5% + Combined Buffer)) × 100 (CRITICAL FAIL < 0 bps!)
 *  2. Risk-Weighted Assets (RWA) Decomposition & Basel IV 72.5% Output Floor:
 *     Total RWA = Credit Risk RWA + Market Risk RWA + Operational Risk RWA + CVA Risk RWA;
 *     RWA Density (%) = Total RWA / Total Assets (or Total Exposure) × 100;
 *     Basel IV Output Floor RWA = Standardized RWA × Output Floor % (default 72.5%);
 *     Binding Output Floor Guard (flags FAIL when reported Total RWA understates Output Floor RWA!)
 *  3. Leverage (SLR) & Liquidity Ratios (LCR / NSFR):
 *     Supplementary Leverage Ratio (SLR %) = Tier 1 Capital / Total Leverage Exposure × 100 (Floor >= 3.0% / 5.0% eSLR);
 *     Liquidity Coverage Ratio (LCR %) = HQLA / Total Net Cash Outflows (30-Day) × 100 (CRITICAL FAIL < 100%);
 *     Net Stable Funding Ratio (NSFR %) = Available Stable Funding (ASF) / Required Stable Funding (RSF) × 100 (CRITICAL FAIL < 100%)
 *  4. CCAR / DFAST Severely Adverse Stress Test & SCB Bridge:
 *     Peak-to-Trough CET1 Drawdown (bps) = (Starting CET1 Ratio − Minimum Stressed CET1 Ratio) × 100;
 *     Minimum Stressed CET1 Ratio Statutory Floor (CRITICAL FAIL < 4.5%);
 *     Implied Stress Capital Buffer (SCB %) = max(2.5%, Peak-to-Trough Drawdown % + 4Q Planned Dividend Add-On %)
 *  5. Multi-Segment / Portfolio RWA & Exposure Schedule (XLSX & PDF):
 *     Per-Segment RWA Proof (Exposure × Avg Risk Weight = Modeled/Effective RWA),
 *     Basel Max Risk Weight Cap (0%..1,250%), Per-Segment Output Floor Proof,
 *     Duplicate Segment Guard & Schedule Total Footing back to Summary Total RWA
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

export interface BaselCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type BaselCheckKind =
  | "BASEL_EVAL_ERROR"
  | "BASEL_CAPITAL_STACK"
  | "BASEL_RWA_FLOOR"
  | "BASEL_LIQUIDITY_LEVERAGE"
  | "BASEL_STRESS_CCAR"
  | "BASEL_SEGMENT_SCHEDULE";

export interface BaselAuditCheck {
  id: string;
  kind: BaselCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "BPS" | "MULT";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: BaselCellRef[];
}

export interface BaselSegmentRow {
  segmentName: string;
  row: number;
  approach?: string;
  exposureEad?: number;
  avgRiskWeightPct?: number;
  modeledRwa?: number;
  standardizedRwa?: number;
  floorAdjustedRwa?: number;
  allocatedCet1?: number;
  refs?: Partial<
    Record<
      "exposureEad" | "avgRiskWeightPct" | "modeledRwa" | "standardizedRwa" | "floorAdjustedRwa" | "allocatedCet1",
      BaselCellRef
    >
  >;
}

export interface BaselCapitalMetrics {
  currency: string;
  // Regulatory Capital Stack
  commonEquity?: number;
  regulatoryDeductions?: number;
  cet1Capital?: number;
  at1Capital?: number;
  tier1Capital?: number;
  tier2Capital?: number;
  totalCapital?: number;
  // RWA & Output Floor
  creditRiskRwa?: number;
  marketRiskRwa?: number;
  operationalRiskRwa?: number;
  cvaRiskRwa?: number;
  irbRwa?: number;
  standardizedRwa?: number;
  outputFloorRwa?: number;
  totalRwa?: number;
  totalAssets?: number;
  rwaDensityPct?: number;
  // Capital Ratios & Buffers
  cet1RatioPct?: number;
  tier1RatioPct?: number;
  totalCapitalRatioPct?: number;
  ccbPct?: number;
  scbPct?: number;
  gsibSurchargePct?: number;
  ccybPct?: number;
  requiredCet1Pct?: number;
  cet1HeadroomBps?: number;
  // Leverage & Liquidity
  totalLeverageExposure?: number;
  slrPct?: number;
  hqla?: number;
  netCashOutflows?: number;
  lcrPct?: number;
  asf?: number;
  rsf?: number;
  nsfrPct?: number;
  // CCAR / DFAST Stress
  stressedCet1Pct?: number;
  cet1DrawdownBps?: number;
  plannedDividendAddOnPct?: number;
  impliedScbPct?: number;
  // Segment Schedule Aggregates
  segmentCount: number;
  segmentTotalExposure?: number;
  segmentTotalRwa?: number;
  segmentTotalStdRwa?: number;
  segmentWaRiskWeightPct?: number;
  // Overall Score
  baselScore: number;
  baselGrade: "A+" | "A" | "B+" | "B" | "C" | "D" | "F";
}

export interface BaselCapitalAuditOptions {
  minCet1Pct?: number; // Default 4.5% statutory Pillar 1 minimum
  minSlrPct?: number; // Default 3.0% Basel III SLR (5.0% US G-SIB eSLR)
  minLcrPct?: number; // Default 100.0%
  minNsfrPct?: number; // Default 100.0%
  outputFloorPct?: number; // Default 72.5% Basel IV Standardized Output Floor
  currency?: string;
  materiality?: number;
}

export interface BaselCapitalAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "none";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: BaselCapitalMetrics;
  checks: BaselAuditCheck[];
  segments: BaselSegmentRow[];
  warnings: string[];
}

type FieldKey =
  | "commonEquity"
  | "regulatoryDeductions"
  | "cet1Capital"
  | "at1Capital"
  | "tier1Capital"
  | "tier2Capital"
  | "totalCapital"
  | "creditRiskRwa"
  | "marketRiskRwa"
  | "operationalRiskRwa"
  | "cvaRiskRwa"
  | "irbRwa"
  | "standardizedRwa"
  | "outputFloorRwa"
  | "totalRwa"
  | "totalAssets"
  | "rwaDensityPct"
  | "cet1RatioPct"
  | "tier1RatioPct"
  | "totalCapitalRatioPct"
  | "ccbPct"
  | "scbPct"
  | "gsibSurchargePct"
  | "ccybPct"
  | "requiredCet1Pct"
  | "cet1HeadroomBps"
  | "totalLeverageExposure"
  | "slrPct"
  | "hqla"
  | "netCashOutflows"
  | "lcrPct"
  | "asf"
  | "rsf"
  | "nsfrPct"
  | "stressedCet1Pct"
  | "cet1DrawdownBps"
  | "plannedDividendAddOnPct";

interface ExtractedField {
  value: number;
  ref: BaselCellRef;
  score: number;
}

const KNOWN_ISO_CCY_SRC =
  "(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|INR|KRW|BRL|MXN|TWD|SEK|NOK|DKK|ZAR|PLN|AED|SAR|NZD)";

const EXPLICIT_BASEL_SHEET_RE =
  /(?:^|[\s_\-/])(?:basel|cet1|rwa|capital[\s_-]*(?:adequacy|stack|ratio|waterfall|plan)|pillar[\s_-]*3|ccar|dfast|lcr|nsfr|slr|reg(?:ulatory)?[\s_-]*cap(?:ital)?|fr[\s_-]*y[\s_-]*9c)(?:$|[\s_\-/])/i;

const CORE_UNAMBIGUOUS_BASEL_ANCHORS = new Set<FieldKey>([
  "cet1Capital",
  "cet1RatioPct",
  "tier1Capital",
  "tier1RatioPct",
  "totalRwa",
  "standardizedRwa",
  "outputFloorRwa",
  "creditRiskRwa",
  "marketRiskRwa",
  "operationalRiskRwa",
  "cvaRiskRwa",
  "irbRwa",
  "rwaDensityPct",
  "slrPct",
  "totalLeverageExposure",
  "hqla",
  "lcrPct",
  "nsfrPct",
  "scbPct",
  "gsibSurchargePct",
  "stressedCet1Pct",
]);

const PCT_FIELDS = new Set<FieldKey>([
  "rwaDensityPct",
  "cet1RatioPct",
  "tier1RatioPct",
  "totalCapitalRatioPct",
  "ccbPct",
  "scbPct",
  "gsibSurchargePct",
  "ccybPct",
  "requiredCet1Pct",
  "slrPct",
  "lcrPct",
  "nsfrPct",
  "stressedCet1Pct",
  "plannedDividendAddOnPct",
]);

const BPS_FIELDS = new Set<FieldKey>(["cet1HeadroomBps", "cet1DrawdownBps"]);

const MONETARY_FIELDS = new Set<FieldKey>([
  "commonEquity",
  "regulatoryDeductions",
  "cet1Capital",
  "at1Capital",
  "tier1Capital",
  "tier2Capital",
  "totalCapital",
  "creditRiskRwa",
  "marketRiskRwa",
  "operationalRiskRwa",
  "cvaRiskRwa",
  "irbRwa",
  "standardizedRwa",
  "outputFloorRwa",
  "totalRwa",
  "totalAssets",
  "totalLeverageExposure",
  "hqla",
  "netCashOutflows",
  "asf",
  "rsf",
]);

const RATIO_ONLY_GUARD_RE = /(?:\bratio\b|\bpct\b|\bpercent(?:age)?\b|%|\bbps\b|\bbasis\s*points?\b|\bheadroom\b|\bbuffer\b|\bsurcharge\b|\bdrawdown\b|\bdensity\b|\bminimum\b|\brequired\b)/i;

const FIELD_PATTERNS: Array<{ key: FieldKey; patterns: RegExp[]; anti?: RegExp }> = [
  // Capital Ratios (match before monetary capital fields so "CET1 Ratio (%)" never binds to cet1Capital!)
  {
    key: "stressedCet1Pct",
    patterns: [
      /\b(?:min(?:imum)?\s*)?(?:stressed|severely\s*adverse|ccar|dfast)\s*(?:cet[\s-]*1|common\s*equity\s*tier[\s-]*1)(?:\s*capital)?\s*(?:ratio|%|pct)?\b/i,
      /\b(?:cet[\s-]*1|common\s*equity\s*tier[\s-]*1)\s*(?:under\s*)?(?:severely\s*adverse|stress(?:ed)?)\s*(?:min(?:imum)?|trough)?\s*(?:ratio|%|pct)?\b/i,
    ],
    anti: /\b(?:drawdown|decline|drop|bps|basis\s*point|capital\s*\(?\$|rwa)\b/i,
  },
  {
    key: "cet1DrawdownBps",
    patterns: [
      /\b(?:peak[\s-]*to[\s-]*trough\s*)?(?:cet[\s-]*1|common\s*equity\s*tier[\s-]*1)\s*(?:stress\s*)?(?:drawdown|decline|depletion|drop)\b/i,
      /\b(?:ccar|dfast|stress)\s*(?:cet[\s-]*1)?\s*(?:drawdown|depletion)\b/i,
    ],
  },
  {
    key: "plannedDividendAddOnPct",
    patterns: [
      /\b(?:4q\s*|four[\s-]*quarter\s*)?planned\s*(?:common\s*)?dividend(?:s)?\s*(?:add[\s-]*on|buffer|%|pct|rate)?\b/i,
      /\bdividend\s*add[\s-]*on\b/i,
    ],
    anti: /\b(?:total\s*dividends?\s*paid|\$|amount)\b/i,
  },
  {
    key: "requiredCet1Pct",
    patterns: [
      /\b(?:total\s*)?(?:required|minimum\s*required|all[\s-]*in\s*(?:min(?:imum)?|required))\s*cet[\s-]*1(?:\s*ratio)?\b/i,
      /\bcet[\s-]*1\s*(?:requirement|mda\s*trigger|all[\s-]*in\s*minimum)\b/i,
    ],
    anti: /\b(?:headroom|surplus|excess|buffer\s*above|bps)\b/i,
  },
  {
    key: "cet1HeadroomBps",
    patterns: [
      /\bcet[\s-]*1\s*(?:mda\s*)?(?:headroom|excess|surplus|cushion|buffer\s*above\s*(?:min|mda|req))\b/i,
      /\bmda\s*(?:headroom|cushion|distance)\b/i,
    ],
  },
  {
    key: "scbPct",
    patterns: [
      /\bstress\s*capital\s*buffer\b/i,
      /\bscb\s*(?:\(%?\)|%|pct|rate|requirement)?$/i,
      /\b(?:fed|ccar)\s*scb\b/i,
    ],
    anti: /\bimplied\b/i,
  },
  {
    key: "ccbPct",
    patterns: [
      /\bcapital\s*conservation\s*buffer\b/i,
      /\bccb\s*(?:\(%?\)|%|pct|rate)?$/i,
    ],
  },
  {
    key: "gsibSurchargePct",
    patterns: [
      /\bg[\s-]*sib\s*(?:capital\s*)?(?:surcharge|buffer)\b/i,
      /\bd[\s-]*sib\s*(?:capital\s*)?(?:surcharge|buffer)\b/i,
      /\bsystemic\s*(?:risk\s*)?surcharge\b/i,
    ],
  },
  {
    key: "ccybPct",
    patterns: [
      /\bcounter[\s-]*cyclical\s*(?:capital\s*)?buffer\b/i,
      /\bccyb\s*(?:\(%?\)|%|pct|rate)?$/i,
    ],
  },
  {
    key: "cet1RatioPct",
    patterns: [
      /\b(?:common\s*equity\s*tier[\s-]*1|cet[\s-]*1)(?:\s*capital)?\s*ratio\b/i,
      /\bcet[\s-]*1\s*(?:\(%?\)|%|pct)\b/i,
    ],
    anti: /\b(?:stressed|adverse|required|minimum|min\b|target|headroom|surplus|buffer|drawdown|decline|surcharge)\b/i,
  },
  {
    key: "tier1RatioPct",
    patterns: [
      /\btier[\s-]*1(?:\s*capital)?\s*ratio\b/i,
      /\bt1\s*capital\s*ratio\b/i,
    ],
    anti: /\b(?:common\s*equity|cet[\s-]*1|additional|at[\s-]*1|leverage|slr|stressed|required|minimum|min\b|target)\b/i,
  },
  {
    key: "totalCapitalRatioPct",
    patterns: [
      /\btotal(?:\s*regulatory|\s*risk[\s-]*based)?\s*capital\s*ratio\b/i,
      /\b(?:car|crar)\s*(?:\(%?\)|%|pct|ratio)?$/i,
    ],
    anti: /\b(?:tier[\s-]*1|cet[\s-]*1|stressed|required|minimum|min\b|target)\b/i,
  },
  {
    key: "rwaDensityPct",
    patterns: [
      /\brwa\s*density\b/i,
      /\b(?:average|avg|weighted[\s-]*avg)\s*risk[\s-]*weight(?:\s*density)?\b/i,
      /\brwa\s*(?:to|\/)\s*(?:total\s*)?(?:assets|exposure)\b/i,
    ],
  },
  {
    key: "slrPct",
    patterns: [
      /\bsupplementary\s*leverage\s*ratio\b/i,
      /\b(?:basel(?:\s*iii)?|tier[\s-]*1)\s*leverage\s*ratio\b/i,
      /\b(?:e)?slr\s*(?:ratio|\(%?\)|%|pct)?$/i,
    ],
    anti: /\b(?:exposure|denominator|minimum|min\b|required|target)\b/i,
  },
  {
    key: "lcrPct",
    patterns: [
      /\bliquidity\s*coverage\s*ratio\b/i,
      /\blcr\s*(?:ratio|\(%?\)|%|pct)?$/i,
    ],
    anti: /\b(?:minimum|min\b|required|target|floor)\b/i,
  },
  {
    key: "nsfrPct",
    patterns: [
      /\bnet\s*stable\s*funding\s*ratio\b/i,
      /\bnsfr\s*(?:ratio|\(%?\)|%|pct)?$/i,
    ],
    anti: /\b(?:minimum|min\b|required|target|floor)\b/i,
  },
  // Monetary Capital Stack
  {
    key: "commonEquity",
    patterns: [
      /\b(?:total\s*)?(?:common\s*stockholders?['’]?\s*equity|common\s*shareholders?['’]?\s*equity|tangible\s*common\s*equity|gross\s*common\s*equity|gaap\s*common\s*equity)\b/i,
      /^common\s*equity(?:\s*\([^)]*\))?$/i,
    ],
    anti: /\b(?:tier[\s-]*1|cet[\s-]*1|ratio|%|pct|return|roe|per\s*share)\b/i,
  },
  {
    key: "regulatoryDeductions",
    patterns: [
      /\b(?:regulatory|cet[\s-]*1|capital)\s*(?:deductions?|adjustments?)(?:\s*\([^)]*\))?\b/i,
      /\bgoodwill\s*(?:&|and)\s*(?:intangible|dta)\s*deductions?\b/i,
      /\bless:\s*(?:regulatory\s*)?deductions?\b/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "cet1Capital",
    patterns: [
      /\b(?:common\s*equity\s*tier[\s-]*1|cet[\s-]*1)\s*capital\b/i,
      /^cet[\s-]*1(?:\s*\([^)]*\))?$/i,
    ],
    anti: /\b(?:ratio|%|pct|bps|headroom|surplus|buffer|surcharge|drawdown|stressed|required|minimum|allocated)\b/i,
  },
  {
    key: "at1Capital",
    patterns: [
      /\badditional\s*tier[\s-]*1(?:\s*capital)?\b/i,
      /\bat[\s-]*1\s*(?:capital|instruments?|preferred|coco)\b/i,
      /^at[\s-]*1(?:\s*\([^)]*\))?$/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "tier1Capital",
    patterns: [
      /\b(?:total\s*)?tier[\s-]*1\s*capital\b/i,
      /^tier[\s-]*1(?:\s*\([^)]*\))?$/i,
    ],
    anti: /\b(?:common\s*equity|cet[\s-]*1|additional|at[\s-]*1|ratio|%|pct|bps|leverage|slr|required|minimum)\b/i,
  },
  {
    key: "tier2Capital",
    patterns: [
      /\btier[\s-]*2(?:\s*capital)?\b/i,
      /\bt2\s*(?:capital|subordinated)\b/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "totalCapital",
    patterns: [
      /\btotal\s*(?:regulatory|qualifying|risk[\s-]*based)?\s*capital\b/i,
    ],
    anti: /\b(?:ratio|%|pct|bps|tier[\s-]*1|cet[\s-]*1|required|minimum|buffer|expenditure|capex|working\s*capital|invested\s*capital)\b/i,
  },
  // RWA Components & Output Floor
  {
    key: "creditRiskRwa",
    patterns: [
      /\bcredit\s*(?:risk\s*)?rwa\b/i,
      /\bcredit\s*risk[\s-]*weighted\s*assets?\b/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "marketRiskRwa",
    patterns: [
      /\bmarket\s*(?:risk\s*)?rwa\b/i,
      /\bmarket\s*risk[\s-]*weighted\s*assets?\b/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "operationalRiskRwa",
    patterns: [
      /\boperational\s*(?:risk\s*)?rwa\b/i,
      /\bop(?:erational)?\s*risk[\s-]*weighted\s*assets?\b/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "cvaRiskRwa",
    patterns: [
      /\bcva\s*(?:risk\s*)?rwa\b/i,
      /\bcredit\s*valuation\s*adjustment\s*rwa\b/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "outputFloorRwa",
    patterns: [
      /\b(?:basel\s*(?:iv|iii|3\.1)\s*)?output\s*floor\s*rwa\b/i,
      /\b(?:72\.5%?\s*)?floor(?:ed)?\s*(?:standardized\s*)?rwa\b/i,
    ],
    anti: /\b(?:add[\s-]*on|shortfall|ratio|%|pct)\b/i,
  },
  {
    key: "standardizedRwa",
    patterns: [
      /\bstandardized\s*(?:approach\s*)?(?:total\s*)?rwa\b/i,
      /\bstandardized\s*risk[\s-]*weighted\s*assets?\b/i,
      /\bsa[\s-]*rwa\b/i,
    ],
    anti: /\b(?:floor|ratio|%|pct|density)\b/i,
  },
  {
    key: "irbRwa",
    patterns: [
      /\b(?:advanced|internal|irb|modeled|pre[\s-]*floor)\s*(?:approach\s*)?rwa\b/i,
      /\birb\s*risk[\s-]*weighted\s*assets?\b/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "totalRwa",
    patterns: [
      /\btotal\s*(?:risk[\s-]*weighted\s*assets?|rwa)\b/i,
      /\brisk[\s-]*weighted\s*assets?\s*\(rwa\)\b/i,
      /^rwa(?:\s*\([^)]*\))?$/i,
    ],
    anti: /\b(?:credit|market|operational|cva|standardized|irb|modeled|floor|density|ratio|%|pct|stressed|segment)\b/i,
  },
  {
    key: "totalAssets",
    patterns: [
      /\btotal\s*(?:consolidated\s*|balance\s*sheet\s*)?assets\b/i,
    ],
    anti: /\b(?:risk[\s-]*weighted|rwa|leverage|exposure|liquid|hqla|ratio|%|pct|return|roa)\b/i,
  },
  // Leverage & Liquidity Inputs
  {
    key: "totalLeverageExposure",
    patterns: [
      /\btotal\s*(?:slr\s*|basel\s*)?leverage\s*(?:ratio\s*)?exposure\b/i,
      /\bslr\s*(?:denominator|exposure)\b/i,
      /\bleverage\s*exposure\s*measure\b/i,
    ],
    anti: /\b(?:ratio|%|pct)\b/i,
  },
  {
    key: "hqla",
    patterns: [
      /\b(?:total\s*)?(?:eligible\s*)?high[\s-]*quality\s*liquid\s*assets?\b/i,
      /\b(?:total\s*|eligible\s*)?hqla\b/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "netCashOutflows",
    patterns: [
      /\b(?:total\s*)?(?:30[\s-]*day\s*)?net\s*cash\s*outflows?\b/i,
      /\blcr\s*net\s*(?:cash\s*)?outflows?\b/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "asf",
    patterns: [
      /\b(?:total\s*)?available\s*stable\s*funding\b/i,
      /\b(?:total\s*)?asf(?:\s*\([^)]*\))?$/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
  },
  {
    key: "rsf",
    patterns: [
      /\b(?:total\s*)?required\s*stable\s*funding\b/i,
      /\b(?:total\s*)?rsf(?:\s*\([^)]*\))?$/i,
    ],
    anti: RATIO_ONLY_GUARD_RE,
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
    // RT141-03: Preserve allowYearLikeNumber, isZeroDash, isPercent, isBps & explicit scaleMultiplier!
    const parsed = parseFinancialNumber(trimmed, { allowYearLikeNumber: true });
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
  // LCR / NSFR can be 1.25 (= 125%) or 125 (= 125%)
  if (key === "lcrPct" || key === "nsfrPct") {
    if (rawVal > 0 && rawVal <= 5.0 && !/%/.test(label)) return rawVal * 100;
    return rawVal;
  }
  const labelSaysPct = /\(%|\bpct\b|\bpercent/i.test(label);
  if (key === "gsibSurchargePct" || key === "ccybPct" || key === "plannedDividendAddOnPct") {
    if (Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 0.15) return rawVal * 100;
    if (!labelSaysPct && Math.abs(rawVal) > 0 && Math.abs(rawVal) < 1) return rawVal * 100;
    return rawVal;
  }
  if (Math.abs(rawVal) > 0 && Math.abs(rawVal) <= 1.0 && !labelSaysPct) {
    return rawVal * 100;
  }
  if (Math.abs(rawVal) > 0 && Math.abs(rawVal) < 0.8 && labelSaysPct) {
    if (key === "cet1RatioPct" || key === "tier1RatioPct" || key === "totalCapitalRatioPct" || key === "rwaDensityPct" || key === "slrPct" || key === "stressedCet1Pct" || key === "requiredCet1Pct") {
      return rawVal * 100;
    }
  }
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
  if (/\(%|\bpct\b|\bpercent/i.test(label)) return rawVal * 100;
  if (Math.abs(rawVal) > 0 && Math.abs(rawVal) < 1) return rawVal * 10000;
  return rawVal;
}

function detectCurrencyFromNumFmt(numFmt: string): string | undefined {
  const cleaned = numFmt.replace(/"[^"]*"/g, "");
  // RT141-07: Parse explicit bracketed currency tags like [$CAD], [$AUD], [$EUR-407], [$£-809] before bare $!
  const bracketMatches = cleaned.matchAll(/\[\$([^-\]]+)/g);
  for (const bm of bracketMatches) {
    const sym = bm[1]!.trim().toUpperCase();
    if (/^[A-Z]{3}$/.test(sym) && new RegExp(`^${KNOWN_ISO_CCY_SRC}$`).test(sym)) return sym;
    if (sym === "€") return "EUR";
    if (sym === "£") return "GBP";
    if (sym === "¥") return "JPY";
    if (sym === "C$" || sym === "CA$") return "CAD";
    if (sym === "A$" || sym === "AU$") return "AUD";
    if (sym === "S$" || sym === "SG$") return "SGD";
    if (sym === "HK$") return "HKD";
    if (sym === "NZ$") return "NZD";
    if (sym === "MX$") return "MXN";
    if (sym === "CHF") return "CHF";
  }
  if (/€/.test(cleaned)) return "EUR";
  if (/£/.test(cleaned)) return "GBP";
  if (/\$/.test(cleaned)) return "USD";
  return undefined;
}

function detectCurrencyFromTextStrict(txt: string): string | undefined {
  // RT141-07: Only trust ISO codes in explicit currency/unit contexts (avoids "SAR Filing" = Suspicious Activity Report!)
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
  if (/C\$|CA\$/.test(txt)) return "CAD";
  if (/A\$|AU\$/.test(txt)) return "AUD";
  return undefined;
}

function detectCurrency(wb?: XlsxWorkbookModel, pdf?: PdfExtractionResult, override?: string): string {
  if (override && /^[A-Z]{3}$/.test(override.trim().toUpperCase())) return override.trim().toUpperCase();
  if (wb) {
    // RT141-07: Prioritize explicit Basel sheets before generic sheets!
    const orderedSheets = [...wb.sheets].sort((a, b) => {
      const aExp = EXPLICIT_BASEL_SHEET_RE.test(a.name) ? 1 : 0;
      const bExp = EXPLICIT_BASEL_SHEET_RE.test(b.name) ? 1 : 0;
      return bExp - aExp;
    });
    for (const sheet of orderedSheets) {
      for (const cell of sheet.cells.values()) {
        if (typeof cell.cachedValue === "string") {
          const fromTxt = detectCurrencyFromTextStrict(cell.cachedValue);
          if (fromTxt) return fromTxt;
        }
        if (cell.numFmt) {
          const fromFmt = detectCurrencyFromNumFmt(cell.numFmt);
          if (fromFmt) return fromFmt;
        }
      }
    }
  }
  if (pdf) {
    const chunks: string[] = [];
    for (const t of pdf.tables) {
      chunks.push(t.title, t.bannerText ?? "", ...t.headers);
      for (const r of t.rows) {
        chunks.push(r.label);
        for (const c of r.cells) chunks.push(c.rawText);
      }
    }
    for (const nc of pdf.narrativeClaims) chunks.push(nc.label, nc.contextSnippet, nc.rawText);
    const joined = chunks.join("\n");
    const fromTxt = detectCurrencyFromTextStrict(joined);
    if (fromTxt) return fromTxt;
  }
  return "USD";
}

function detectRowScaleMultiplier(label: string, sheetBannerScale: number): number {
  const l = label.toLowerCase();
  if (/\(\s*(?:\$|€|£|usd|eur|gbp)?\s*(?:bn|b|billions?)\s*\)/i.test(l)) return 1e9;
  if (/\(\s*(?:\$|€|£|usd|eur|gbp)?\s*(?:mm|m|mn|millions?)\s*\)/i.test(l)) return 1e6;
  if (/\(\s*(?:\$|€|£|usd|eur|gbp)?\s*(?:k|thousands?|'000)\s*\)/i.test(l)) return 1e3;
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
  // Match Q1..Q4 2026 / 4Q26 / FY2026 / FY26 / 2026 / Dec 2026 / 12/31/2026
  const q1 = s.match(/\bQ([1-4])[\s'\-]*(?:20)?(\d{2})\b/i) ?? s.match(/\b([1-4])Q[\s'\-]*(?:20)?(\d{2})\b/i);
  if (q1) return (2000 + Number(q1[2])) * 10 + Number(q1[1]);
  const fy = s.match(/\b(?:FY|CY|YE)[\s'\-]*(?:20)?(\d{2})(?:E|A|P)?\b/i);
  if (fy) return (2000 + Number(fy[1])) * 10 + 5;
  const yr = s.match(/\b(20\d{2}|199\d)\b/);
  if (yr) return Number(yr[1]) * 10 + 5;
  return undefined;
}

const SEG_TOTAL_STOP_RE =
  /^(?:total(?:\s+(?:rwa|exposure|ead|portfolio|segments?|bank|group|consolidated|risk[\s-]*weighted))?|subtotal|grand\s*total|sum(?:\s+of\s+segments)?|consolidated\s*total|all\s*segments)(?:\s*\([^)]*\))?$/i;

function parseSheetFieldsAndSegments(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  segments: BaselSegmentRow[],
  isExplicitSheet: boolean,
  warnings: string[],
): void {
  const rawRowCount = sheet.rowCount || 200;
  const rawColCount = sheet.colCount || 20;
  const maxRow = Math.min(rawRowCount, 300);
  const maxCol = Math.min(rawColCount, 26);
  // RT141-16: Emit scope warning if sheet exceeds 300x26 scan cap!
  if (rawRowCount > 300 || rawColCount > 26) {
    warnings.push(
      `Sheet "${sheet.name}" (${rawRowCount}×${rawColCount}) exceeded scan bounds (300×26); rows/columns beyond 300×26 were not inspected.`,
    );
  }

  // Detect sheet-level scale banner from top 8 rows
  let bannerScale = 1;
  for (let r = 1; r <= Math.min(8, maxRow); r++) {
    for (let c = 1; c <= Math.min(8, maxCol); c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${r}`);
      if (typeof cell?.cachedValue === "string") {
        const sc = Number(detectScaleBanner(cell.cachedValue));
        if (Number.isFinite(sc) && sc > 1) {
          bannerScale = sc;
          break;
        }
      }
    }
    if (bannerScale > 1) break;
  }

  // RT141-08: Support MULTIPLE segment RWA schedules per sheet (e.g., Banking Book + Trading Book)!
  const segmentRowSet = new Set<number>();
  type SegColsMap = Partial<
    Record<
      "name" | "approach" | "exposureEad" | "avgRiskWeightPct" | "modeledRwa" | "standardizedRwa" | "floorAdjustedRwa" | "allocatedCet1",
      number
    >
  >;

  let rScan = 1;
  while (rScan <= maxRow) {
    const candidate: SegColsMap = {};
    let hits = 0;
    for (let c = 1; c <= maxCol; c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${rScan}`);
      const txt = typeof cell?.cachedValue === "string" ? normalizeLabel(cell.cachedValue) : "";
      if (!txt || txt.length > 60) continue;
      if (candidate.name === undefined && /\b(?:segment|portfolio|asset\s*class|exposure\s*class|business\s*(?:line|unit)|book|category)\b/i.test(txt)) {
        candidate.name = c;
      } else if (candidate.approach === undefined && /\b(?:approach|method|methodology|model)\b/i.test(txt)) {
        candidate.approach = c;
      } else if (
        candidate.exposureEad === undefined &&
        /\b(?:ead|exposure(?:\s*at\s*default)?|gross\s*exposure)\b/i.test(txt) &&
        !/(?:%|pct|density|ratio|share|change|yoy)/i.test(txt)
      ) {
        candidate.exposureEad = c;
        hits++;
      } else if (candidate.avgRiskWeightPct === undefined && /\b(?:risk[\s-]*weight|avg\s*rw|rw\s*%)\b/i.test(txt)) {
        candidate.avgRiskWeightPct = c;
        hits++;
      } else if (
        candidate.floorAdjustedRwa === undefined &&
        /\b(?:floor(?:ed|[\s-]*adj(?:usted)?)?\s*rwa|final\s*rwa|effective\s*rwa)\b/i.test(txt) &&
        !/(?:%|pct|density|ratio|share|change|yoy)/i.test(txt)
      ) {
        candidate.floorAdjustedRwa = c;
        hits++;
      } else if (
        candidate.standardizedRwa === undefined &&
        /\b(?:std|standardized|sa)\s*rwa\b/i.test(txt) &&
        !/(?:%|pct|density|ratio|share|change|yoy)/i.test(txt)
      ) {
        candidate.standardizedRwa = c;
        hits++;
      } else if (
        candidate.modeledRwa === undefined &&
        /\b(?:irb|modeled|internal|advanced|credit)?\s*rwa\b/i.test(txt) &&
        !/(?:%|pct|density|ratio|share|change|yoy|delta|diff)/i.test(txt)
      ) {
        candidate.modeledRwa = c;
        hits++;
      } else if (
        candidate.allocatedCet1 === undefined &&
        /\b(?:alloc(?:ated)?\s*cet[\s-]*1|cet[\s-]*1\s*(?:alloc|capital|req))\b/i.test(txt) &&
        !/(?:%|pct|ratio)/i.test(txt)
      ) {
        candidate.allocatedCet1 = c;
        hits++;
      }
    }
    if (
      candidate.name !== undefined &&
      hits >= 2 &&
      (candidate.modeledRwa !== undefined || candidate.standardizedRwa !== undefined || candidate.floorAdjustedRwa !== undefined)
    ) {
      const segHeaderRow = rScan;
      segmentRowSet.add(segHeaderRow);
      const colScale = (colIdx?: number): number => {
        if (colIdx === undefined) return bannerScale;
        const hCell = sheet.cells.get(`${colIndexToLetter(colIdx)}${segHeaderRow}`);
        const hTxt = typeof hCell?.cachedValue === "string" ? hCell.cachedValue : "";
        return detectRowScaleMultiplier(hTxt, bannerScale);
      };
      const eadScale = colScale(candidate.exposureEad);
      const modScale = colScale(candidate.modeledRwa);
      const stdScale = colScale(candidate.standardizedRwa);
      const flrScale = colScale(candidate.floorAdjustedRwa);
      const cet1Scale = colScale(candidate.allocatedCet1);

      let blankStreak = 0;
      let r = segHeaderRow + 1;
      for (; r <= maxRow; r++) {
        const nameAddr = `${colIndexToLetter(candidate.name)}${r}`;
        const nameCell = sheet.cells.get(nameAddr);
        const rawName = typeof nameCell?.cachedValue === "string" ? normalizeLabel(nameCell.cachedValue) : "";
        if (!rawName) {
          blankStreak++;
          if (blankStreak >= 2) break;
          continue;
        }
        blankStreak = 0;
        // RT141-08: Narrow total-row stopper so legitimate segments like "Total Return Swaps" are NOT truncated!
        if (SEG_TOTAL_STOP_RE.test(rawName)) {
          segmentRowSet.add(r);
          break;
        }
        segmentRowSet.add(r);
        const readCol = (colIdx: number | undefined, isPct: boolean, scale: number) => {
          if (colIdx === undefined) return { val: undefined, ref: undefined };
          const addr = `${colIndexToLetter(colIdx)}${r}`;
          const cell = sheet.cells.get(addr);
          const parsed = getParsedCellVal(cell);
          if (!parsed || parsed.isZeroDash) return { val: undefined, ref: undefined };
          const finalVal = isPct
            ? parsed.isPercent
              ? parsed.value
              : isPercentFormat(cell?.numFmt)
                ? parsed.value * 100
                : parsed.value > 0 && parsed.value <= 1.5
                  ? parsed.value * 100
                  : parsed.value
            : parsed.hasExplicitScale
              ? parsed.value
              : parsed.value * scale;
          return {
            val: finalVal,
            ref: { sheet: sheet.name, address: addr, label: rawName, sourceKind: "xlsx" as const },
          };
        };

        const ead = readCol(candidate.exposureEad, false, eadScale);
        const rw = readCol(candidate.avgRiskWeightPct, true, 1);
        const modRwa = readCol(candidate.modeledRwa, false, modScale);
        const stdRwa = readCol(candidate.standardizedRwa, false, stdScale);
        const flrRwa = readCol(candidate.floorAdjustedRwa, false, flrScale);
        const allocCet1 = readCol(candidate.allocatedCet1, false, cet1Scale);
        const appCell = candidate.approach !== undefined ? sheet.cells.get(`${colIndexToLetter(candidate.approach)}${r}`) : undefined;
        const approach = typeof appCell?.cachedValue === "string" ? normalizeLabel(appCell.cachedValue) : undefined;

        if (
          ead.val !== undefined ||
          modRwa.val !== undefined ||
          stdRwa.val !== undefined ||
          flrRwa.val !== undefined
        ) {
          const refs: BaselSegmentRow["refs"] = {};
          if (ead.ref) refs.exposureEad = ead.ref;
          if (rw.ref) refs.avgRiskWeightPct = rw.ref;
          if (modRwa.ref) refs.modeledRwa = modRwa.ref;
          if (stdRwa.ref) refs.standardizedRwa = stdRwa.ref;
          if (flrRwa.ref) refs.floorAdjustedRwa = flrRwa.ref;
          if (allocCet1.ref) refs.allocatedCet1 = allocCet1.ref;
          segments.push({
            segmentName: rawName,
            row: r,
            approach,
            exposureEad: ead.val,
            avgRiskWeightPct: rw.val,
            modeledRwa: modRwa.val,
            standardizedRwa: stdRwa.val,
            floorAdjustedRwa: flrRwa.val,
            allocatedCet1: allocCet1.val,
            refs,
          });
        }
      }
      rScan = r + 1;
      continue;
    }
    rScan++;
  }

  // RT141-04: Detect multi-period header row (e.g., Metric | FY2024 | FY2025 | FY2026) and prefer the LATEST period column consistently!
  let preferredPeriodCol: number | undefined;
  let bestPeriodCount = 0;
  for (let r = 1; r <= Math.min(12, maxRow); r++) {
    if (segmentRowSet.has(r)) continue;
    let pCount = 0;
    let maxRank = -1;
    let maxColIdx = -1;
    for (let c = 2; c <= Math.min(maxCol, 15); c++) {
      const cell = sheet.cells.get(`${colIndexToLetter(c)}${r}`);
      const raw = cell?.cachedValue !== undefined ? String(cell.cachedValue) : "";
      const rank = parsePeriodSortRank(raw);
      if (rank !== undefined) {
        pCount++;
        if (rank > maxRank) {
          maxRank = rank;
          maxColIdx = c;
        }
      }
    }
    if (pCount >= 2 && pCount > bestPeriodCount && maxColIdx > 0) {
      bestPeriodCount = pCount;
      preferredPeriodCol = maxColIdx;
    }
  }

  // Second pass: scan key-value summary rows
  for (let r = 1; r <= maxRow; r++) {
    if (segmentRowSet.has(r)) continue;
    for (let c = 1; c <= Math.min(maxCol - 1, 10); c++) {
      const labelAddr = `${colIndexToLetter(c)}${r}`;
      const labelCell = sheet.cells.get(labelAddr);
      if (typeof labelCell?.cachedValue !== "string") continue;
      const label = normalizeLabel(labelCell.cachedValue);
      const key = matchFieldKey(label);
      if (!key) continue;

      let valCell: XlsxCellModel | undefined;
      let valAddr = "";
      let parsedVal: CellNumericParse | undefined;

      // RT141-04: If multi-period header exists to the right of this label, check preferredPeriodCol first!
      if (preferredPeriodCol !== undefined && preferredPeriodCol > c) {
        const pAddr = `${colIndexToLetter(preferredPeriodCol)}${r}`;
        const pCell = sheet.cells.get(pAddr);
        const pParsed = getParsedCellVal(pCell);
        if (pParsed && !pParsed.isZeroDash) {
          valCell = pCell;
          valAddr = pAddr;
          parsedVal = pParsed;
        }
      }

      if (!valCell || !parsedVal) {
        for (let dc = 1; dc <= 4 && c + dc <= maxCol; dc++) {
          const candAddr = `${colIndexToLetter(c + dc)}${r}`;
          const cand = sheet.cells.get(candAddr);
          const p = getParsedCellVal(cand);
          // RT141-03: Skip isZeroDash ("—") placeholders so we keep scanning to the real numeric column!
          if (p && !p.isZeroDash) {
            valCell = cand;
            valAddr = candAddr;
            parsedVal = p;
            break;
          }
          if (p?.isZeroDash) continue;
          if (typeof cand?.cachedValue === "string" && cand.cachedValue.trim().length > 1 && !/^[-—–n\/a]+$/i.test(cand.cachedValue.trim())) {
            if (!/^(?:\$|€|£|%|bps|x|\$m|\$b|\$bn|\$mm|usd|eur|gbp)$/i.test(cand.cachedValue.trim())) {
              break;
            }
          }
        }
      }
      if (!parsedVal || !valCell) continue;

      // Guard: monetary fields must NOT pick up percentage/bps-formatted cells!
      if (MONETARY_FIELDS.has(key) && (isPercentFormat(valCell.numFmt) || parsedVal.isPercent || parsedVal.isBps)) continue;

      let finalVal = parsedVal.value;
      if (PCT_FIELDS.has(key)) {
        finalVal = normalizePctValue(parsedVal.value, valCell.numFmt, label, key, parsedVal.isPercent);
      } else if (BPS_FIELDS.has(key)) {
        finalVal = normalizeBpsValue(parsedVal.value, valCell.numFmt, label, parsedVal.isPercent, parsedVal.isBps);
      } else if (MONETARY_FIELDS.has(key)) {
        // RT141-03: Never double-scale cells whose string value already had an explicit suffix ($150M)!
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

function pdfCellMonetaryValue(cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number], rowLabel: string, tblScale: number): number {
  const raw = Number(cell.parsed.valueMicro) / 1_000_000;
  // RT141-01: extractPdfFinancials() ALREADY scales parsed.valueMicro by parsed.scaleMultiplier!
  // Only apply additional scale if parsed.scaleMultiplier === 1n (unscaled):
  if (cell.parsed.scaleMultiplier > 1n) return raw;
  if (cell.appliedScale > 1n) return raw * Number(cell.appliedScale);
  if (cell.scaleSource === "none") return raw * detectRowScaleMultiplier(rowLabel, tblScale);
  return raw;
}

function parsePdfBasel(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  segments: BaselSegmentRow[],
): void {
  let docScale = 1;
  for (const tbl of pdf.tables) {
    const s = Math.max(Number(tbl.bannerScale) || 1, Number(detectScaleBanner(`${tbl.title} ${tbl.bannerText ?? ""}`)) || 1);
    if (s > docScale) docScale = s;
  }

  for (let ti = 0; ti < pdf.tables.length; ti++) {
    const tbl = pdf.tables[ti]!;
    const pageLabel = `Page ${tbl.page}`;
    const tblScale = Math.max(docScale, Number(tbl.bannerScale) || 1, Number(detectScaleBanner(`${tbl.title} ${tbl.bannerText ?? ""}`)) || 1);

    // Check if this table is a multi-segment RWA schedule
    const hdrs = tbl.headers.map((h) => normalizeLabel(h));
    // RT141-08: Detect whether headers[0] is the leading label column vs numeric colIndex 0!
    const allCellCols = tbl.rows.flatMap((r) => r.cells.map((c) => c.colIndex));
    const minCellCol = allCellCols.length > 0 ? Math.min(...allCellCols) : 0;
    const firstHdrIsLabel =
      hdrs.length > 0 &&
      /\b(?:segment|portfolio|asset\s*class|exposure\s*class|business\s*(?:line|unit)|book|category|metric|line\s*item)\b/i.test(hdrs[0]!);
    const hdrToCellOffset = firstHdrIsLabel && minCellCol === 0 ? -1 : 0;

    let eadCol = -1;
    let rwCol = -1;
    let modCol = -1;
    let stdCol = -1;
    let flrCol = -1;
    let cet1Col = -1;
    for (let hi = 0; hi < hdrs.length; hi++) {
      const h = hdrs[hi]!;
      const cellIdx = hi + hdrToCellOffset;
      if (cellIdx < 0) continue;
      if (eadCol < 0 && /\b(?:ead|exposure(?:\s*at\s*default)?|gross\s*exposure)\b/i.test(h) && !/(?:%|pct|density|ratio|share)/i.test(h)) eadCol = cellIdx;
      else if (rwCol < 0 && /\b(?:risk[\s-]*weight|avg\s*rw|rw\s*%)\b/i.test(h)) rwCol = cellIdx;
      else if (flrCol < 0 && /\b(?:floor(?:ed|[\s-]*adj(?:usted)?)?\s*rwa|final\s*rwa|effective\s*rwa)\b/i.test(h) && !/(?:%|pct|density|ratio)/i.test(h)) flrCol = cellIdx;
      else if (stdCol < 0 && /\b(?:std|standardized|sa)\s*rwa\b/i.test(h) && !/(?:%|pct|density|ratio)/i.test(h)) stdCol = cellIdx;
      else if (modCol < 0 && /\b(?:irb|modeled|internal|advanced|credit)?\s*rwa\b/i.test(h) && !/(?:%|pct|density|ratio|share|change|yoy)/i.test(h)) modCol = cellIdx;
      else if (cet1Col < 0 && /\b(?:alloc(?:ated)?\s*cet[\s-]*1|cet[\s-]*1)\b/i.test(h) && !/(?:%|pct|ratio)/i.test(h)) cet1Col = cellIdx;
    }
    const isSegTable = (modCol >= 0 || stdCol >= 0 || flrCol >= 0) && (eadCol >= 0 || rwCol >= 0);

    if (isSegTable) {
      for (const r of tbl.rows) {
        const segName = normalizeLabel(r.label);
        if (!segName || r.isTotal || r.isSubtotal || SEG_TOTAL_STOP_RE.test(segName)) continue;
        const cellByCol = new Map<number, (typeof r.cells)[number]>();
        for (const c of r.cells) cellByCol.set(c.colIndex, c);
        const readPdfCol = (ci: number, isPct: boolean): number | undefined => {
          if (ci < 0) return undefined;
          const cell = cellByCol.get(ci);
          if (!cell || cell.parsed.isZeroDash) return undefined;
          const raw = Number(cell.parsed.valueMicro) / 1_000_000;
          if (!Number.isFinite(raw)) return undefined;
          if (isPct) return cell.parsed.isPercent || /%/.test(cell.rawText) ? raw : raw > 0 && raw <= 1.5 ? raw * 100 : raw;
          // RT141-01: Zero double-scaling!
          return pdfCellMonetaryValue(cell, segName, tblScale);
        };
        const ead = readPdfCol(eadCol, false);
        const rw = readPdfCol(rwCol, true);
        const modRwa = readPdfCol(modCol, false);
        const stdRwa = readPdfCol(stdCol, false);
        const flrRwa = readPdfCol(flrCol, false);
        const allocCet1 = readPdfCol(cet1Col, false);
        if (ead !== undefined || modRwa !== undefined || stdRwa !== undefined || flrRwa !== undefined) {
          const refBase: BaselCellRef = { sheet: pageLabel, address: `${tbl.id}:R${r.rowIndex + 1}`, label: segName, sourceKind: "pdf" };
          segments.push({
            segmentName: segName,
            row: r.rowIndex + 1,
            exposureEad: ead,
            avgRiskWeightPct: rw,
            modeledRwa: modRwa,
            standardizedRwa: stdRwa,
            floorAdjustedRwa: flrRwa,
            allocatedCet1: allocCet1,
            refs: {
              ...(ead !== undefined ? { exposureEad: refBase } : {}),
              ...(rw !== undefined ? { avgRiskWeightPct: refBase } : {}),
              ...(modRwa !== undefined ? { modeledRwa: refBase } : {}),
              ...(stdRwa !== undefined ? { standardizedRwa: refBase } : {}),
              ...(flrRwa !== undefined ? { floorAdjustedRwa: refBase } : {}),
              ...(allocCet1 !== undefined ? { allocatedCet1: refBase } : {}),
            },
          });
        }
      }
      continue;
    }

    // RT141-04: Detect latest period colIndex in multi-period PDF key-value tables so rows NEVER mix periods!
    let targetPdfCol: number | undefined;
    let bestPdfRank = -1;
    let periodHeaderCount = 0;
    for (let hi = 0; hi < hdrs.length; hi++) {
      const rank = parsePeriodSortRank(hdrs[hi]!);
      if (rank !== undefined) {
        periodHeaderCount++;
        const cellIdx = hi + hdrToCellOffset;
        if (cellIdx >= 0 && rank > bestPdfRank) {
          bestPdfRank = rank;
          targetPdfCol = cellIdx;
        }
      }
    }
    if (periodHeaderCount < 2) targetPdfCol = undefined;

    // Key-value summary table rows
    for (const r of tbl.rows) {
      const lbl = normalizeLabel(r.label);
      const key = matchFieldKey(lbl);
      if (!key || r.cells.length === 0) continue;
      const cell =
        targetPdfCol !== undefined
          ? r.cells.find((c) => c.colIndex === targetPdfCol)
          : r.cells.find((c) => !c.parsed.isZeroDash);
      if (!cell || cell.parsed.isZeroDash) continue;
      const rawNum = Number(cell.parsed.valueMicro) / 1_000_000;
      if (!Number.isFinite(rawNum)) continue;
      const rawIsBps = /\bbps\b|\bbasis\s*points?\b/i.test(cell.rawText);
      if (MONETARY_FIELDS.has(key) && (cell.parsed.isPercent || /%/.test(cell.rawText) || rawIsBps)) continue;

      let finalVal = rawNum;
      if (PCT_FIELDS.has(key)) {
        finalVal = normalizePctValue(rawNum, undefined, lbl, key, Boolean(cell.parsed.isPercent || /%/.test(cell.rawText)));
      } else if (BPS_FIELDS.has(key)) {
        finalVal = normalizeBpsValue(rawNum, undefined, `${lbl} ${cell.rawText}`, Boolean(cell.parsed.isPercent || /%/.test(cell.rawText)), rawIsBps);
      } else if (MONETARY_FIELDS.has(key)) {
        // RT141-01: Zero double-scaling!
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

  // Also scan narrative claims for standalone Basel metrics
  for (const nc of pdf.narrativeClaims) {
    const lbl = normalizeLabel(nc.label || nc.contextSnippet);
    const key = matchFieldKey(lbl);
    if (!key || nc.parsed.isZeroDash) continue;
    const rawNum = Number(nc.parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(rawNum)) continue;
    const rawIsBps = /\bbps\b|\bbasis\s*points?\b/i.test(nc.rawText);
    if (MONETARY_FIELDS.has(key) && (nc.parsed.isPercent || /%/.test(nc.rawText) || rawIsBps)) continue;
    let finalVal = rawNum;
    if (PCT_FIELDS.has(key)) {
      finalVal = normalizePctValue(rawNum, undefined, lbl, key, Boolean(nc.parsed.isPercent || /%/.test(nc.rawText)));
    } else if (BPS_FIELDS.has(key)) {
      finalVal = normalizeBpsValue(rawNum, undefined, `${lbl} ${nc.rawText}`, Boolean(nc.parsed.isPercent || /%/.test(nc.rawText)), rawIsBps);
    } else if (MONETARY_FIELDS.has(key)) {
      // RT141-01: nc.parsed.valueMicro ALREADY includes nc.parsed.scaleMultiplier; NEVER re-multiply and NEVER inject unrelated table docScale!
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

export function formatBaselMoney(value: number | undefined, currency = "USD"): string {
  if (value === undefined || !Number.isFinite(value)) return "—";
  const sign = value < 0 ? "-" : "";
  const abs = Math.abs(value);
  const sym = currency === "USD" ? "$" : currency === "EUR" ? "€" : currency === "GBP" ? "£" : `${currency} `;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function scoreToGrade(score: number): "A+" | "A" | "B+" | "B" | "C" | "D" | "F" {
  if (score >= 97) return "A+";
  if (score >= 90) return "A";
  if (score >= 83) return "B+";
  if (score >= 75) return "B";
  if (score >= 65) return "C";
  if (score >= 50) return "D";
  return "F";
}

export function runBaselCapitalAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: BaselCapitalAuditOptions = {},
): BaselCapitalAuditReport {
  // RT141-16: Strictly validate finite option bounds so NaN / out-of-range options never silently produce false PASS!
  const safeOpt = (v: number | undefined, def: number, lo: number, hi: number): number =>
    v !== undefined && Number.isFinite(v) && v >= lo && v <= hi ? v : def;
  const minCet1Pct = safeOpt(options.minCet1Pct, 4.5, 1, 30);
  const minSlrPct = safeOpt(options.minSlrPct, 3.0, 0.5, 25);
  const minLcrPct = safeOpt(options.minLcrPct, 100.0, 50, 300);
  const minNsfrPct = safeOpt(options.minNsfrPct, 100.0, 50, 300);
  const outputFloorPct = safeOpt(options.outputFloorPct, 72.5, 0, 100);

  let sourceKind: "xlsx" | "pdf" | "none" = input.xlsxModel ? "xlsx" : input.pdfModel ? "pdf" : "none";
  let sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "No source";
  let currency = detectCurrency(input.xlsxModel, input.pdfModel, options.currency);
  const warnings: string[] = [];
  const checks: BaselAuditCheck[] = [];
  const fields = new Map<FieldKey, ExtractedField>();
  const segments: BaselSegmentRow[] = [];

  if (input.xlsxModel) {
    // Sort explicit Basel sheets first so their values win ties cleanly
    const sheets = [...input.xlsxModel.sheets].sort((a, b) => {
      const aExp = EXPLICIT_BASEL_SHEET_RE.test(a.name) ? 1 : 0;
      const bExp = EXPLICIT_BASEL_SHEET_RE.test(b.name) ? 1 : 0;
      return bExp - aExp;
    });

    const explicitSheets = sheets.filter((s) => EXPLICIT_BASEL_SHEET_RE.test(s.name));
    const sheetsToScanErrors = explicitSheets.length > 0 ? explicitSheets : sheets;

    for (const s of sheets) {
      parseSheetFieldsAndSegments(s, fields, segments, EXPLICIT_BASEL_SHEET_RE.test(s.name), warnings);
    }

    // Formula Integrity Gate on Basel sheets (or workbook)
    let errIdx = 0;
    for (const s of sheetsToScanErrors) {
      for (const [addr, cell] of s.cells.entries()) {
        const err = cellHasError(cell);
        if (err) {
          errIdx++;
          if (errIdx <= 20) {
            checks.push({
              id: `BASEL-ERR-${errIdx}`,
              kind: "BASEL_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency,
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. Regulatory capital & liquidity tie-outs cannot rely on broken cells.`,
              refs: [{ sheet: s.name, address: addr, label: err, sourceKind: "xlsx" }],
            });
          }
        }
      }
    }
    if (errIdx > 20) {
      warnings.push(`Formula Integrity Gate truncated after 20 errors (${errIdx} total broken cells detected).`);
    }
  }

  // Count unambiguous Basel anchors to reject generic corporate/CRE models cleanly (RT141-07!)
  const countCoreAnchors = (): number => {
    let n = 0;
    for (const k of CORE_UNAMBIGUOUS_BASEL_ANCHORS) {
      if (fields.has(k)) n++;
    }
    return n;
  };
  let coreAnchorCount = countCoreAnchors();

  // RT141-13: Dual-pane PDF fallback when loaded XLSX is non-Basel (e.g. corporate workbook alongside Pillar 3 PDF)!
  if (input.pdfModel && (!input.xlsxModel || (coreAnchorCount < 2 && segments.length === 0))) {
    if (input.xlsxModel) {
      fields.clear();
      segments.length = 0;
      checks.length = 0;
    }
    parsePdfBasel(input.pdfModel, fields, segments);
    coreAnchorCount = countCoreAnchors();
    if (coreAnchorCount >= 2 || segments.length > 0) {
      sourceKind = "pdf";
      sourceName = input.pdfModel.fileName;
      currency = detectCurrency(undefined, input.pdfModel, options.currency);
    }
  }

  const getVal = (k: FieldKey): number | undefined => fields.get(k)?.value;
  const getRef = (k: FieldKey): BaselCellRef | undefined => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): BaselCellRef[] =>
    keys.map((k) => getRef(k)).filter((r): r is BaselCellRef => r !== undefined);

  if (coreAnchorCount < 2 && !(segments.length > 0 && coreAnchorCount >= 1) && segments.length < 2) {
    warnings.push(
      "Insufficient Basel III / IV regulatory capital anchors detected (need >= 2 unambiguous anchors among CET1, Tier 1, RWA, SLR, LCR, NSFR, HQLA, SCB, G-SIB, or a multi-segment RWA schedule).",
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
        segmentCount: 0,
        baselScore: 0,
        baselGrade: "F",
      },
      checks,
      segments: [],
      warnings,
    };
  }

  // Dynamic materiality tolerance for monetary proofs
  const scaleBase = Math.max(
    Math.abs(getVal("totalAssets") ?? 0),
    Math.abs(getVal("totalLeverageExposure") ?? 0),
    Math.abs(getVal("totalRwa") ?? 0),
    Math.abs(getVal("totalCapital") ?? 0),
    Math.abs(getVal("cet1Capital") ?? 0),
    Math.abs(getVal("hqla") ?? 0),
    1,
  );
  const moneyTol =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : Math.max(1000, scaleBase * 0.001);
  const pctTol = 0.05; // 5 bps tolerance on percentage ratio tie-outs
  const bpsTol = 5; // 5 bps tolerance on bps tie-outs

  const addCheck = (chk: Omit<BaselAuditCheck, "severity"> & { severity?: "GREEN" | "AMBER" | "RED" }) => {
    const severity: "GREEN" | "AMBER" | "RED" =
      chk.severity ?? (chk.status === "PASS" ? "GREEN" : chk.status === "WARNING" ? "AMBER" : "RED");
    checks.push({ ...chk, severity });
  };

  // Extract metrics
  const commonEquity = getVal("commonEquity");
  const regulatoryDeductions = getVal("regulatoryDeductions");
  const cet1Capital = getVal("cet1Capital");
  const at1Capital = getVal("at1Capital");
  const tier1Capital = getVal("tier1Capital");
  const tier2Capital = getVal("tier2Capital");
  const totalCapital = getVal("totalCapital");

  const creditRiskRwa = getVal("creditRiskRwa");
  const marketRiskRwa = getVal("marketRiskRwa");
  const operationalRiskRwa = getVal("operationalRiskRwa");
  const cvaRiskRwa = getVal("cvaRiskRwa");
  const irbRwa = getVal("irbRwa");
  const standardizedRwa = getVal("standardizedRwa");
  const outputFloorRwa = getVal("outputFloorRwa");
  const totalRwa = getVal("totalRwa");
  const totalAssets = getVal("totalAssets");
  const rwaDensityPct = getVal("rwaDensityPct");

  const cet1RatioPct = getVal("cet1RatioPct");
  const tier1RatioPct = getVal("tier1RatioPct");
  const totalCapitalRatioPct = getVal("totalCapitalRatioPct");
  const ccbPct = getVal("ccbPct");
  const scbPct = getVal("scbPct");
  const gsibSurchargePct = getVal("gsibSurchargePct");
  const ccybPct = getVal("ccybPct");
  const reportedRequiredCet1Pct = getVal("requiredCet1Pct");
  const reportedCet1HeadroomBps = getVal("cet1HeadroomBps");

  const totalLeverageExposure = getVal("totalLeverageExposure");
  const slrPct = getVal("slrPct");
  const hqla = getVal("hqla");
  const netCashOutflows = getVal("netCashOutflows");
  const lcrPct = getVal("lcrPct");
  const asf = getVal("asf");
  const rsf = getVal("rsf");
  const nsfrPct = getVal("nsfrPct");

  const stressedCet1Pct = getVal("stressedCet1Pct");
  const reportedDrawdownBps = getVal("cet1DrawdownBps");
  const plannedDividendAddOnPct = getVal("plannedDividendAddOnPct");

  const primarySheet =
    getRef("cet1Capital")?.sheet ??
    getRef("cet1RatioPct")?.sheet ??
    getRef("totalRwa")?.sheet ??
    getRef("lcrPct")?.sheet ??
    segments[0]?.refs?.modeledRwa?.sheet ??
    "Basel";

  // ── 1. REGULATORY CAPITAL STACK & BRIDGES ──
  // Sanity guards on strictly positive denominators & non-negative inputs (RT141-16!)
  const denomChecks: Array<{ key: FieldKey; name: string; val: number | undefined }> = [
    { key: "totalRwa", name: "Total RWA", val: totalRwa },
    { key: "standardizedRwa", name: "Standardized RWA", val: standardizedRwa },
    { key: "totalLeverageExposure", name: "Total Leverage Exposure", val: totalLeverageExposure },
    { key: "netCashOutflows", name: "Net Cash Outflows (30-Day)", val: netCashOutflows },
    { key: "rsf", name: "Required Stable Funding (RSF)", val: rsf },
    { key: "totalAssets", name: "Total Consolidated Assets", val: totalAssets },
  ];
  for (const d of denomChecks) {
    if (d.val !== undefined && d.val <= 0) {
      addCheck({
        id: `BASEL-DENOM-${d.key.toUpperCase()}`,
        kind: "BASEL_CAPITAL_STACK",
        sheetName: getRef(d.key)?.sheet ?? primarySheet,
        category: "Regulatory Sanity",
        title: `${d.name} Must Be Strictly Positive`,
        expectedValue: 1,
        actualValue: d.val,
        variance: d.val,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `${d.name} is ${formatBaselMoney(d.val, currency)} (<= 0), invalidating regulatory ratio denominators.`,
        refs: collectRefs(d.key),
      });
    }
  }
  const nonNegChecks: Array<{ key: FieldKey; name: string; val: number | undefined; unit: "MONEY" | "PCT" }> = [
    { key: "hqla", name: "High-Quality Liquid Assets (HQLA)", val: hqla, unit: "MONEY" },
    { key: "asf", name: "Available Stable Funding (ASF)", val: asf, unit: "MONEY" },
    { key: "plannedDividendAddOnPct", name: "4Q Planned Dividend Add-On", val: plannedDividendAddOnPct, unit: "PCT" },
  ];
  for (const nn of nonNegChecks) {
    if (nn.val !== undefined && nn.val < 0) {
      addCheck({
        id: `BASEL-NONNEG-${nn.key.toUpperCase()}`,
        kind: "BASEL_CAPITAL_STACK",
        sheetName: getRef(nn.key)?.sheet ?? primarySheet,
        category: "Regulatory Sanity",
        title: `${nn.name} Cannot Be Negative`,
        expectedValue: 0,
        actualValue: nn.val,
        variance: nn.val,
        unit: nn.unit,
        currency,
        status: "FAIL",
        detail: `${nn.name} is negative (${nn.unit === "PCT" ? `${nn.val.toFixed(2)}%` : formatBaselMoney(nn.val, currency)}).`,
        refs: collectRefs(nn.key),
      });
    }
  }

  // 1a. CET1 Bridge: Common Equity - Regulatory Deductions (or + signed Regulatory Adjustments!) = CET1 Capital (RT141-05!)
  if (commonEquity !== undefined && regulatoryDeductions !== undefined && cet1Capital !== undefined) {
    const dedLabel = getRef("regulatoryDeductions")?.label ?? "";
    const isExplicitDeduction = /\b(?:deduction|less:)/i.test(dedLabel);
    const signedAdj = isExplicitDeduction ? -Math.abs(regulatoryDeductions) : regulatoryDeductions;
    const expectedCet1 = commonEquity + signedAdj;
    const variance = cet1Capital - expectedCet1;
    const pass = Math.abs(variance) <= moneyTol;
    addCheck({
      id: "BASEL-CET1-BRIDGE",
      kind: "BASEL_CAPITAL_STACK",
      sheetName: getRef("cet1Capital")?.sheet ?? primarySheet,
      category: "Capital Stack Waterfall",
      title: isExplicitDeduction
        ? "CET1 Capital Bridge (Common Equity − Regulatory Deductions)"
        : "CET1 Capital Bridge (Common Equity + Regulatory Adjustments)",
      expectedValue: expectedCet1,
      actualValue: cet1Capital,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: isExplicitDeduction
        ? `Common Equity (${formatBaselMoney(commonEquity, currency)}) − Regulatory Deductions (${formatBaselMoney(Math.abs(regulatoryDeductions), currency)}) = ${formatBaselMoney(expectedCet1, currency)} vs Reported CET1 ${formatBaselMoney(cet1Capital, currency)} (diff ${formatBaselMoney(variance, currency)}).`
        : `Common Equity (${formatBaselMoney(commonEquity, currency)}) + Regulatory Adjustments (${formatBaselMoney(signedAdj, currency)}) = ${formatBaselMoney(expectedCet1, currency)} vs Reported CET1 ${formatBaselMoney(cet1Capital, currency)} (diff ${formatBaselMoney(variance, currency)}).`,
      refs: collectRefs("commonEquity", "regulatoryDeductions", "cet1Capital"),
    });
  }

  // 1b. Tier 1 Capital Bridge: CET1 + AT1 = Tier 1 Capital
  if (cet1Capital !== undefined && at1Capital !== undefined && tier1Capital !== undefined) {
    const expectedT1 = cet1Capital + at1Capital;
    const variance = tier1Capital - expectedT1;
    const pass = Math.abs(variance) <= moneyTol;
    addCheck({
      id: "BASEL-T1-BRIDGE",
      kind: "BASEL_CAPITAL_STACK",
      sheetName: getRef("tier1Capital")?.sheet ?? primarySheet,
      category: "Capital Stack Waterfall",
      title: "Tier 1 Capital Bridge (CET1 + AT1 = Tier 1)",
      expectedValue: expectedT1,
      actualValue: tier1Capital,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `CET1 (${formatBaselMoney(cet1Capital, currency)}) + AT1 (${formatBaselMoney(at1Capital, currency)}) = ${formatBaselMoney(expectedT1, currency)} vs Reported Tier 1 ${formatBaselMoney(tier1Capital, currency)} (diff ${formatBaselMoney(variance, currency)}).`,
      refs: collectRefs("cet1Capital", "at1Capital", "tier1Capital"),
    });
  }

  // 1c. Total Regulatory Capital Bridge: Tier 1 + Tier 2 = Total Capital
  const effectiveTier1 =
    tier1Capital !== undefined
      ? tier1Capital
      : cet1Capital !== undefined && at1Capital !== undefined
        ? cet1Capital + at1Capital
        : undefined;
  if (effectiveTier1 !== undefined && tier2Capital !== undefined && totalCapital !== undefined) {
    const expectedTot = effectiveTier1 + tier2Capital;
    const variance = totalCapital - expectedTot;
    const pass = Math.abs(variance) <= moneyTol;
    addCheck({
      id: "BASEL-TOTCAP-BRIDGE",
      kind: "BASEL_CAPITAL_STACK",
      sheetName: getRef("totalCapital")?.sheet ?? primarySheet,
      category: "Capital Stack Waterfall",
      title: "Total Regulatory Capital Bridge (Tier 1 + Tier 2 = Total Capital)",
      expectedValue: expectedTot,
      actualValue: totalCapital,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Tier 1 (${formatBaselMoney(effectiveTier1, currency)}) + Tier 2 (${formatBaselMoney(tier2Capital, currency)}) = ${formatBaselMoney(expectedTot, currency)} vs Reported Total Capital ${formatBaselMoney(totalCapital, currency)} (diff ${formatBaselMoney(variance, currency)}).`,
      refs:
        tier1Capital !== undefined
          ? collectRefs("tier1Capital", "tier2Capital", "totalCapital")
          : collectRefs("cet1Capital", "at1Capital", "tier2Capital", "totalCapital"),
    });
  }

  // Monotonicity guard: Total Capital >= Tier 1 >= CET1 (unless negative AT1/T2 anomaly)
  if (cet1Capital !== undefined && tier1Capital !== undefined && tier1Capital + moneyTol < cet1Capital) {
    addCheck({
      id: "BASEL-T1-LT-CET1",
      kind: "BASEL_CAPITAL_STACK",
      sheetName: getRef("tier1Capital")?.sheet ?? primarySheet,
      category: "Capital Stack Waterfall",
      title: "Tier 1 Capital Below CET1 Anomaly",
      expectedValue: cet1Capital,
      actualValue: tier1Capital,
      variance: tier1Capital - cet1Capital,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Reported Tier 1 Capital (${formatBaselMoney(tier1Capital, currency)}) is lower than CET1 Capital (${formatBaselMoney(cet1Capital, currency)}).`,
      refs: collectRefs("cet1Capital", "tier1Capital"),
    });
  }
  if (tier1Capital !== undefined && totalCapital !== undefined && totalCapital + moneyTol < tier1Capital) {
    addCheck({
      id: "BASEL-TOT-LT-T1",
      kind: "BASEL_CAPITAL_STACK",
      sheetName: getRef("totalCapital")?.sheet ?? primarySheet,
      category: "Capital Stack Waterfall",
      title: "Total Capital Below Tier 1 Anomaly",
      expectedValue: tier1Capital,
      actualValue: totalCapital,
      variance: totalCapital - tier1Capital,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Reported Total Regulatory Capital (${formatBaselMoney(totalCapital, currency)}) is lower than Tier 1 Capital (${formatBaselMoney(tier1Capital, currency)}).`,
      refs: collectRefs("tier1Capital", "totalCapital"),
    });
  }

  // 1d. CET1, Tier 1, and Total Capital Ratio Tie-Outs
  const computedCet1RatioPct =
    cet1Capital !== undefined && totalRwa !== undefined && totalRwa > 0
      ? (cet1Capital / totalRwa) * 100
      : undefined;
  if (computedCet1RatioPct !== undefined && cet1RatioPct !== undefined) {
    const variance = cet1RatioPct - computedCet1RatioPct;
    const pass = Math.abs(variance) <= pctTol;
    addCheck({
      id: "BASEL-CET1-RATIO",
      kind: "BASEL_CAPITAL_STACK",
      sheetName: getRef("cet1RatioPct")?.sheet ?? primarySheet,
      category: "Capital Ratios",
      title: "CET1 Ratio Proof (CET1 Capital / Total RWA)",
      expectedValue: computedCet1RatioPct,
      actualValue: cet1RatioPct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed CET1 / Total RWA = ${computedCet1RatioPct.toFixed(2)}% vs Reported ${cet1RatioPct.toFixed(2)}% (diff ${variance >= 0 ? "+" : ""}${variance.toFixed(2)} pp).`,
      refs: collectRefs("cet1Capital", "totalRwa", "cet1RatioPct"),
    });
  }

  const computedTier1RatioPct =
    effectiveTier1 !== undefined && totalRwa !== undefined && totalRwa > 0
      ? (effectiveTier1 / totalRwa) * 100
      : undefined;
  if (computedTier1RatioPct !== undefined && tier1RatioPct !== undefined) {
    const variance = tier1RatioPct - computedTier1RatioPct;
    const pass = Math.abs(variance) <= pctTol;
    addCheck({
      id: "BASEL-T1-RATIO",
      kind: "BASEL_CAPITAL_STACK",
      sheetName: getRef("tier1RatioPct")?.sheet ?? primarySheet,
      category: "Capital Ratios",
      title: "Tier 1 Capital Ratio Proof (Tier 1 Capital / Total RWA)",
      expectedValue: computedTier1RatioPct,
      actualValue: tier1RatioPct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed Tier 1 / Total RWA = ${computedTier1RatioPct.toFixed(2)}% vs Reported ${tier1RatioPct.toFixed(2)}% (diff ${variance >= 0 ? "+" : ""}${variance.toFixed(2)} pp).`,
      refs: collectRefs("tier1Capital", "totalRwa", "tier1RatioPct"),
    });
  }

  const computedTotalCapRatioPct =
    totalCapital !== undefined && totalRwa !== undefined && totalRwa > 0
      ? (totalCapital / totalRwa) * 100
      : undefined;
  if (computedTotalCapRatioPct !== undefined && totalCapitalRatioPct !== undefined) {
    const variance = totalCapitalRatioPct - computedTotalCapRatioPct;
    const pass = Math.abs(variance) <= pctTol;
    addCheck({
      id: "BASEL-TOTCAP-RATIO",
      kind: "BASEL_CAPITAL_STACK",
      sheetName: getRef("totalCapitalRatioPct")?.sheet ?? primarySheet,
      category: "Capital Ratios",
      title: "Total Capital Ratio Proof (Total Capital / Total RWA)",
      expectedValue: computedTotalCapRatioPct,
      actualValue: totalCapitalRatioPct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed Total Capital / Total RWA = ${computedTotalCapRatioPct.toFixed(2)}% vs Reported ${totalCapitalRatioPct.toFixed(2)}% (diff ${variance >= 0 ? "+" : ""}${variance.toFixed(2)} pp).`,
      refs: collectRefs("totalCapital", "totalRwa", "totalCapitalRatioPct"),
    });
  }

  // 1e. Combined Buffer Requirement (CBR) & CET1 MDA Headroom (RT141-06: consistent 2.5% SCB floor!)
  const baseBufferPct =
    scbPct !== undefined
      ? Math.max(scbPct, ccbPct ?? 0, 2.5)
      : ccbPct !== undefined
        ? ccbPct
        : 2.5;
  const combinedBufferPct = baseBufferPct + (gsibSurchargePct ?? 0) + (ccybPct ?? 0);
  const computedRequiredCet1Pct = minCet1Pct + combinedBufferPct;

  if (reportedRequiredCet1Pct !== undefined) {
    const variance = reportedRequiredCet1Pct - computedRequiredCet1Pct;
    const pass = Math.abs(variance) <= pctTol;
    addCheck({
      id: "BASEL-REQ-CET1",
      kind: "BASEL_CAPITAL_STACK",
      sheetName: getRef("requiredCet1Pct")?.sheet ?? primarySheet,
      category: "Regulatory Buffers & MDA",
      title: "Required All-In CET1 Minimum Proof (4.5% + Buffer Stack)",
      expectedValue: computedRequiredCet1Pct,
      actualValue: reportedRequiredCet1Pct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Statutory Floor (${minCet1Pct.toFixed(2)}%) + CCB/SCB (${baseBufferPct.toFixed(2)}%) + G-SIB (${(gsibSurchargePct ?? 0).toFixed(2)}%) + CCyB (${(ccybPct ?? 0).toFixed(2)}%) = ${computedRequiredCet1Pct.toFixed(2)}% vs Reported ${reportedRequiredCet1Pct.toFixed(2)}%.`,
      refs: collectRefs("scbPct", "ccbPct", "gsibSurchargePct", "ccybPct", "requiredCet1Pct"),
    });
  }

  const effectiveCet1Pct = computedCet1RatioPct ?? cet1RatioPct;
  const effectiveRequiredCet1Pct = computedRequiredCet1Pct;
  const computedHeadroomBps =
    effectiveCet1Pct !== undefined ? (effectiveCet1Pct - effectiveRequiredCet1Pct) * 100 : undefined;

  if (computedHeadroomBps !== undefined && reportedCet1HeadroomBps !== undefined) {
    const variance = reportedCet1HeadroomBps - computedHeadroomBps;
    const pass = Math.abs(variance) <= bpsTol;
    addCheck({
      id: "BASEL-HEADROOM-PROOF",
      kind: "BASEL_CAPITAL_STACK",
      sheetName: getRef("cet1HeadroomBps")?.sheet ?? primarySheet,
      category: "Regulatory Buffers & MDA",
      title: "CET1 MDA Headroom Proof (Actual CET1 − Required CET1)",
      expectedValue: computedHeadroomBps,
      actualValue: reportedCet1HeadroomBps,
      variance,
      unit: "BPS",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed CET1 Headroom = ${computedHeadroomBps.toFixed(0)} bps (${effectiveCet1Pct!.toFixed(2)}% − ${effectiveRequiredCet1Pct.toFixed(2)}%) vs Reported ${reportedCet1HeadroomBps.toFixed(0)} bps.`,
      refs: collectRefs("cet1RatioPct", "requiredCet1Pct", "cet1HeadroomBps"),
    });
  }

  if (effectiveCet1Pct !== undefined && computedHeadroomBps !== undefined) {
    const isBreach = effectiveCet1Pct < effectiveRequiredCet1Pct - 1e-6;
    const isThin = !isBreach && computedHeadroomBps < 100;
    addCheck({
      id: "BASEL-CET1-ADEQUACY",
      kind: "BASEL_CAPITAL_STACK",
      sheetName: getRef("cet1RatioPct")?.sheet ?? getRef("cet1Capital")?.sheet ?? primarySheet,
      category: "Regulatory Buffers & MDA",
      title: "CET1 Capital Adequacy & MDA Trigger Gate",
      expectedValue: effectiveRequiredCet1Pct,
      actualValue: effectiveCet1Pct,
      variance: effectiveCet1Pct - effectiveRequiredCet1Pct,
      unit: "PCT",
      currency,
      status: isBreach ? "FAIL" : isThin ? "WARNING" : "PASS",
      detail: isBreach
        ? `CRITICAL BREACH: CET1 Ratio ${effectiveCet1Pct.toFixed(2)}% is BELOW All-In Required CET1 ${effectiveRequiredCet1Pct.toFixed(2)}% (${computedHeadroomBps.toFixed(0)} bps) — Maximum Distributable Amount (MDA) dividend/buyback/AT1 coupon restrictions triggered!`
        : isThin
          ? `WATCH: CET1 Ratio ${effectiveCet1Pct.toFixed(2)}% clears All-In Required CET1 ${effectiveRequiredCet1Pct.toFixed(2)}% by only +${computedHeadroomBps.toFixed(0)} bps (< 100 bps management cushion).`
          : `PASS: CET1 Ratio ${effectiveCet1Pct.toFixed(2)}% exceeds All-In Required CET1 ${effectiveRequiredCet1Pct.toFixed(2)}% by +${computedHeadroomBps.toFixed(0)} bps.`,
      refs: collectRefs("cet1RatioPct", "cet1Capital", "totalRwa", "scbPct", "gsibSurchargePct"),
    });
  }

  // Tier 1 & Total Capital adequacy floors (6.0% + combinedBuffer; 8.0% + combinedBuffer)
  const effectiveTier1Pct = computedTier1RatioPct ?? tier1RatioPct;
  if (effectiveTier1Pct !== undefined) {
    const reqT1 = 6.0 + combinedBufferPct;
    const isBreach = effectiveTier1Pct < reqT1 - 1e-6;
    const isThin = !isBreach && effectiveTier1Pct < reqT1 + 1.0;
    addCheck({
      id: "BASEL-T1-ADEQUACY",
      kind: "BASEL_CAPITAL_STACK",
      sheetName: getRef("tier1RatioPct")?.sheet ?? primarySheet,
      category: "Regulatory Buffers & MDA",
      title: "Tier 1 Capital Ratio Adequacy Floor (6.0% + Buffer Stack)",
      expectedValue: reqT1,
      actualValue: effectiveTier1Pct,
      variance: effectiveTier1Pct - reqT1,
      unit: "PCT",
      currency,
      status: isBreach ? "FAIL" : isThin ? "WARNING" : "PASS",
      detail: `Tier 1 Ratio ${effectiveTier1Pct.toFixed(2)}% vs Required ${reqT1.toFixed(2)}% (headroom ${((effectiveTier1Pct - reqT1) * 100).toFixed(0)} bps).`,
      refs: collectRefs("tier1RatioPct", "tier1Capital", "totalRwa"),
    });
  }

  const effectiveTotalCapPct = computedTotalCapRatioPct ?? totalCapitalRatioPct;
  if (effectiveTotalCapPct !== undefined) {
    const reqTot = 8.0 + combinedBufferPct;
    const isBreach = effectiveTotalCapPct < reqTot - 1e-6;
    const isThin = !isBreach && effectiveTotalCapPct < reqTot + 1.0;
    addCheck({
      id: "BASEL-TOTCAP-ADEQUACY",
      kind: "BASEL_CAPITAL_STACK",
      sheetName: getRef("totalCapitalRatioPct")?.sheet ?? primarySheet,
      category: "Regulatory Buffers & MDA",
      title: "Total Capital Ratio Adequacy Floor (8.0% + Buffer Stack)",
      expectedValue: reqTot,
      actualValue: effectiveTotalCapPct,
      variance: effectiveTotalCapPct - reqTot,
      unit: "PCT",
      currency,
      status: isBreach ? "FAIL" : isThin ? "WARNING" : "PASS",
      detail: `Total Capital Ratio ${effectiveTotalCapPct.toFixed(2)}% vs Required ${reqTot.toFixed(2)}% (headroom ${((effectiveTotalCapPct - reqTot) * 100).toFixed(0)} bps).`,
      refs: collectRefs("totalCapitalRatioPct", "totalCapital", "totalRwa"),
    });
  }

  // ── 2. RWA DECOMPOSITION & BASEL IV 72.5% OUTPUT FLOOR ──
  const rwaParts = [
    { key: "creditRiskRwa" as FieldKey, val: creditRiskRwa },
    { key: "marketRiskRwa" as FieldKey, val: marketRiskRwa },
    { key: "operationalRiskRwa" as FieldKey, val: operationalRiskRwa },
    { key: "cvaRiskRwa" as FieldKey, val: cvaRiskRwa },
  ].filter((p) => p.val !== undefined);

  if (rwaParts.length >= 2 && totalRwa !== undefined) {
    const rwaSum = rwaParts.reduce((acc, p) => acc + (p.val ?? 0), 0);
    // RT141-06: When Basel IV output floor binds (impliedFloor > rwaSum), expectedTotalRwa IS max(rwaSum, impliedFloor) — no contradictory expected/actual or floor masking!
    const impliedFloor = standardizedRwa !== undefined && standardizedRwa > 0 ? standardizedRwa * (outputFloorPct / 100) : undefined;
    const floorBinds = impliedFloor !== undefined && impliedFloor > rwaSum + moneyTol;
    const expectedTotalRwa = floorBinds ? impliedFloor! : rwaSum;
    const variance = totalRwa - expectedTotalRwa;
    const pass = Math.abs(variance) <= moneyTol;
    addCheck({
      id: "BASEL-RWA-ROLLUP",
      kind: "BASEL_RWA_FLOOR",
      sheetName: getRef("totalRwa")?.sheet ?? primarySheet,
      category: "RWA & Output Floor",
      title: floorBinds
        ? `Total RWA Roll-Up with Binding Basel IV ${outputFloorPct.toFixed(1)}% Output Floor`
        : "Total RWA Component Roll-Up (Credit + Market + Op + CVA)",
      expectedValue: expectedTotalRwa,
      actualValue: totalRwa,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: floorBinds
        ? `Component RWA sum = ${formatBaselMoney(rwaSum, currency)}; Basel IV Output Floor = ${formatBaselMoney(impliedFloor, currency)} (binding add-on +${formatBaselMoney(impliedFloor! - rwaSum, currency)}) -> Expected Total RWA ${formatBaselMoney(expectedTotalRwa, currency)} vs Reported ${formatBaselMoney(totalRwa, currency)}.`
        : `Sum of RWA components = ${formatBaselMoney(rwaSum, currency)} vs Reported Total RWA ${formatBaselMoney(totalRwa, currency)} (diff ${formatBaselMoney(variance, currency)}).`,
      refs: collectRefs(...rwaParts.map((p) => p.key), ...(floorBinds ? (["standardizedRwa"] as FieldKey[]) : []), "totalRwa"),
    });
  }

  // RWA Density Proof (Total RWA / Total Assets, fallback to Total Leverage Exposure)
  const densityDenom = totalAssets !== undefined && totalAssets > 0 ? totalAssets : totalLeverageExposure !== undefined && totalLeverageExposure > 0 ? totalLeverageExposure : undefined;
  const densityDenomKey: FieldKey = totalAssets !== undefined && totalAssets > 0 ? "totalAssets" : "totalLeverageExposure";
  const computedRwaDensityPct =
    totalRwa !== undefined && densityDenom !== undefined ? (totalRwa / densityDenom) * 100 : undefined;
  if (computedRwaDensityPct !== undefined && rwaDensityPct !== undefined) {
    const variance = rwaDensityPct - computedRwaDensityPct;
    const pass = Math.abs(variance) <= pctTol;
    addCheck({
      id: "BASEL-RWA-DENSITY",
      kind: "BASEL_RWA_FLOOR",
      sheetName: getRef("rwaDensityPct")?.sheet ?? primarySheet,
      category: "RWA & Output Floor",
      title: `RWA Density Proof (Total RWA / ${densityDenomKey === "totalAssets" ? "Total Assets" : "Total Exposure"})`,
      expectedValue: computedRwaDensityPct,
      actualValue: rwaDensityPct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed RWA Density = ${computedRwaDensityPct.toFixed(2)}% vs Reported ${rwaDensityPct.toFixed(2)}% (diff ${variance >= 0 ? "+" : ""}${variance.toFixed(2)} pp).`,
      refs: collectRefs("totalRwa", densityDenomKey, "rwaDensityPct"),
    });
  }

  // Basel IV 72.5% Standardized Output Floor
  const computedOutputFloorRwa =
    standardizedRwa !== undefined && standardizedRwa > 0 ? standardizedRwa * (outputFloorPct / 100) : undefined;
  if (computedOutputFloorRwa !== undefined && outputFloorRwa !== undefined) {
    const variance = outputFloorRwa - computedOutputFloorRwa;
    const pass = Math.abs(variance) <= moneyTol;
    addCheck({
      id: "BASEL-FLOOR-CALC",
      kind: "BASEL_RWA_FLOOR",
      sheetName: getRef("outputFloorRwa")?.sheet ?? primarySheet,
      category: "RWA & Output Floor",
      title: `Basel IV Output Floor Proof (${outputFloorPct.toFixed(1)}% × Standardized RWA)`,
      expectedValue: computedOutputFloorRwa,
      actualValue: outputFloorRwa,
      variance,
      unit: "MONEY",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `${outputFloorPct.toFixed(1)}% × Standardized RWA (${formatBaselMoney(standardizedRwa, currency)}) = ${formatBaselMoney(computedOutputFloorRwa, currency)} vs Reported Output Floor RWA ${formatBaselMoney(outputFloorRwa, currency)}.`,
      refs: collectRefs("standardizedRwa", "outputFloorRwa"),
    });
  }

  if (computedOutputFloorRwa !== undefined && totalRwa !== undefined) {
    const shortfall = computedOutputFloorRwa - totalRwa;
    const isBreach = shortfall > moneyTol;
    const irbBelowFloor = irbRwa !== undefined && irbRwa < computedOutputFloorRwa - moneyTol;
    addCheck({
      id: "BASEL-FLOOR-BINDING",
      kind: "BASEL_RWA_FLOOR",
      sheetName: getRef("totalRwa")?.sheet ?? primarySheet,
      category: "RWA & Output Floor",
      title: `Basel IV ${outputFloorPct.toFixed(1)}% Output Floor Compliance Gate`,
      expectedValue: computedOutputFloorRwa,
      actualValue: totalRwa,
      variance: totalRwa - computedOutputFloorRwa,
      unit: "MONEY",
      currency,
      status: isBreach ? "FAIL" : "PASS",
      detail: isBreach
        ? `CRITICAL BREACH: Reported Total RWA (${formatBaselMoney(totalRwa, currency)}) is BELOW the Basel IV ${outputFloorPct.toFixed(1)}% Standardized Output Floor (${formatBaselMoney(computedOutputFloorRwa, currency)}) by ${formatBaselMoney(shortfall, currency)} — capital ratios are overstated!`
        : `PASS: Reported Total RWA (${formatBaselMoney(totalRwa, currency)}) satisfies the Basel IV ${outputFloorPct.toFixed(1)}% Output Floor (${formatBaselMoney(computedOutputFloorRwa, currency)})${irbBelowFloor ? " (floor is binding vs IRB RWA and properly reflected in Total RWA)" : ""}.`,
      refs: collectRefs("standardizedRwa", "irbRwa", "outputFloorRwa", "totalRwa"),
    });
  }

  // ── 3. LEVERAGE (SLR) & LIQUIDITY (LCR / NSFR) ──
  const computedSlrPct =
    effectiveTier1 !== undefined && totalLeverageExposure !== undefined && totalLeverageExposure > 0
      ? (effectiveTier1 / totalLeverageExposure) * 100
      : undefined;
  if (computedSlrPct !== undefined && slrPct !== undefined) {
    const variance = slrPct - computedSlrPct;
    const pass = Math.abs(variance) <= pctTol;
    addCheck({
      id: "BASEL-SLR-PROOF",
      kind: "BASEL_LIQUIDITY_LEVERAGE",
      sheetName: getRef("slrPct")?.sheet ?? primarySheet,
      category: "Leverage & Liquidity",
      title: "Supplementary Leverage Ratio (SLR) Proof (Tier 1 / Leverage Exposure)",
      expectedValue: computedSlrPct,
      actualValue: slrPct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed SLR = ${computedSlrPct.toFixed(2)}% vs Reported ${slrPct.toFixed(2)}% (diff ${variance >= 0 ? "+" : ""}${variance.toFixed(2)} pp).`,
      refs: collectRefs("tier1Capital", "totalLeverageExposure", "slrPct"),
    });
  }
  const effectiveSlrPct = computedSlrPct ?? slrPct;
  if (effectiveSlrPct !== undefined) {
    const isBreach = effectiveSlrPct < minSlrPct - 1e-6;
    const isThin = !isBreach && effectiveSlrPct < minSlrPct + 0.5;
    addCheck({
      id: "BASEL-SLR-FLOOR",
      kind: "BASEL_LIQUIDITY_LEVERAGE",
      sheetName: getRef("slrPct")?.sheet ?? primarySheet,
      category: "Leverage & Liquidity",
      title: `SLR Statutory Minimum Gate (>= ${minSlrPct.toFixed(2)}%)`,
      expectedValue: minSlrPct,
      actualValue: effectiveSlrPct,
      variance: effectiveSlrPct - minSlrPct,
      unit: "PCT",
      currency,
      status: isBreach ? "FAIL" : isThin ? "WARNING" : "PASS",
      detail: isBreach
        ? `BREACH: SLR ${effectiveSlrPct.toFixed(2)}% is below regulatory floor ${minSlrPct.toFixed(2)}%.`
        : isThin
          ? `WATCH: SLR ${effectiveSlrPct.toFixed(2)}% is within 50 bps of floor ${minSlrPct.toFixed(2)}%.`
          : `PASS: SLR ${effectiveSlrPct.toFixed(2)}% clears floor ${minSlrPct.toFixed(2)}% by +${((effectiveSlrPct - minSlrPct) * 100).toFixed(0)} bps.`,
      refs: collectRefs("slrPct", "tier1Capital", "totalLeverageExposure"),
    });
  }

  // LCR Proof & Floor
  const computedLcrPct =
    hqla !== undefined && netCashOutflows !== undefined && netCashOutflows > 0
      ? (hqla / netCashOutflows) * 100
      : undefined;
  if (computedLcrPct !== undefined && lcrPct !== undefined) {
    const variance = lcrPct - computedLcrPct;
    const pass = Math.abs(variance) <= Math.max(pctTol, 0.25); // 0.25 pp tolerance for LCR rounding
    addCheck({
      id: "BASEL-LCR-PROOF",
      kind: "BASEL_LIQUIDITY_LEVERAGE",
      sheetName: getRef("lcrPct")?.sheet ?? primarySheet,
      category: "Leverage & Liquidity",
      title: "Liquidity Coverage Ratio (LCR) Proof (HQLA / Net Cash Outflows)",
      expectedValue: computedLcrPct,
      actualValue: lcrPct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed LCR = ${computedLcrPct.toFixed(2)}% (${formatBaselMoney(hqla, currency)} / ${formatBaselMoney(netCashOutflows, currency)}) vs Reported ${lcrPct.toFixed(2)}%.`,
      refs: collectRefs("hqla", "netCashOutflows", "lcrPct"),
    });
  }
  const effectiveLcrPct = computedLcrPct ?? lcrPct;
  if (effectiveLcrPct !== undefined) {
    const isBreach = effectiveLcrPct < minLcrPct - 1e-6;
    const isThin = !isBreach && effectiveLcrPct < minLcrPct + 10.0;
    addCheck({
      id: "BASEL-LCR-FLOOR",
      kind: "BASEL_LIQUIDITY_LEVERAGE",
      sheetName: getRef("lcrPct")?.sheet ?? primarySheet,
      category: "Leverage & Liquidity",
      title: `LCR Regulatory Liquidity Floor (>= ${minLcrPct.toFixed(1)}%)`,
      expectedValue: minLcrPct,
      actualValue: effectiveLcrPct,
      variance: effectiveLcrPct - minLcrPct,
      unit: "PCT",
      currency,
      status: isBreach ? "FAIL" : isThin ? "WARNING" : "PASS",
      detail: isBreach
        ? `CRITICAL BREACH: LCR ${effectiveLcrPct.toFixed(2)}% is below Basel III 30-day liquidity minimum ${minLcrPct.toFixed(1)}%!`
        : isThin
          ? `WATCH: LCR ${effectiveLcrPct.toFixed(2)}% has less than 10 pp liquidity buffer above ${minLcrPct.toFixed(1)}%.`
          : `PASS: LCR ${effectiveLcrPct.toFixed(2)}% exceeds ${minLcrPct.toFixed(1)}% by +${(effectiveLcrPct - minLcrPct).toFixed(2)} pp.`,
      refs: collectRefs("lcrPct", "hqla", "netCashOutflows"),
    });
  }

  // NSFR Proof & Floor
  const computedNsfrPct =
    asf !== undefined && rsf !== undefined && rsf > 0 ? (asf / rsf) * 100 : undefined;
  if (computedNsfrPct !== undefined && nsfrPct !== undefined) {
    const variance = nsfrPct - computedNsfrPct;
    const pass = Math.abs(variance) <= Math.max(pctTol, 0.25);
    addCheck({
      id: "BASEL-NSFR-PROOF",
      kind: "BASEL_LIQUIDITY_LEVERAGE",
      sheetName: getRef("nsfrPct")?.sheet ?? primarySheet,
      category: "Leverage & Liquidity",
      title: "Net Stable Funding Ratio (NSFR) Proof (ASF / RSF)",
      expectedValue: computedNsfrPct,
      actualValue: nsfrPct,
      variance,
      unit: "PCT",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Recomputed NSFR = ${computedNsfrPct.toFixed(2)}% (${formatBaselMoney(asf, currency)} / ${formatBaselMoney(rsf, currency)}) vs Reported ${nsfrPct.toFixed(2)}%.`,
      refs: collectRefs("asf", "rsf", "nsfrPct"),
    });
  }
  const effectiveNsfrPct = computedNsfrPct ?? nsfrPct;
  if (effectiveNsfrPct !== undefined) {
    const isBreach = effectiveNsfrPct < minNsfrPct - 1e-6;
    const isThin = !isBreach && effectiveNsfrPct < minNsfrPct + 5.0;
    addCheck({
      id: "BASEL-NSFR-FLOOR",
      kind: "BASEL_LIQUIDITY_LEVERAGE",
      sheetName: getRef("nsfrPct")?.sheet ?? primarySheet,
      category: "Leverage & Liquidity",
      title: `NSFR Structural Funding Floor (>= ${minNsfrPct.toFixed(1)}%)`,
      expectedValue: minNsfrPct,
      actualValue: effectiveNsfrPct,
      variance: effectiveNsfrPct - minNsfrPct,
      unit: "PCT",
      currency,
      status: isBreach ? "FAIL" : isThin ? "WARNING" : "PASS",
      detail: isBreach
        ? `CRITICAL BREACH: NSFR ${effectiveNsfrPct.toFixed(2)}% is below Basel III 1-year stable funding minimum ${minNsfrPct.toFixed(1)}%!`
        : isThin
          ? `WATCH: NSFR ${effectiveNsfrPct.toFixed(2)}% has less than 5 pp buffer above ${minNsfrPct.toFixed(1)}%.`
          : `PASS: NSFR ${effectiveNsfrPct.toFixed(2)}% exceeds ${minNsfrPct.toFixed(1)}% by +${(effectiveNsfrPct - minNsfrPct).toFixed(2)} pp.`,
      refs: collectRefs("nsfrPct", "asf", "rsf"),
    });
  }

  // ── 4. CCAR / DFAST SEVERELY ADVERSE STRESS TEST & SCB BRIDGE ──
  const computedDrawdownBps =
    effectiveCet1Pct !== undefined && stressedCet1Pct !== undefined
      ? (effectiveCet1Pct - stressedCet1Pct) * 100
      : undefined;
  const impliedScbPct =
    effectiveCet1Pct !== undefined && stressedCet1Pct !== undefined
      ? Math.max(2.5, Math.max(0, effectiveCet1Pct - stressedCet1Pct) + (plannedDividendAddOnPct ?? 0))
      : undefined;

  if (stressedCet1Pct !== undefined) {
    const isBreach = stressedCet1Pct < minCet1Pct - 1e-6;
    const isThin = !isBreach && stressedCet1Pct < minCet1Pct + 1.5;
    addCheck({
      id: "BASEL-CCAR-STRESS-FLOOR",
      kind: "BASEL_STRESS_CCAR",
      sheetName: getRef("stressedCet1Pct")?.sheet ?? primarySheet,
      category: "CCAR / DFAST Stress Test",
      title: `Severely Adverse Minimum Stressed CET1 Gate (>= ${minCet1Pct.toFixed(1)}%)`,
      expectedValue: minCet1Pct,
      actualValue: stressedCet1Pct,
      variance: stressedCet1Pct - minCet1Pct,
      unit: "PCT",
      currency,
      status: isBreach ? "FAIL" : isThin ? "WARNING" : "PASS",
      detail: isBreach
        ? `CRITICAL BREACH: Severely Adverse Stressed CET1 (${stressedCet1Pct.toFixed(2)}%) drops below the ${minCet1Pct.toFixed(1)}% statutory minimum!`
        : isThin
          ? `WATCH: Stressed CET1 (${stressedCet1Pct.toFixed(2)}%) stays above ${minCet1Pct.toFixed(1)}% with < 150 bps cushion.`
          : `PASS: Stressed CET1 (${stressedCet1Pct.toFixed(2)}%) remains +${((stressedCet1Pct - minCet1Pct) * 100).toFixed(0)} bps above statutory ${minCet1Pct.toFixed(1)}% floor.`,
      refs: collectRefs("stressedCet1Pct", "cet1RatioPct"),
    });
  }

  if (computedDrawdownBps !== undefined && reportedDrawdownBps !== undefined) {
    const variance = reportedDrawdownBps - computedDrawdownBps;
    const pass = Math.abs(variance) <= bpsTol;
    addCheck({
      id: "BASEL-CCAR-DRAWDOWN",
      kind: "BASEL_STRESS_CCAR",
      sheetName: getRef("cet1DrawdownBps")?.sheet ?? primarySheet,
      category: "CCAR / DFAST Stress Test",
      title: "Peak-to-Trough Stressed CET1 Drawdown Proof",
      expectedValue: computedDrawdownBps,
      actualValue: reportedDrawdownBps,
      variance,
      unit: "BPS",
      currency,
      status: pass ? "PASS" : "FAIL",
      detail: `Starting CET1 (${effectiveCet1Pct!.toFixed(2)}%) − Min Stressed CET1 (${stressedCet1Pct!.toFixed(2)}%) = ${computedDrawdownBps.toFixed(0)} bps vs Reported Drawdown ${reportedDrawdownBps.toFixed(0)} bps.`,
      refs: collectRefs("cet1RatioPct", "stressedCet1Pct", "cet1DrawdownBps"),
    });
  }

  if (impliedScbPct !== undefined && scbPct !== undefined) {
    const variance = scbPct - impliedScbPct;
    // RT141-16: Align SCB tolerance with pctTol (0.05 pp)!
    const isUnderstated = variance < -pctTol;
    const isMismatch = Math.abs(variance) > pctTol;
    addCheck({
      id: "BASEL-SCB-BRIDGE",
      kind: "BASEL_STRESS_CCAR",
      sheetName: getRef("scbPct")?.sheet ?? primarySheet,
      category: "CCAR / DFAST Stress Test",
      title: "Stress Capital Buffer (SCB) Implied Bridge (max(2.5%, Drawdown + 4Q Dividends))",
      expectedValue: impliedScbPct,
      actualValue: scbPct,
      variance,
      unit: "PCT",
      currency,
      status: isUnderstated ? "FAIL" : isMismatch ? "WARNING" : "PASS",
      detail: isUnderstated
        ? `BREACH: Reported SCB (${scbPct.toFixed(2)}%) understates implied CCAR SCB (${impliedScbPct.toFixed(2)}%) by ${Math.abs(variance * 100).toFixed(0)} bps.`
        : isMismatch
          ? `WATCH: Reported SCB (${scbPct.toFixed(2)}%) exceeds implied CCAR SCB (${impliedScbPct.toFixed(2)}%) by +${(variance * 100).toFixed(0)} bps (may reflect prior-cycle Fed SCB binding floor).`
          : `PASS: Reported SCB (${scbPct.toFixed(2)}%) matches implied CCAR SCB (${impliedScbPct.toFixed(2)}%).`,
      refs: collectRefs("cet1RatioPct", "stressedCet1Pct", "plannedDividendAddOnPct", "scbPct"),
    });
  }

  // ── 5. MULTI-SEGMENT RWA & EXPOSURE SCHEDULE ──
  let segmentTotalExposure: number | undefined;
  let segmentTotalRwa: number | undefined;
  let segmentTotalStdRwa: number | undefined;
  let segmentWaRiskWeightPct: number | undefined;

  if (segments.length > 0) {
    const seenNames = new Set<string>();
    const dupes: string[] = [];
    let expSum = 0;
    let hasExp = false;
    let rwaSum = 0;
    let hasRwa = false;
    let stdSum = 0;
    let hasStd = false;

    for (let i = 0; i < segments.length; i++) {
      const seg = segments[i]!;
      const normName = seg.segmentName.toLowerCase().trim();
      if (seenNames.has(normName)) dupes.push(seg.segmentName);
      seenNames.add(normName);

      const segSheet = seg.refs?.modeledRwa?.sheet ?? seg.refs?.exposureEad?.sheet ?? primarySheet;
      const effSegRwa = seg.floorAdjustedRwa ?? seg.modeledRwa ?? seg.standardizedRwa;
      if (seg.exposureEad !== undefined) {
        expSum += seg.exposureEad;
        hasExp = true;
      }
      if (effSegRwa !== undefined) {
        rwaSum += effSegRwa;
        hasRwa = true;
      }
      if (seg.standardizedRwa !== undefined) {
        stdSum += seg.standardizedRwa;
        hasStd = true;
      }

      // RT141-16: Negative segment EAD / RWA guard!
      const negSegFields = [
        { name: "Exposure (EAD)", v: seg.exposureEad, ref: seg.refs?.exposureEad },
        { name: "Modeled RWA", v: seg.modeledRwa, ref: seg.refs?.modeledRwa },
        { name: "Standardized RWA", v: seg.standardizedRwa, ref: seg.refs?.standardizedRwa },
        { name: "Floor-Adjusted RWA", v: seg.floorAdjustedRwa, ref: seg.refs?.floorAdjustedRwa },
      ].filter((f) => f.v !== undefined && f.v < 0);
      if (negSegFields.length > 0) {
        addCheck({
          id: `BASEL-SEG-NEG-${i + 1}`,
          kind: "BASEL_SEGMENT_SCHEDULE",
          sheetName: segSheet,
          category: "Segment RWA Schedule",
          title: `Segment "${seg.segmentName}" Has Negative Exposure or RWA`,
          expectedValue: 0,
          actualValue: negSegFields[0]!.v,
          variance: negSegFields[0]!.v,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `${negSegFields.map((f) => `${f.name} = ${formatBaselMoney(f.v, currency)}`).join(", ")} cannot be negative.`,
          refs: negSegFields.map((f) => f.ref).filter((r): r is BaselCellRef => r !== undefined),
        });
      }

      // Risk weight bounds [0%, 1250%]
      if (seg.avgRiskWeightPct !== undefined && (seg.avgRiskWeightPct < 0 || seg.avgRiskWeightPct > 1250)) {
        addCheck({
          id: `BASEL-SEG-RW-BOUNDS-${i + 1}`,
          kind: "BASEL_SEGMENT_SCHEDULE",
          sheetName: segSheet,
          category: "Segment RWA Schedule",
          title: `Segment "${seg.segmentName}" Risk Weight Out of Basel Bounds [0%..1,250%]`,
          expectedValue: 100,
          actualValue: seg.avgRiskWeightPct,
          variance: seg.avgRiskWeightPct,
          unit: "PCT",
          currency,
          status: "FAIL",
          detail: `Risk weight ${seg.avgRiskWeightPct.toFixed(2)}% violates Basel [0%, 1,250%] regulatory range.`,
          refs: seg.refs?.avgRiskWeightPct ? [seg.refs.avgRiskWeightPct] : [],
        });
      }

      // Per-segment RWA = Exposure * (Avg RW / 100)
      const targetRwaForRwCheck = seg.modeledRwa ?? seg.standardizedRwa;
      if (seg.exposureEad !== undefined && seg.avgRiskWeightPct !== undefined && targetRwaForRwCheck !== undefined) {
        const expectedSegRwa = seg.exposureEad * (seg.avgRiskWeightPct / 100);
        const variance = targetRwaForRwCheck - expectedSegRwa;
        const segTol = Math.max(moneyTol * 0.25, Math.abs(expectedSegRwa) * 0.005, 1000);
        const pass = Math.abs(variance) <= segTol;
        addCheck({
          id: `BASEL-SEG-RWA-${i + 1}`,
          kind: "BASEL_SEGMENT_SCHEDULE",
          sheetName: segSheet,
          category: "Segment RWA Schedule",
          title: `Segment "${seg.segmentName}" RWA Proof (EAD × Risk Weight)`,
          expectedValue: expectedSegRwa,
          actualValue: targetRwaForRwCheck,
          variance,
          unit: "MONEY",
          currency,
          status: pass ? "PASS" : "FAIL",
          detail: `EAD ${formatBaselMoney(seg.exposureEad, currency)} × ${seg.avgRiskWeightPct.toFixed(2)}% = ${formatBaselMoney(expectedSegRwa, currency)} vs Reported RWA ${formatBaselMoney(targetRwaForRwCheck, currency)}.`,
          refs: [seg.refs?.exposureEad, seg.refs?.avgRiskWeightPct, seg.refs?.modeledRwa ?? seg.refs?.standardizedRwa].filter(
            (r): r is BaselCellRef => r !== undefined,
          ),
        });
      }

      // Per-segment Basel IV Output Floor Proof
      if (seg.modeledRwa !== undefined && seg.standardizedRwa !== undefined && seg.floorAdjustedRwa !== undefined) {
        const expectedFloorAdj = Math.max(seg.modeledRwa, seg.standardizedRwa * (outputFloorPct / 100));
        const variance = seg.floorAdjustedRwa - expectedFloorAdj;
        const segTol = Math.max(moneyTol * 0.25, Math.abs(expectedFloorAdj) * 0.002, 1000);
        const pass = Math.abs(variance) <= segTol;
        addCheck({
          id: `BASEL-SEG-FLOOR-${i + 1}`,
          kind: "BASEL_SEGMENT_SCHEDULE",
          sheetName: segSheet,
          category: "Segment RWA Schedule",
          title: `Segment "${seg.segmentName}" Basel IV Floor-Adjusted RWA Proof`,
          expectedValue: expectedFloorAdj,
          actualValue: seg.floorAdjustedRwa,
          variance,
          unit: "MONEY",
          currency,
          status: pass ? "PASS" : "FAIL",
          detail: `max(Modeled ${formatBaselMoney(seg.modeledRwa, currency)}, ${outputFloorPct.toFixed(1)}% × Std ${formatBaselMoney(seg.standardizedRwa, currency)}) = ${formatBaselMoney(expectedFloorAdj, currency)} vs Reported ${formatBaselMoney(seg.floorAdjustedRwa, currency)}.`,
          refs: [seg.refs?.modeledRwa, seg.refs?.standardizedRwa, seg.refs?.floorAdjustedRwa].filter(
            (r): r is BaselCellRef => r !== undefined,
          ),
        });
      }
    }

    if (dupes.length > 0) {
      addCheck({
        id: "BASEL-SEG-DUPES",
        kind: "BASEL_SEGMENT_SCHEDULE",
        sheetName: segments[0]?.refs?.modeledRwa?.sheet ?? primarySheet,
        category: "Segment RWA Schedule",
        title: "Duplicate RWA Portfolio Segment Names Detected",
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Duplicate portfolio segments found (${dupes.join(", ")}), risking RWA double-counting.`,
        refs: [],
      });
    }

    if (hasExp) segmentTotalExposure = expSum;
    if (hasRwa) segmentTotalRwa = rwaSum;
    if (hasStd) segmentTotalStdRwa = stdSum;
    if (hasExp && hasRwa && expSum > 0) {
      segmentWaRiskWeightPct = (rwaSum / expSum) * 100;
    }

    // Foot Segment Total RWA back to Summary Total RWA
    if (hasRwa && totalRwa !== undefined) {
      const variance = rwaSum - totalRwa;
      const pass = Math.abs(variance) <= moneyTol;
      addCheck({
        id: "BASEL-SEG-FOOT-RWA",
        kind: "BASEL_SEGMENT_SCHEDULE",
        sheetName: getRef("totalRwa")?.sheet ?? primarySheet,
        category: "Segment RWA Schedule",
        title: "Segment Schedule Total RWA Footing to Summary Total RWA",
        expectedValue: totalRwa,
        actualValue: rwaSum,
        variance,
        unit: "MONEY",
        currency,
        status: pass ? "PASS" : "FAIL",
        detail: `Sum of ${segments.length} segments' RWA (${formatBaselMoney(rwaSum, currency)}) vs Summary Total RWA (${formatBaselMoney(totalRwa, currency)}, diff ${formatBaselMoney(variance, currency)}).`,
        refs: collectRefs("totalRwa"),
      });
    }
  }

  // Final tallies & score
  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const totalChecks = checks.length;

  let baselScore = 100;
  if (totalChecks === 0) {
    baselScore = 0;
  } else {
    const failPenalty = failCount * Math.max(12, Math.round(65 / Math.max(totalChecks, 1)));
    const warnPenalty = warningCount * 4;
    baselScore = Math.max(0, Math.min(100, 100 - failPenalty - warnPenalty));
  }
  const baselGrade = scoreToGrade(baselScore);
  const overallStatus: BaselCapitalAuditReport["overallStatus"] =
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
      commonEquity,
      regulatoryDeductions,
      cet1Capital,
      at1Capital,
      tier1Capital: effectiveTier1,
      tier2Capital,
      totalCapital,
      creditRiskRwa,
      marketRiskRwa,
      operationalRiskRwa,
      cvaRiskRwa,
      irbRwa,
      standardizedRwa,
      outputFloorRwa: outputFloorRwa ?? computedOutputFloorRwa,
      totalRwa,
      totalAssets,
      rwaDensityPct: rwaDensityPct ?? computedRwaDensityPct,
      cet1RatioPct: effectiveCet1Pct,
      tier1RatioPct: effectiveTier1Pct,
      totalCapitalRatioPct: effectiveTotalCapPct,
      ccbPct,
      scbPct,
      gsibSurchargePct,
      ccybPct,
      requiredCet1Pct: effectiveRequiredCet1Pct,
      cet1HeadroomBps: computedHeadroomBps ?? reportedCet1HeadroomBps,
      totalLeverageExposure,
      slrPct: effectiveSlrPct,
      hqla,
      netCashOutflows,
      lcrPct: effectiveLcrPct,
      asf,
      rsf,
      nsfrPct: effectiveNsfrPct,
      stressedCet1Pct,
      cet1DrawdownBps: computedDrawdownBps ?? reportedDrawdownBps,
      plannedDividendAddOnPct,
      impliedScbPct,
      segmentCount: segments.length,
      segmentTotalExposure,
      segmentTotalRwa,
      segmentTotalStdRwa,
      segmentWaRiskWeightPct,
      baselScore,
      baselGrade,
    },
    checks,
    segments,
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
  return escMdInline(s).replace(/\|/g, "\\|");
}

export function renderBaselCapitalMarkdown(
  report: BaselCapitalAuditReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const fmtPct = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fmtBps = (v: number | undefined) =>
    v !== undefined && Number.isFinite(v) ? `${v >= 0 ? "+" : ""}${v.toFixed(0)} bps` : "—";

  const lines: string[] = [
    `# Crossfoot Basel III / IV Bank Capital Adequacy, RWA & Liquidity Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${escMdInline(report.version)} (Enterprise Super-Engine #29 · 1,640 Canonical Functions)`,
    `- **Source:** \`${escMdInline(report.sourceName)}\` (${report.sourceKind.toUpperCase()})`,
    ...(engagement?.clientName ? [`- **Institution / Client:** ${escMdInline(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Reporting Period:** ${escMdInline(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${escMdInline(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${escMdInline(engagement.reviewer)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.baselScore}/100 (${m.baselGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive Capital, RWA & Liquidity Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| CET1 Capital | ${formatBaselMoney(m.cet1Capital, m.currency)} |`,
    `| Tier 1 Capital | ${formatBaselMoney(m.tier1Capital, m.currency)} |`,
    `| Total Regulatory Capital | ${formatBaselMoney(m.totalCapital, m.currency)} |`,
    `| Total Risk-Weighted Assets (RWA) | ${formatBaselMoney(m.totalRwa, m.currency)} |`,
    `| Basel IV Output Floor RWA | ${formatBaselMoney(m.outputFloorRwa, m.currency)} |`,
    `| RWA Density | ${fmtPct(m.rwaDensityPct)} |`,
    `| CET1 Ratio | ${fmtPct(m.cet1RatioPct)} |`,
    `| Required All-In CET1 (Min + Buffers) | ${fmtPct(m.requiredCet1Pct)} |`,
    `| CET1 MDA Headroom | ${fmtBps(m.cet1HeadroomBps)} |`,
    `| Tier 1 Capital Ratio | ${fmtPct(m.tier1RatioPct)} |`,
    `| Total Capital Ratio | ${fmtPct(m.totalCapitalRatioPct)} |`,
    `| Supplementary Leverage Ratio (SLR) | ${fmtPct(m.slrPct)} |`,
    `| Liquidity Coverage Ratio (LCR) | ${fmtPct(m.lcrPct)} |`,
    `| Net Stable Funding Ratio (NSFR) | ${fmtPct(m.nsfrPct)} |`,
    `| CCAR Severely Adverse Min CET1 | ${fmtPct(m.stressedCet1Pct)} |`,
    `| Stress Capital Buffer (SCB) | ${fmtPct(m.scbPct)} |`,
    "",
  ];

  if (report.segments.length > 0) {
    lines.push("## Multi-Segment RWA & Exposure Schedule", "");
    lines.push("| Portfolio Segment | Approach | Exposure (EAD) | Avg RW % | Modeled RWA | Std RWA | Floor-Adj RWA |");
    lines.push("|---|---|---:|---:|---:|---:|---:|");
    for (const s of report.segments) {
      lines.push(
        `| ${escMdCell(s.segmentName)} | ${escMdCell(s.approach ?? "—")} | ${formatBaselMoney(s.exposureEad, m.currency)} | ${fmtPct(s.avgRiskWeightPct)} | ${formatBaselMoney(s.modeledRwa, m.currency)} | ${formatBaselMoney(s.standardizedRwa, m.currency)} | ${formatBaselMoney(s.floorAdjustedRwa, m.currency)} |`,
      );
    }
    lines.push(
      `| **Total / Weighted Avg** | — | **${formatBaselMoney(m.segmentTotalExposure, m.currency)}** | **${fmtPct(m.segmentWaRiskWeightPct)}** | **${formatBaselMoney(m.segmentTotalRwa, m.currency)}** | **${formatBaselMoney(m.segmentTotalStdRwa, m.currency)}** | — |`,
      "",
    );
  }

  lines.push("## Deterministic Tie-Out & Adequacy Checks", "");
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
    "*Automated deterministic tie-out by Crossfoot (100% local, zero-upload). Not a regulatory filing attestation or audit opinion.*",
  );
  return lines.join("\n");
}
