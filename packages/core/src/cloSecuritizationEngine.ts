/**
 * Crossfoot v14.3.0 — Enterprise Platform Super-Engine #21 (1,560 CANONICAL FNS!):
 * Institutional CLO (Collateralized Loan Obligation) & Securitization OC/IC Coverage Tests,
 * Par Build/Haircut, Tranche Cash-Flow Waterfall & Equity Tranche IRR Audit Engine
 * (Hardened by Round 133 Staff Red-Team Audit — 21/21 findings closed!)
 *
 * Deterministic, zero-upload verification of Institutional Broadly Syndicated Loan (BSL) &
 * Middle-Market CLO Trustee Reports and Securitization Waterfall Models:
 *  1. Collateral Pool & Adjusted Collateral Principal Amount (ACPA):
 *     Gross Collateral Principal = Performing Loan Par + Principal Cash;
 *     ACPA = Gross Collateral Principal − CCC Excess Haircut − Defaulted Loan Haircut − Discount/Long-Dated Haircut;
 *     CCC Bucket (%) = CCC Par / Total Collateral Par × 100 vs CCC Excess Limit (default 7.50%);
 *     Par Build / (Burn) = Current ACPA − Initial Target Par;
 *     Collateral Quality Tests (CQT): WAS (bps), WARF, WAL (yrs), Diversity Score
 *  2. Capital Structure, Cumulative Tranche Debt & OC Coverage Tests:
 *     Tranche Par Footing (Class X / AAA / AA / A / BBB / BB / Subordinated Notes === Total Capital Structure);
 *     Tranche % of Capital Structure sums to 100.00% & matches Par / Total Cap;
 *     Class X OC Ratio (%) = ACPA / Cumulative Rated Debt through Class X × 100;
 *     Fail-Closed OC Coverage Covenant Gate (both computed & reported ratios checked; FAIL + score cap <=40/F on breach!);
 *     Interest Diversion / Reinvestment OC Test
 *  3. Interest Waterfall, IC Coverage Tests & CLO Equity Distributions:
 *     Net Interest Available = Collateral Interest Proceeds − Trustee & Admin Fees − Senior Management Fee;
 *     Class X IC Ratio (%) = Net Interest Available / Cumulative Rated Tranche Interest through Class X × 100;
 *     Fail-Closed IC Coverage Covenant Gate (both tranche & summary IC tests; FAIL + score cap <=40/F on breach!);
 *     Residual Equity Distribution = Net Interest Available − Total Rated Tranche Interest − Subordinated Mgmt Fee − Incentive Mgmt Fee − Interest Diversion;
 *     CRITICAL INDENTURE GATE: FAIL if Equity receives > $0 while ANY OC or IC Test (computed OR reported, tranche OR summary) is in BREACH!
 *     Annualized Equity Cash-on-Cash Yield (%) & Equity Tranche IRR Validation
 *  4. Fail-Closed Formula Error Gate, Multi-Currency Isolation (XLSX/PDF/Tranches), Multi-Table Split OC/IC Merging & Warnings Surfacing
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

export interface CloCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type CloCheckKind =
  | "CLO_EVAL_ERROR"
  | "CLO_COLLATERAL_ACPA"
  | "CLO_OC_TESTS"
  | "CLO_IC_WATERFALL";

export interface CloAuditCheck {
  id: string;
  kind: CloCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "BPS" | "SCORE" | "YEARS";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: CloCellRef[];
}

export interface CloTrancheRow {
  trancheLabel: string;
  row: number;
  isEquity: boolean;
  parBalance?: number;
  pctOfCapStruct?: number;
  spreadBps?: number;
  interestDue?: number;
  ocRatioPct?: number;
  ocTriggerPct?: number;
  icRatioPct?: number;
  icTriggerPct?: number;
  refs?: Partial<
    Record<
      "parBalance" | "pctOfCapStruct" | "spreadBps" | "interestDue" | "ocRatioPct" | "ocTriggerPct" | "icRatioPct" | "icTriggerPct",
      CloCellRef
    >
  >;
}

export interface CloMetrics {
  currency: string;
  // Collateral Pool & ACPA
  performingLoanPar?: number;
  principalCash?: number;
  grossCollateralPar?: number;
  cccPar?: number;
  cccBucketPct?: number;
  cccExcessHaircut?: number;
  defaultedHaircut?: number;
  discountHaircut?: number;
  acpa?: number;
  targetPar?: number;
  parBuildBurn?: number;
  // Collateral Quality Tests (CQT)
  wasBps?: number;
  warf?: number;
  walYears?: number;
  diversityScore?: number;
  // Capital Structure & OC
  totalRatedDebt?: number;
  subordinatedNotesPar?: number;
  totalCapitalStructure?: number;
  equityCushionPct?: number;
  classAOcRatioPct?: number;
  classAOcTriggerPct?: number;
  seniorOcRatioPct?: number;
  seniorOcTriggerPct?: number;
  mezzOcRatioPct?: number;
  mezzOcTriggerPct?: number;
  juniorOcRatioPct?: number;
  juniorOcTriggerPct?: number;
  reinvestmentOcRatioPct?: number;
  reinvestmentOcTriggerPct?: number;
  // Interest Waterfall & IC
  grossInterestProceeds?: number;
  trusteeAdminFees?: number;
  seniorMgmtFee?: number;
  netInterestAvailable?: number;
  totalRatedTrancheInterest?: number;
  subordinatedMgmtFee?: number;
  incentiveMgmtFee?: number;
  interestDiversionAmount?: number;
  seniorIcRatioPct?: number;
  seniorIcTriggerPct?: number;
  mezzIcRatioPct?: number;
  mezzIcTriggerPct?: number;
  juniorIcRatioPct?: number;
  juniorIcTriggerPct?: number;
  residualEquityDist?: number;
  annualizedEquityCashYieldPct?: number;
  equityIrrPct?: number;
  periodsPerYear: number;
  // Score
  cloScore: number;
  cloGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface CloAuditReport {
  version: string;
  evaluatedAtIso: string;
  sourceName: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: CloMetrics;
  trancheSchedule: CloTrancheRow[];
  checks: CloAuditCheck[];
  warnings: string[];
}

export interface CloAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface CloAuditOptions {
  /** Maximum CCC/Caa bucket concentration (%) before excess haircut / Watch (default 7.50%) */
  maxCccPct?: number;
  /** Minimum Weighted Average Spread (bps) covenant before Watch (default 325 bps) */
  minWasBps?: number;
  /** Maximum Weighted Average Rating Factor (WARF) before Watch (default 2900) */
  maxWarf?: number;
  /** Maximum Weighted Average Life (years) before Watch (default 8.0 years) */
  maxWalYears?: number;
  /** Payment periods per year for annualized Equity Cash-on-Cash yield (default auto-detected 4 for Quarterly, 12 for Monthly, 2 for Semi-Annual, 1 for Annual) */
  periodsPerYear?: number;
  /** Materiality tolerance in currency units */
  materiality?: number;
  /** Optional explicit ISO-4217 currency override */
  currency?: string;
}

interface ExtractedItem {
  value: number;
  rawValue: number;
  isPctFormat: boolean;
  isBpsText?: boolean;
  ref: CloCellRef;
  label: string;
  col: number;
  row: number;
  scale: number;
  currency?: string;
}

interface CloFieldMap {
  performingLoanPar?: ExtractedItem;
  principalCash?: ExtractedItem;
  grossCollateralPar?: ExtractedItem;
  cccPar?: ExtractedItem;
  cccBucketPct?: ExtractedItem;
  cccExcessHaircut?: ExtractedItem;
  defaultedHaircut?: ExtractedItem;
  discountHaircut?: ExtractedItem;
  acpa?: ExtractedItem;
  targetPar?: ExtractedItem;
  parBuildBurn?: ExtractedItem;

  wasBps?: ExtractedItem;
  warf?: ExtractedItem;
  walYears?: ExtractedItem;
  diversityScore?: ExtractedItem;

  totalRatedDebt?: ExtractedItem;
  subordinatedNotesPar?: ExtractedItem;
  totalCapitalStructure?: ExtractedItem;
  equityCushionPct?: ExtractedItem;
  classAOcRatioPct?: ExtractedItem;
  classAOcTriggerPct?: ExtractedItem;
  seniorOcRatioPct?: ExtractedItem;
  seniorOcTriggerPct?: ExtractedItem;
  mezzOcRatioPct?: ExtractedItem;
  mezzOcTriggerPct?: ExtractedItem;
  juniorOcRatioPct?: ExtractedItem;
  juniorOcTriggerPct?: ExtractedItem;
  reinvestmentOcRatioPct?: ExtractedItem;
  reinvestmentOcTriggerPct?: ExtractedItem;

  grossInterestProceeds?: ExtractedItem;
  trusteeAdminFees?: ExtractedItem;
  seniorMgmtFee?: ExtractedItem;
  netInterestAvailable?: ExtractedItem;
  totalRatedTrancheInterest?: ExtractedItem;
  subordinatedMgmtFee?: ExtractedItem;
  incentiveMgmtFee?: ExtractedItem;
  interestDiversionAmount?: ExtractedItem;
  seniorIcRatioPct?: ExtractedItem;
  seniorIcTriggerPct?: ExtractedItem;
  mezzIcRatioPct?: ExtractedItem;
  mezzIcTriggerPct?: ExtractedItem;
  juniorIcRatioPct?: ExtractedItem;
  juniorIcTriggerPct?: ExtractedItem;
  residualEquityDist?: ExtractedItem;
  annualizedEquityCashYieldPct?: ExtractedItem;
  equityIrrPct?: ExtractedItem;
}

const EXCEL_ERR_RE = /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|FIELD!|UNKNOWN!|GETTING_DATA)$/i;

// RT133-18: Explicit OC/IC ratio key set instead of substring `/oc|ic/`!
const CLO_OC_IC_PCT_KEYS = new Set<keyof CloFieldMap>([
  "classAOcRatioPct",
  "classAOcTriggerPct",
  "seniorOcRatioPct",
  "seniorOcTriggerPct",
  "mezzOcRatioPct",
  "mezzOcTriggerPct",
  "juniorOcRatioPct",
  "juniorOcTriggerPct",
  "reinvestmentOcRatioPct",
  "reinvestmentOcTriggerPct",
  "seniorIcRatioPct",
  "seniorIcTriggerPct",
  "mezzIcRatioPct",
  "mezzIcTriggerPct",
  "juniorIcRatioPct",
  "juniorIcTriggerPct",
]);

const CLO_PCT_KEYS = new Set<keyof CloFieldMap>([
  "cccBucketPct",
  "equityCushionPct",
  "annualizedEquityCashYieldPct",
  "equityIrrPct",
  ...CLO_OC_IC_PCT_KEYS,
]);

const CLO_BPS_KEYS = new Set<keyof CloFieldMap>(["wasBps"]);
const CLO_SCORE_KEYS = new Set<keyof CloFieldMap>(["warf", "diversityScore"]);
const CLO_YEARS_KEYS = new Set<keyof CloFieldMap>(["walYears"]);

const CLO_ANCHOR_KEYS = new Set<keyof CloFieldMap>([
  "acpa",
  "performingLoanPar",
  "cccExcessHaircut",
  "defaultedHaircut",
  "discountHaircut",
  "wasBps",
  "warf",
  "walYears",
  "classAOcRatioPct",
  "seniorOcRatioPct",
  "mezzOcRatioPct",
  "juniorOcRatioPct",
  "reinvestmentOcRatioPct",
  "seniorIcRatioPct",
  "mezzIcRatioPct",
  "juniorIcRatioPct",
  "subordinatedNotesPar",
  "totalRatedDebt",
  "totalRatedTrancheInterest",
  "annualizedEquityCashYieldPct",
  "equityIrrPct",
]);

function isNonMoneyKey(k: keyof CloFieldMap): boolean {
  return CLO_PCT_KEYS.has(k) || CLO_BPS_KEYS.has(k) || CLO_SCORE_KEYS.has(k) || CLO_YEARS_KEYS.has(k);
}

function normLabel(s: string): string {
  return s
    .toLowerCase()
    .replace(/[\u2010-\u2015\u2212]/g, "-")
    .replace(/\s+/g, " ")
    .trim();
}

function normTrancheKey(s: string): string {
  const n = normLabel(s);
  const m = /^class\s+([a-f](?:-[12][a-z]?(?:r|l)?)?|x)\b/i.exec(n);
  if (m) return `class_${m[1]!.toLowerCase()}`;
  if (/\b(?:subordinated\s*notes?|sub\s*notes?|clo\s*equity|equity\s*tranche|income\s*notes?|preferred\s*shares?)\b/.test(n)) {
    return "subordinated_equity";
  }
  return n.replace(/\s*\([^)]*\)\s*/g, " ").replace(/\s+/g, " ").trim();
}

function isIndexMarkerCell(s: string): boolean {
  const t = s.trim();
  if (!t) return true;
  if (/^\(?\d{1,3}[a-z]?\)?[.)]?$/i.test(t)) return true;
  if (/^\([a-z]\)$/i.test(t)) return true;
  if (/^[a-z]\)$/i.test(t)) return true;
  if (/^(?:i{1,3}|iv|v|vi{0,3}|ix|x)\.?$/i.test(t)) return true;
  return false;
}

// RT133-03: Check US$ BEFORE S$, and anchor ALL 2-char currency prefixes with `(?<![A-Za-z])` so US$ never collides with SGD, CA$ never collides with AUD, AR$/BR$ never collide with BRL!
function detectCurrencyFromNumFmt(fmt: string | undefined): string | undefined {
  if (!fmt) return undefined;
  const cleaned = fmt
    .replace(/\[[^\]]*\]/g, (m) => {
      if (/\[\$(?:€|EUR)/i.test(m)) return " __EUR__ ";
      if (/\[\$(?:£|GBP)/i.test(m)) return " __GBP__ ";
      if (/\[\$(?:¥|JPY)/i.test(m)) return " __JPY__ ";
      if (/\[\$(?:CNY|CN¥)/i.test(m)) return " __CNY__ ";
      if (/\[\$(?:CHF)/i.test(m)) return " __CHF__ ";
      if (/\[\$(?:CAD|C\$)/i.test(m)) return " __CAD__ ";
      if (/\[\$(?:AUD|A\$)/i.test(m)) return " __AUD__ ";
      if (/\[\$(?:NZD|NZ\$)/i.test(m)) return " __NZD__ ";
      if (/\[\$(?:HKD|HK\$)/i.test(m)) return " __HKD__ ";
      if (/\[\$(?:SGD|S\$)/i.test(m)) return " __SGD__ ";
      if (/\[\$(?:INR|₹)/i.test(m)) return " __INR__ ";
      if (/\[\$(?:KRW|₩)/i.test(m)) return " __KRW__ ";
      if (/\[\$(?:BRL|R\$)/i.test(m)) return " __BRL__ ";
      if (/\[\$(?:MXN|MX\$)/i.test(m)) return " __MXN__ ";
      if (/\[\$(?:TWD|NT\$)/i.test(m)) return " __TWD__ ";
      if (/\[\$(?:USD|US\$|\$-|\$)/i.test(m)) return " __USD__ ";
      return " ";
    })
    .replace(/"([^"]*)"/g, " $1 ");
  if (/__EUR__|€|\bEUR\b/i.test(cleaned)) return "EUR";
  if (/__GBP__|£|\bGBP\b/i.test(cleaned)) return "GBP";
  if (/__JPY__|\bJPY\b/i.test(cleaned)) return "JPY";
  if (/__CNY__|\bCNY\b/i.test(cleaned)) return "CNY";
  if (/__CHF__|\bCHF\b/i.test(cleaned)) return "CHF";
  if (/__USD__|(?<![A-Za-z])US\$|\bUSD\b/i.test(cleaned)) return "USD";
  if (/__CAD__|(?<![A-Za-z])(?:CA|C)\$|\bCAD\b/i.test(cleaned)) return "CAD";
  if (/__AUD__|(?<![A-Za-z])(?:AU|A)\$|\bAUD\b/i.test(cleaned)) return "AUD";
  if (/__NZD__|(?<![A-Za-z])NZ\$|\bNZD\b/i.test(cleaned)) return "NZD";
  if (/__HKD__|(?<![A-Za-z])HK\$|\bHKD\b/i.test(cleaned)) return "HKD";
  if (/__SGD__|(?<![A-Za-z])S\$|\bSGD\b/i.test(cleaned)) return "SGD";
  if (/__INR__|₹|\bINR\b/i.test(cleaned)) return "INR";
  if (/__KRW__|₩|\bKRW\b/i.test(cleaned)) return "KRW";
  if (/__BRL__|(?<![A-Za-z])R\$|\bBRL\b/i.test(cleaned)) return "BRL";
  if (/__MXN__|(?<![A-Za-z])MX\$|\bMXN\b/i.test(cleaned)) return "MXN";
  if (/__TWD__|(?<![A-Za-z])NT\$|\bTWD\b/i.test(cleaned)) return "TWD";
  if (/(?<![A-Za-z])\$/.test(cleaned)) return "USD";
  return undefined;
}

function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  if (/€|\bEUR\b/i.test(text)) return "EUR";
  if (/£|\bGBP\b/i.test(text)) return "GBP";
  if (/\bJPY\b|¥(?=\s*\d)/i.test(text)) return "JPY";
  if (/\bCNY\b/i.test(text)) return "CNY";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/(?<![A-Za-z])US\$|\bUSD\b/i.test(text)) return "USD";
  if (/(?<![A-Za-z])(?:CA|C)\$|\bCAD\b/i.test(text)) return "CAD";
  if (/(?<![A-Za-z])(?:AU|A)\$|\bAUD\b/i.test(text)) return "AUD";
  if (/(?<![A-Za-z])NZ\$|\bNZD\b/i.test(text)) return "NZD";
  if (/(?<![A-Za-z])HK\$|\bHKD\b/i.test(text)) return "HKD";
  if (/(?<![A-Za-z])S\$|\bSGD\b/i.test(text)) return "SGD";
  if (/₹|\bINR\b/i.test(text)) return "INR";
  if (/₩|\bKRW\b/i.test(text)) return "KRW";
  if (/(?<![A-Za-z])R\$|\bBRL\b/i.test(text)) return "BRL";
  if (/(?<![A-Za-z])MX\$|\bMXN\b/i.test(text)) return "MXN";
  if (/(?<![A-Za-z])NT\$|\bTWD\b/i.test(text)) return "TWD";
  if (/(?<![A-Za-z])\$/.test(text)) return "USD";
  return undefined;
}

// RT133-13: Support `(in $M)`, `(in €M)`, `(in $K)`, `(in $B)`, all major ISO codes, and NEVER match bare `(B)` credit rating!
const CCY_TOK = "(?:(?:us|ca|au|nz|hk|mx|nt|c|a|s|r)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|cny|hkd|sgd|inr|krw|brl|mxn|twd)";
const BILLION_LABEL_RE = new RegExp(
  `\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:billions?|bn|b)\\s*\\)|\\(\\s*(?:in\\s+)?(?:billions?|bn)\\s*\\)|\\bin\\s+(?:${CCY_TOK}\\s*)?(?:billions?|bn)\\b|\\bin\\s+${CCY_TOK}b\\b`,
  "i",
);
const MILLION_LABEL_RE = new RegExp(
  `\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:millions?|mm|mn|m)\\s*\\)|\\(\\s*(?:in\\s+)?(?:millions?|mm|mn)\\s*\\)|\\bin\\s+(?:${CCY_TOK}\\s*)?(?:millions?|mm|mn)\\b|\\bin\\s+${CCY_TOK}mm?\\b`,
  "i",
);
const THOUSAND_LABEL_RE = new RegExp(
  `\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:thousands?|'?000'?s?|k)\\s*\\)|\\(\\s*(?:in\\s+)?(?:thousands?|'?000'?s?|k)\\s*\\)|\\bin\\s+(?:${CCY_TOK}\\s*)?(?:thousands?|'?000'?s?)\\b|\\bin\\s+${CCY_TOK}k\\b`,
  "i",
);

function detectUnitScaleFromLabel(label: string): number | undefined {
  if (BILLION_LABEL_RE.test(label)) return 1e9;
  if (MILLION_LABEL_RE.test(label)) return 1e6;
  if (THOUSAND_LABEL_RE.test(label)) return 1e3;
  return undefined;
}

// RT133-01 + RT133-03: Strip multi-char currency prefixes (`US$`, `CA$`, `AU$`, `HK$`, `NZ$`, `MX$`, `NT$`, `S$`, `R$`, `C$`, `A$`) AND parse spaced word-unit suffix ("5.0 million", "$5.0 mn") cleanly without double-scaling!
function normalizeSpacedWordSuffix(raw: string): { text: string; wordScale: number } {
  const strippedCcy = raw.trim().replace(/(?<![A-Za-z])(?:US|CA|AU|NZ|HK|MX|NT|C|A|S|R)\$/i, "$");
  const m = /^(.+?)\s+(billions?|bn|millions?|mn|thousands?)\s*$/i.exec(strippedCcy);
  if (!m) return { text: strippedCcy, wordScale: 1 };
  const u = m[2]!.toLowerCase();
  if (u.startsWith("b")) return { text: m[1]!.trim(), wordScale: 1e9 };
  if (u.startsWith("m")) return { text: m[1]!.trim(), wordScale: 1e6 };
  return { text: m[1]!.trim(), wordScale: 1e3 };
}

function classifyCloLabel(rawLabel: string): keyof CloFieldMap | undefined {
  const s = normLabel(rawLabel);
  if (!s || s.length > 140) return undefined;
  // Strip parenthetical covenant hints when checking pure trigger vs actual CQT lines (RT133-11)
  const sNoParens = s.replace(/\([^)]*\)/g, " ").replace(/\s+/g, " ").trim();

  const isPctHint = /(?:\(%\)|%|\b(?:pct|percent|ratio|rate|yield|cushion|irr)\b)/i.test(s);
  const isMoneyHint =
    /(?:\(\s*(?:(?:us|ca|au|nz|hk|s|r)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|chf|jpy|hkd|sgd)?\s*(?:mm?|mn|k|bn|b)?\s*\)|[$€£¥₹₩]|\b(?:dollars?|amount|par|balance|haircut|shortfall|deficit|cure|fees?|proceeds|cash|interest\s+due|distribution|diversion|burn|build|millions?|thousands?|billions?)\b)/i.test(
      s,
    );

  // 1. Collateral Pool & ACPA
  if (/\b(?:adjusted\s*collateral\s*principal(?:\s*amount)?|acpa|oc\s*numerator)\b/.test(s) && !isPctHint) return "acpa";
  if (/\b(?:performing\s*(?:loan\s*|collateral\s*)?par|performing\s*collateral\s*principal|aggregate\s*performing\s*par|collateral\s*loan\s*par)\b/.test(s) && !isPctHint) return "performingLoanPar";
  if (/\b(?:principal\s*(?:collection\s*)?cash|eligible\s*principal\s*cash|cash\s*in\s*principal\s*account)\b/.test(s) && !isPctHint) return "principalCash";
  if (/\b(?:gross\s*collateral\s*(?:principal|par)|total\s*(?:gross\s*)?collateral\s*(?:principal|par)|aggregate\s*collateral\s*(?:principal|par))\b/.test(s) && !isPctHint) return "grossCollateralPar";
  if (/\b(?:ccc(?:\s*\/\s*caa)?\s*excess\s*(?:haircut|adjustment)|ccc\s*haircut|ccc\s*adjustment)\b/.test(s) && !isPctHint) return "cccExcessHaircut";
  if (/\b(?:defaulted\s*(?:loan|obligation|asset)?\s*haircut|defaulted\s*collateral\s*haircut)\b/.test(s) && !isPctHint) return "defaultedHaircut";
  if (/\b(?:discount(?:ed)?\s*(?:obligation|loan)?\s*haircut|deep\s*discount\s*haircut|long[\s-]*dated\s*(?:obligation\s*|loan\s*)?haircut)\b/.test(s) && !isPctHint) return "discountHaircut";
  if (/\b(?:ccc(?:\s*\/\s*caa)?\s*(?:bucket|concentration|share|exposure))\b/.test(s) && !isMoneyHint) return "cccBucketPct";
  if (/\b(?:ccc(?:\s*\/\s*caa)?\s*(?:par|loans?|balance|principal|assets?|bucket\s*(?:par|balance|amount|exposure)))\b/.test(s) && !isPctHint) return "cccPar";
  if (/\b(?:initial\s*target\s*par|target\s*(?:initial\s*)?par(?:\s*amount)?|closing\s*target\s*par)\b/.test(s) && !isPctHint) return "targetPar";
  if (/\b(?:par\s*build(?:\s*\/\s*\(?burn\)?)?|par\s*burn|cumulative\s*par\s*(?:gain|loss|build))\b/.test(s) && !isPctHint) return "parBuildBurn";

  // 2. Collateral Quality Tests (CQT) — RT133-11: protect against English "was", allow "(Min 325 bps)"/"(Max 2900)" hints, require !isMoneyHint!
  const isPureCqtCovenant = /\b(?:trigger|covenant|limit|threshold|minimum|min|maximum|max)\b/.test(sNoParens);
  const isEnglishWas = /\b(?:was\s+(?:restated|retired|paid|waived|reduced|issued|updated|adjusted)|(?:prior|year|par|debt|revenue|income|fee|date|balance)\s+was)\b/.test(s);
  if (
    !isEnglishWas &&
    !isMoneyHint &&
    !isPureCqtCovenant &&
    /(?:weighted\s*average\s*spread|\bw\.a\.s\.?\b|\bwas\b(?=\s*(?:\(|bps|%|test|actual|$)))/.test(s)
  ) {
    return "wasBps";
  }
  if (!isMoneyHint && !isPureCqtCovenant && /\b(?:weighted\s*average\s*rating\s*factor|warf)\b/.test(s)) return "warf";
  if (!isMoneyHint && !isPureCqtCovenant && /\b(?:weighted\s*average\s*life|wal)\b/.test(s)) return "walYears";
  if (!isMoneyHint && !isPureCqtCovenant && /\b(?:moody'?s?\s*)?diversity\s*score\b/.test(s)) return "diversityScore";

  // 3. Capital Structure & Summary OC/IC Coverage Tests (RT133-04 + RT133-11 + RT133-18)
  if (/\b(?:total\s*rated\s*(?:debt|notes|tranches|liabilities)|aggregate\s*rated\s*(?:debt|notes))\b/.test(s) && !isPctHint && !/\binterest\b/.test(s)) return "totalRatedDebt";
  if (/\b(?:subordinated\s*notes(?:\s*par|\s*\(equity\))?|clo\s*equity\s*(?:tranche|par|notes)|equity\s*tranche\s*par|income\s*notes\s*par)\b/.test(s) && !isPctHint && !/\b(?:dist|distribution|cash|yield|irr)\b/.test(s)) return "subordinatedNotesPar";
  if (/\b(?:total\s*(?:capital\s*structure|clo\s*(?:liabilities|size|capitalization)|liabilities\s*(?:&|and)\s*equity|deal\s*size))\b/.test(s) && !isPctHint) return "totalCapitalStructure";
  if (/\b(?:equity\s*(?:cushion|subordination|tranche\s*share)|subordinated\s*notes\s*(?:%|pct|share))\b/.test(s) && !isMoneyHint) return "equityCushionPct";

  const isTriggerWord = /\b(?:trigger|covenant|minimum|min|threshold|required)\b/.test(s);
  const isOcWord = /\b(?:oc|overcollateralization)\b/.test(s);
  const isIcWord = /\b(?:ic|interest\s*coverage)\b/.test(s);

  if (isOcWord && !isMoneyHint) {
    if (/\b(?:reinvestment|interest\s*diversion)\b/.test(s)) {
      return isTriggerWord ? "reinvestmentOcTriggerPct" : "reinvestmentOcRatioPct";
    }
    if (/\b(?:class\s*a\b(?!\s*\/\s*b)|aaa\b(?!\s*\/\s*aa))\b/.test(s)) {
      return isTriggerWord ? "classAOcTriggerPct" : "classAOcRatioPct";
    }
    if (/\b(?:senior|class\s*a\s*\/\s*b|aaa\s*\/\s*aa|class\s*b|aa)\b/.test(s)) {
      return isTriggerWord ? "seniorOcTriggerPct" : "seniorOcRatioPct";
    }
    if (/\b(?:mezz(?:anine)?|class\s*c|class\s*d|single[\s-]*a|bbb)\b/.test(s)) {
      return isTriggerWord ? "mezzOcTriggerPct" : "mezzOcRatioPct";
    }
    if (/\b(?:junior|class\s*e|bb)\b/.test(s)) {
      return isTriggerWord ? "juniorOcTriggerPct" : "juniorOcRatioPct";
    }
  }

  if (isIcWord && !isMoneyHint) {
    if (/\b(?:senior|class\s*a(?:\s*\/\s*b)?|aaa(?:\s*\/\s*aa)?|class\s*b|aa)\b/.test(s)) {
      return isTriggerWord ? "seniorIcTriggerPct" : "seniorIcRatioPct";
    }
    if (/\b(?:mezz(?:anine)?|class\s*c|class\s*d|bbb)\b/.test(s)) {
      return isTriggerWord ? "mezzIcTriggerPct" : "mezzIcRatioPct";
    }
    if (/\b(?:junior|class\s*e|bb)\b/.test(s)) {
      return isTriggerWord ? "juniorIcTriggerPct" : "juniorIcRatioPct";
    }
  }

  // 4. Interest Waterfall & CLO Equity Returns (RT133-18 aliases)
  if (/\b(?:gross\s*(?:collateral\s*)?interest\s*proceeds|collateral\s*interest\s*(?:proceeds|collections)|total\s*interest\s*proceeds|interest\s*collections)\b/.test(s) && !isPctHint) return "grossInterestProceeds";
  if (/\b(?:trustee\s*(?:&|and)?\s*admin(?:istrative)?\s*fees?|administrative\s*expenses?|trustee\s*fees?)\b/.test(s) && !isPctHint) return "trusteeAdminFees";
  if (/\b(?:senior\s*(?:collateral\s*)?(?:management|mgmt)\s*fees?)\b/.test(s) && !isPctHint) return "seniorMgmtFee";
  if (/\b(?:net\s*interest\s*available|interest\s*available\s*for\s*(?:tranches|debt|waterfall)|ic\s*numerator)\b/.test(s) && !isPctHint) return "netInterestAvailable";
  if (/\b(?:total\s*rated\s*(?:tranche\s*|note\s*)?interest(?:\s*due|\s*paid)?|aggregate\s*tranche\s*interest|total\s*tranche\s*interest(?:\s*due)?|total\s*debt\s*interest\s*due)\b/.test(s) && !isPctHint) return "totalRatedTrancheInterest";
  if (/\b(?:subordinated\s*(?:collateral\s*)?(?:management|mgmt)\s*fees?|junior\s*(?:management|mgmt)\s*fees?)\b/.test(s) && !isPctHint) return "subordinatedMgmtFee";
  if (/\b(?:incentive\s*(?:collateral\s*)?(?:management|mgmt)\s*fees?)\b/.test(s) && !isPctHint) return "incentiveMgmtFee";
  if (/\b(?:interest\s*diversion(?:\s*(?:amount|redirected|to\s*principal))?|oc\s*cure\s*diversion)\b/.test(s) && !isPctHint && !isOcWord) return "interestDiversionAmount";
  if (/\b(?:residual\s*(?:cash\s*to\s*)?(?:clo\s*)?equity|equity\s*(?:tranche\s*)?(?:distribution|cash\s*distribution|interest\s*distribution)|subordinated\s*notes?\s*distribution|distribution\s+to\s+subordinated\s*notes?)\b/.test(s) && !isPctHint) return "residualEquityDist";
  if (/\b(?:annualized\s*equity\s*(?:cash[\s-]*on[\s-]*cash|distribution|yield)|equity\s*cash[\s-]*on[\s-]*cash(?:\s*yield|\s*return)?|equity\s*distribution\s*(?:yield|rate))\b/.test(s)) return "annualizedEquityCashYieldPct";
  if (/\b(?:equity\s*(?:tranche\s*)?irr|subordinated\s*notes?\s*irr|clo\s*equity\s*irr)\b/.test(s)) return "equityIrrPct";

  return undefined;
}

function parseCloCellValue(
  cell: XlsxCellModel,
  key: keyof CloFieldMap,
  sheetScale: number,
  rowLabel: string,
): { value: number; rawValue: number; isPctFormat: boolean; isBpsText?: boolean; currency?: string } | undefined {
  const numFmt = cell.numFmt ?? "";
  const isPctFmt = /%/.test(numFmt) && !/["'][^"']*%[^"']*["']/.test(numFmt);
  const fmtCurrency = detectCurrencyFromNumFmt(numFmt);
  const rawVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  const isOcIcKey = CLO_OC_IC_PCT_KEYS.has(key);

  if (typeof rawVal === "number" && Number.isFinite(rawVal)) {
    if (isNonMoneyKey(key)) {
      if (CLO_PCT_KEYS.has(key)) {
        const pctVal = isPctFmt
          ? rawVal * 100
          : isOcIcKey
            ? rawVal > 0 && rawVal <= 5.0
              ? rawVal * 100
              : rawVal
            : rawVal > 0 && rawVal <= 1.0
              ? rawVal * 100
              : rawVal;
        return { value: pctVal, rawValue: rawVal, isPctFormat: isPctFmt, currency: fmtCurrency };
      }
      if (CLO_BPS_KEYS.has(key)) {
        const bpsVal = isPctFmt ? rawVal * 10_000 : rawVal > 0 && rawVal <= 0.25 ? rawVal * 10_000 : rawVal;
        return { value: bpsVal, rawValue: rawVal, isPctFormat: isPctFmt, currency: fmtCurrency };
      }
      return { value: rawVal, rawValue: rawVal, isPctFormat: false, currency: fmtCurrency };
    }
    const labelScale = detectUnitScaleFromLabel(rowLabel);
    const scale = labelScale ?? sheetScale;
    return { value: rawVal * scale, rawValue: rawVal, isPctFormat: false, currency: fmtCurrency };
  }

  if (typeof rawVal === "string") {
    const t = rawVal.trim();
    // RT133-18: Skip zero-dash / N/A placeholders identically to parseGenericNumCell!
    if (!t || EXCEL_ERR_RE.test(t) || /^(?:—|–|-|n\/a|na|tbd|nr|none)$/i.test(t)) return undefined;
    const isBpsTxt = /\bbps\b/i.test(t);
    const isPctTxt = /%/.test(t);
    const txtCcy = detectCurrencyFromText(t);

    // RT133-18: Support "SOFR + 365 bps" / "S+365" on wasBps
    if (CLO_BPS_KEYS.has(key)) {
      const spMatch = /(?:sofr|libor|euribor|s)\s*\+\s*(\d+(?:\.\d+)?)\s*(%|bps)?/i.exec(t);
      if (spMatch) {
        const n = Number(spMatch[1]);
        if (Number.isFinite(n)) {
          const unit = spMatch[2] ?? "";
          const bpsV = unit === "%" ? n * 100 : n <= 20 && !unit ? n * 100 : n;
          return { value: bpsV, rawValue: n, isPctFormat: unit === "%", isBpsText: unit !== "%", currency: txtCcy ?? fmtCurrency };
        }
      }
    }

    const { text: normT, wordScale } = normalizeSpacedWordSuffix(t);
    const parsed = parseFinancialNumber(normT, { bannerScale: 1n, allowYearLikeNumber: false });
    if (!parsed) return undefined;
    const num = Number(parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(num)) return undefined;
    if (isNonMoneyKey(key)) {
      if (CLO_PCT_KEYS.has(key)) {
        const val = isPctTxt
          ? num
          : isOcIcKey
            ? num > 0 && num <= 5.0
              ? num * 100
              : num
            : num > 0 && num <= 1.0
              ? num * 100
              : num;
        return { value: val, rawValue: num, isPctFormat: isPctTxt, isBpsText: isBpsTxt, currency: txtCcy ?? fmtCurrency };
      }
      if (CLO_BPS_KEYS.has(key)) {
        const val = isBpsTxt ? num : isPctTxt ? num * 100 : num > 0 && num <= 0.25 ? num * 10_000 : num;
        return { value: val, rawValue: num, isPctFormat: isPctTxt, isBpsText: isBpsTxt, currency: txtCcy ?? fmtCurrency };
      }
      return { value: num, rawValue: num, isPctFormat: false, currency: txtCcy ?? fmtCurrency };
    }
    // RT133-01: Derive inline-unit scaling directly from `parsed.scaleMultiplier > 1n || wordScale > 1` so "$400.0M" is NEVER double-scaled!
    const hasInlineUnit = parsed.scaleMultiplier > 1n || wordScale > 1;
    const labelScale = detectUnitScaleFromLabel(rowLabel);
    const scale = hasInlineUnit ? wordScale : (labelScale ?? sheetScale);
    return { value: num * scale, rawValue: num, isPctFormat: false, currency: txtCcy ?? fmtCurrency };
  }
  return undefined;
}

function parseGenericNumCell(
  cell: XlsxCellModel,
  kind: "MONEY" | "PCT" | "OC_IC_PCT" | "BPS",
  sheetScale: number,
  colHeaderScale?: number,
): { value: number; currency?: string } | undefined {
  const numFmt = cell.numFmt ?? "";
  const isPctFmt = /%/.test(numFmt) && !/["'][^"']*%[^"']*["']/.test(numFmt);
  const fmtCcy = detectCurrencyFromNumFmt(numFmt);
  const rawVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;

  if (typeof rawVal === "number" && Number.isFinite(rawVal)) {
    if (kind === "PCT") {
      return { value: isPctFmt ? rawVal * 100 : rawVal > 0 && rawVal <= 1.0 ? rawVal * 100 : rawVal, currency: fmtCcy };
    }
    if (kind === "OC_IC_PCT") {
      return { value: isPctFmt ? rawVal * 100 : rawVal > 0 && rawVal <= 5.0 ? rawVal * 100 : rawVal, currency: fmtCcy };
    }
    if (kind === "BPS") {
      return { value: isPctFmt ? rawVal * 10_000 : rawVal > 0 && rawVal <= 0.25 ? rawVal * 10_000 : rawVal, currency: fmtCcy };
    }
    return { value: rawVal * (colHeaderScale ?? sheetScale), currency: fmtCcy };
  }

  if (typeof rawVal === "string") {
    const t = rawVal.trim();
    if (!t || EXCEL_ERR_RE.test(t) || /^(?:—|–|-|n\/a|na|tbd|nr|none)$/i.test(t)) return undefined;
    const isPctTxt = /%/.test(t);
    const isBpsTxt = /\bbps\b/i.test(t);
    const txtCcy = detectCurrencyFromText(t);
    if (kind === "BPS") {
      const spMatch = /(?:sofr|libor|euribor|s)\s*\+\s*(\d+(?:\.\d+)?)\s*(%|bps)?/i.exec(t);
      if (spMatch) {
        const n = Number(spMatch[1]);
        if (Number.isFinite(n)) {
          const unit = spMatch[2] ?? "";
          return { value: unit === "%" ? n * 100 : n <= 20 && !unit ? n * 100 : n, currency: txtCcy ?? fmtCcy };
        }
      }
    }
    const { text: normT, wordScale } = normalizeSpacedWordSuffix(t);
    const parsed = parseFinancialNumber(normT, { bannerScale: 1n, allowYearLikeNumber: false });
    if (!parsed) return undefined;
    const num = Number(parsed.valueMicro) / 1_000_000;
    if (!Number.isFinite(num)) return undefined;
    if (kind === "PCT") {
      return { value: isPctTxt ? num : num > 0 && num <= 1.0 ? num * 100 : num, currency: txtCcy ?? fmtCcy };
    }
    if (kind === "OC_IC_PCT") {
      return { value: isPctTxt ? num : num > 0 && num <= 5.0 ? num * 100 : num, currency: txtCcy ?? fmtCcy };
    }
    if (kind === "BPS") {
      return { value: isBpsTxt ? num : isPctTxt ? num * 100 : num > 0 && num <= 0.25 ? num * 10_000 : num, currency: txtCcy ?? fmtCcy };
    }
    // RT133-01: Derive inline-unit scaling from `parsed.scaleMultiplier > 1n || wordScale > 1`!
    const hasInlineUnit = parsed.scaleMultiplier > 1n || wordScale > 1;
    const scale = hasInlineUnit ? wordScale : (colHeaderScale ?? sheetScale);
    return { value: num * scale, currency: txtCcy ?? fmtCcy };
  }
  return undefined;
}

// RT133-07: End-anchored CLO tranche recognizer supporting Class X, A-1R, A-1L, A-1A/B, B-1/B-2, A/B, Preferred Shares, Income Notes — and rejecting "AAA Concentration", "BBB Loan Share", "Class Average"!
function isTrancheLabel(label: string): { matched: boolean; isEquity: boolean; isClassBased: boolean } {
  const s = normLabel(label);
  if (!s || s.length > 72) return { matched: false, isEquity: false, isClassBased: false };
  if (/\b(?:total|subtotal|aggregate|sum|weighted\s*average|summary|average|concentration|bucket|share|exposure|limit|collateral\s*pool)\b/.test(s)) {
    return { matched: false, isEquity: false, isClassBased: false };
  }
  if (/^(?:subordinated\s*notes?|sub\s*notes?|clo\s*equity(?:\s*tranche)?|equity\s*tranche|income\s*notes?|residual\s*equity|preferred\s*shares?)(?:\s*\([^)]*\))?$/i.test(s)) {
    return { matched: true, isEquity: true, isClassBased: true };
  }
  if (
    /^(?:class\s*(?:x|[a-f](?:-[12][a-z]?(?:-?[rl])?|-[a-z]|\/[a-f])?)|tranche\s*[a-f](?:-[12])?|senior\s*(?:aaa|class\s*a)(?:\s*notes?)?|class\s*(?:aaa|aa|a|bbb|bb|b))(?:\s*(?:notes?|loans?|floating|fixed|deferrable|amortizing|tranche))?(?:\s*\([^)]*\))?$/i.test(
      s,
    )
  ) {
    return { matched: true, isEquity: false, isClassBased: true };
  }
  // Rating-only label ("AAA", "AA", "Single-A", "BBB", "BB", "Single-B") — matched but marked `isClassBased: false` so ratings distribution tables don't beat real Class tables!
  if (/^(?:aaa|aa|single[\s-]*a|a|bbb|bb|single[\s-]*b)(?:\s*(?:notes?|tranche))?(?:\s*\([^)]*\))?$/i.test(s)) {
    return { matched: true, isEquity: false, isClassBased: false };
  }
  return { matched: false, isEquity: false, isClassBased: false };
}

// RT133-18: Match CLO2026 / EuroCLO sheet names as well as `\bclo\b`!
function sheetLooksLikeClo(sheet: XlsxSheetModel): boolean {
  const sn = sheet.name.toLowerCase();
  if (/(?:\bclo\b|clo\d|euroclo|securit|tranche|oc[\s/_-]*ic|collateral|waterfall|trustee)/.test(sn)) return true;
  let hits = 0;
  for (const c of sheet.cells.values()) {
    const v = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
    if (typeof v === "string") {
      const s = v.toLowerCase();
      if (/\b(?:clo|acpa|adjusted\s*collateral\s*principal|overcollateralization|oc\s*ratio|oc\s*trigger|ic\s*ratio|ic\s*trigger|warf|weighted\s*average\s*spread|subordinated\s*notes|ccc\s*excess\s*haircut|par\s*build|reinvestment\s*oc)\b/.test(s)) {
        hits++;
        if (hits >= 2) return true;
      }
    }
  }
  return false;
}

interface SheetExtractionResult {
  fields: CloFieldMap;
  fieldCount: number;
  anchorCount: number;
  trancheSchedule: CloTrancheRow[];
  evalErrors: Array<{ sheet: string; address: string; code: string }>;
  currencyVotes: Map<string, number>;
  detectedPeriodsPerYear?: number;
  scale: number;
  sheetName: string;
  warnings: string[];
  duplicateTranches: string[];
}

function extractFromXlsxSheet(sheet: XlsxSheetModel): SheetExtractionResult {
  const fields: CloFieldMap = {};
  const evalErrors: Array<{ sheet: string; address: string; code: string }> = [];
  const currencyVotes = new Map<string, number>();
  const sheetWarnings: string[] = [];
  const duplicateTranches: string[] = [];
  let detectedPeriodsPerYear: number | undefined;

  const byRow = new Map<number, XlsxCellModel[]>();
  let maxRow = 0;
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    const arr = byRow.get(cell.row);
    if (arr) arr.push(cell);
    else byRow.set(cell.row, [cell]);
    const rawStr = typeof cell.evaluatedValue === "string" ? cell.evaluatedValue.trim() : typeof cell.cachedValue === "string" ? cell.cachedValue.trim() : "";
    // RT133-18: Also detect plain-text Excel errors from CSV/TSV imports!
    if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR" || (rawStr && EXCEL_ERR_RE.test(rawStr))) {
      const code = rawStr || "#ERROR!";
      evalErrors.push({ sheet: sheet.name, address: cell.address, code });
    }
  }
  for (const arr of byRow.values()) arr.sort((a, b) => a.col - b.col);

  // Detect sheet banner scale, currency & payment frequency from top 8 rows
  let sheetScale = 1;
  for (let r = 1; r <= Math.min(8, maxRow); r++) {
    const rowCells = byRow.get(r);
    if (!rowCells) continue;
    for (const c of rowCells) {
      const v = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
      if (typeof v !== "string") continue;
      if (sheetScale === 1) {
        const sc = Number(detectScaleBanner(v));
        if (sc > 1) sheetScale = sc;
      }
      const ccy = detectCurrencyFromText(v);
      if (ccy) currencyVotes.set(ccy, (currencyVotes.get(ccy) ?? 0) + 1);
      if (!detectedPeriodsPerYear) {
        if (/\b(?:quarterly|quarter(?:ly)?\s+payment|q[1-4]\s*20\d{2})\b/i.test(v)) detectedPeriodsPerYear = 4;
        else if (/\b(?:monthly\s+(?:payment|waterfall|distribution|trustee))\b/i.test(v)) detectedPeriodsPerYear = 12;
        else if (/\b(?:semi[\s-]*annual)\b/i.test(v)) detectedPeriodsPerYear = 2;
        else if (/\b(?:annual(?:ized)?\s+(?:waterfall|interest\s+waterfall|payment|distribution))\b/i.test(v)) detectedPeriodsPerYear = 1;
      }
    }
  }

  // Determine dominant sheet currency up-front for same-sheet mixed-currency tranche/cell isolation (RT133-09)
  let sheetDominantCcy: string | undefined;
  {
    let bestV = 0;
    for (const [c, v] of currencyVotes.entries()) {
      if (v > bestV) {
        bestV = v;
        sheetDominantCcy = c;
      }
    }
  }

  // RT133-07 + RT133-12: Scan ALL candidate tranche/coverage tables, score them so Ratings Distribution tables NEVER hijack Capital Structure tables, allow blank/subtotal separators, and merge standalone OC/IC coverage tables!
  interface TrancheColMap {
    headerRow: number;
    labelCol: number;
    labelHeaderIsRatingOnly: boolean;
    parCol?: number;
    parScale?: number;
    pctCol?: number;
    spreadCol?: number;
    interestCol?: number;
    interestScale?: number;
    ocRatioCol?: number;
    ocTriggerCol?: number;
    icRatioCol?: number;
    icTriggerCol?: number;
  }

  const candidateTables: TrancheColMap[] = [];
  for (let r = 1; r <= maxRow; r++) {
    const rowCells = byRow.get(r);
    if (!rowCells || rowCells.length < 3) continue;
    let labelCol: number | undefined;
    let labelHeaderIsRatingOnly = false;
    let parCol: number | undefined;
    let parScale: number | undefined;
    let pctCol: number | undefined;
    let spreadCol: number | undefined;
    let interestCol: number | undefined;
    let interestScale: number | undefined;
    let ocRatioCol: number | undefined;
    let ocTriggerCol: number | undefined;
    let icRatioCol: number | undefined;
    let icTriggerCol: number | undefined;

    for (const c of rowCells) {
      const v = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
      if (typeof v !== "string") continue;
      const h = normLabel(v);
      if (!h) continue;
      if (/\b(?:tranche|class|note\s*class|liability\s*class)\b/.test(h) && labelCol === undefined) {
        labelCol = c.col;
        labelHeaderIsRatingOnly = false;
      } else if (/\brating\b/.test(h) && labelCol === undefined) {
        labelCol = c.col;
        labelHeaderIsRatingOnly = true;
      } else if (/\b(?:par\s*(?:balance|amount|size)?|principal(?:\s*balance)?|notional|balance)\b/.test(h) && !/%|\bpct\b/.test(h) && parCol === undefined) {
        parCol = c.col;
        parScale = detectUnitScaleFromLabel(v);
      } else if (/(?:%\s*of\s*(?:cap|deal|capital|structure|total)|cap(?:ital)?\s*(?:structure\s*)?%|share\s*\(%\)|weight\s*\(%\)|%\s*cap)/i.test(h) && pctCol === undefined) {
        pctCol = c.col;
      } else if (/\b(?:spread|coupon\s*spread|margin)\b/.test(h) && spreadCol === undefined) {
        spreadCol = c.col;
      } else if (/\b(?:interest\s*(?:due|paid|expense|amount)?|quarterly\s*interest|annual\s*interest|coupon\s*interest)\b/.test(h) && !/\b(?:coverage|ic|ratio|trigger|diversion)\b/.test(h) && interestCol === undefined) {
        interestCol = c.col;
        interestScale = detectUnitScaleFromLabel(v);
        if (!detectedPeriodsPerYear && /\bquarterly\b/.test(h)) detectedPeriodsPerYear = 4;
        if (!detectedPeriodsPerYear && /\bmonthly\b/.test(h)) detectedPeriodsPerYear = 12;
        if (!detectedPeriodsPerYear && /\bannual\s+interest\b/.test(h)) detectedPeriodsPerYear = 1;
      } else if (/\boc\s*(?:trigger|covenant|min(?:imum)?|threshold|test\s*level)\b/.test(h) && ocTriggerCol === undefined) {
        ocTriggerCol = c.col;
      } else if (/\boc\s*(?:ratio|test|actual)\b|\bovercollateralization\b/.test(h) && !/\btrigger\b/.test(h) && ocRatioCol === undefined) {
        ocRatioCol = c.col;
      } else if (/\bic\s*(?:trigger|covenant|min(?:imum)?|threshold|test\s*level)\b/.test(h) && icTriggerCol === undefined) {
        icTriggerCol = c.col;
      } else if (/\bic\s*(?:ratio|test|actual)\b|\binterest\s*coverage\b/.test(h) && !/\btrigger\b/.test(h) && icRatioCol === undefined) {
        icRatioCol = c.col;
      }
    }

    const colHits = [parCol, pctCol, spreadCol, interestCol, ocRatioCol, ocTriggerCol, icRatioCol, icTriggerCol].filter((x) => x !== undefined).length;
    const hasOcIcCols = ocRatioCol !== undefined || ocTriggerCol !== undefined || icRatioCol !== undefined || icTriggerCol !== undefined;
    if ((parCol !== undefined && colHits >= 2) || (hasOcIcCols && colHits >= 2)) {
      candidateTables.push({
        headerRow: r,
        labelCol: labelCol ?? rowCells[0]!.col,
        labelHeaderIsRatingOnly,
        parCol,
        parScale,
        pctCol,
        spreadCol,
        interestCol,
        interestScale,
        ocRatioCol,
        ocTriggerCol,
        icRatioCol,
        icTriggerCol,
      });
    }
  }

  interface ParsedCandidateTable {
    tbl: TrancheColMap;
    rows: CloTrancheRow[];
    usedRowNums: Set<number>;
    score: number;
    hasPar: boolean;
    hasOcIc: boolean;
    classBasedCount: number;
    dups: string[];
  }

  const parseCandidateTable = (tbl: TrancheColMap): ParsedCandidateTable => {
    const rows: CloTrancheRow[] = [];
    const usedRowNums = new Set<number>([tbl.headerRow]);
    const seenKeys = new Set<string>();
    const dups: string[] = [];
    let classBasedCount = 0;
    let consecutiveNonTranche = 0;

    for (let r = tbl.headerRow + 1; r <= maxRow; r++) {
      const rowCells = byRow.get(r);
      if (!rowCells || rowCells.length === 0) {
        if (rows.length > 0) {
          consecutiveNonTranche++;
          if (consecutiveNonTranche > 2) break;
        }
        continue;
      }
      const byCol = new Map<number, XlsxCellModel>();
      for (const c of rowCells) byCol.set(c.col, c);
      let labelCell = byCol.get(tbl.labelCol);
      let labelText =
        labelCell && typeof (labelCell.evaluatedValue ?? labelCell.cachedValue) === "string"
          ? String(labelCell.evaluatedValue ?? labelCell.cachedValue).trim()
          : "";
      const firstDataCol = Math.min(
        ...[tbl.parCol, tbl.pctCol, tbl.spreadCol, tbl.interestCol, tbl.ocRatioCol, tbl.icRatioCol].filter(
          (x): x is number => x !== undefined,
        ),
      );
      if (isIndexMarkerCell(labelText)) {
        const alt = rowCells.find(
          (c) => c.col > tbl.labelCol && c.col < firstDataCol && typeof (c.evaluatedValue ?? c.cachedValue) === "string",
        );
        if (alt) {
          labelCell = alt;
          labelText = String(alt.evaluatedValue ?? alt.cachedValue).trim();
        }
      }
      if (!labelText) {
        if (rows.length > 0) {
          consecutiveNonTranche++;
          if (consecutiveNonTranche > 2) break;
        }
        continue;
      }
      // RT133-12: Skip intermediate "Subtotal - Rated Notes" rows without terminating before Subordinated Notes!
      if (/\bsubtotal\b/i.test(labelText)) {
        continue;
      }
      if (/\b(?:total|summary|weighted\s*average)\b/i.test(labelText)) {
        break;
      }
      const match = isTrancheLabel(labelText);
      if (!match.matched) {
        if (rows.length > 0) {
          consecutiveNonTranche++;
          if (consecutiveNonTranche > 2) break;
        }
        continue;
      }
      consecutiveNonTranche = 0;
      if (match.isClassBased) classBasedCount++;

      const rowObj: CloTrancheRow = {
        trancheLabel: labelText,
        row: r,
        isEquity: match.isEquity,
        refs: {},
      };
      const mkRef = (c: XlsxCellModel): CloCellRef => ({ sheet: sheet.name, address: c.address, label: labelText, sourceKind: "xlsx" });

      // RT133-09: Isolate same-sheet mixed-currency tranche cells!
      const acceptMoneyCell = (c: XlsxCellModel, p: { value: number; currency?: string }): boolean => {
        if (p.currency) {
          if (!sheetDominantCcy) sheetDominantCcy = p.currency;
          else if (p.currency !== sheetDominantCcy) {
            sheetWarnings.push(`Ignored mixed-currency tranche cell ${sheet.name}!${c.address} (${p.currency} vs ${sheetDominantCcy}).`);
            return false;
          }
          currencyVotes.set(p.currency, (currencyVotes.get(p.currency) ?? 0) + 1);
        }
        return true;
      };

      if (tbl.parCol !== undefined) {
        const c = byCol.get(tbl.parCol);
        if (c) {
          const p = parseGenericNumCell(c, "MONEY", sheetScale, tbl.parScale);
          if (p && acceptMoneyCell(c, p)) {
            rowObj.parBalance = p.value;
            rowObj.refs!.parBalance = mkRef(c);
          }
        }
      }
      if (tbl.pctCol !== undefined) {
        const c = byCol.get(tbl.pctCol);
        if (c) {
          const p = parseGenericNumCell(c, "PCT", sheetScale);
          if (p) {
            rowObj.pctOfCapStruct = p.value;
            rowObj.refs!.pctOfCapStruct = mkRef(c);
          }
        }
      }
      if (tbl.spreadCol !== undefined) {
        const c = byCol.get(tbl.spreadCol);
        if (c) {
          const p = parseGenericNumCell(c, "BPS", sheetScale);
          if (p) {
            rowObj.spreadBps = p.value;
            rowObj.refs!.spreadBps = mkRef(c);
          }
        }
      }
      if (tbl.interestCol !== undefined) {
        const c = byCol.get(tbl.interestCol);
        if (c) {
          const p = parseGenericNumCell(c, "MONEY", sheetScale, tbl.interestScale);
          if (p && acceptMoneyCell(c, p)) {
            rowObj.interestDue = p.value;
            rowObj.refs!.interestDue = mkRef(c);
          }
        }
      }
      if (tbl.ocRatioCol !== undefined) {
        const c = byCol.get(tbl.ocRatioCol);
        if (c) {
          const p = parseGenericNumCell(c, "OC_IC_PCT", sheetScale);
          if (p) {
            rowObj.ocRatioPct = p.value;
            rowObj.refs!.ocRatioPct = mkRef(c);
          }
        }
      }
      if (tbl.ocTriggerCol !== undefined) {
        const c = byCol.get(tbl.ocTriggerCol);
        if (c) {
          const p = parseGenericNumCell(c, "OC_IC_PCT", sheetScale);
          if (p) {
            rowObj.ocTriggerPct = p.value;
            rowObj.refs!.ocTriggerPct = mkRef(c);
          }
        }
      }
      if (tbl.icRatioCol !== undefined) {
        const c = byCol.get(tbl.icRatioCol);
        if (c) {
          const p = parseGenericNumCell(c, "OC_IC_PCT", sheetScale);
          if (p) {
            rowObj.icRatioPct = p.value;
            rowObj.refs!.icRatioPct = mkRef(c);
          }
        }
      }
      if (tbl.icTriggerCol !== undefined) {
        const c = byCol.get(tbl.icTriggerCol);
        if (c) {
          const p = parseGenericNumCell(c, "OC_IC_PCT", sheetScale);
          if (p) {
            rowObj.icTriggerPct = p.value;
            rowObj.refs!.icTriggerPct = mkRef(c);
          }
        }
      }

      if (rowObj.parBalance !== undefined || rowObj.ocRatioPct !== undefined || rowObj.icRatioPct !== undefined || rowObj.ocTriggerPct !== undefined || rowObj.icTriggerPct !== undefined) {
        const tk = normTrancheKey(labelText);
        if (seenKeys.has(tk)) dups.push(labelText);
        seenKeys.add(tk);
        rows.push(rowObj);
        usedRowNums.add(r);
      }
    }

    const hasPar = tbl.parCol !== undefined && rows.some((r) => r.parBalance !== undefined);
    const hasOcIc = rows.some((r) => r.ocRatioPct !== undefined || r.icRatioPct !== undefined || r.ocTriggerPct !== undefined || r.icTriggerPct !== undefined);
    const hasEquity = rows.some((r) => r.isEquity);
    let score = rows.length * 2 + classBasedCount * 10 + (hasEquity ? 15 : 0) + (hasOcIc ? 12 : 0) + (hasPar ? 8 : 0);
    // Heavily penalize rating-only tables with no class-based rows, no equity, and no OC/IC columns (e.g., Collateral Ratings Distribution table!)
    if (tbl.labelHeaderIsRatingOnly && classBasedCount === 0 && !hasEquity && !hasOcIc) {
      score = -100;
    }
    return { tbl, rows, usedRowNums, score, hasPar, hasOcIc, classBasedCount, dups };
  };

  const parsedCandidates = candidateTables.map(parseCandidateTable).filter((c) => c.rows.length > 0 && c.score > 0);
  parsedCandidates.sort((a, b) => b.score - a.score);

  let trancheSchedule: CloTrancheRow[] = [];
  const trancheRowNumbers = new Set<number>();

  if (parsedCandidates.length > 0) {
    const primary = parsedCandidates[0]!;
    trancheSchedule = primary.rows;
    for (const rn of primary.usedRowNums) trancheRowNumbers.add(rn);
    duplicateTranches.push(...primary.dups);

    // RT133-12: If a second table provides complementary OC/IC coverage columns (or Par columns), merge by normalized tranche label!
    for (let i = 1; i < parsedCandidates.length; i++) {
      const secondary = parsedCandidates[i]!;
      const complementsOcIc = !primary.hasOcIc && secondary.hasOcIc;
      const complementsPar = !primary.hasPar && secondary.hasPar;
      if (!complementsOcIc && !complementsPar) continue;
      const byKey = new Map<string, CloTrancheRow>();
      for (const r of trancheSchedule) byKey.set(normTrancheKey(r.trancheLabel), r);
      let mergedAny = false;
      for (const sr of secondary.rows) {
        const target = byKey.get(normTrancheKey(sr.trancheLabel));
        if (!target) continue;
        if (target.parBalance === undefined && sr.parBalance !== undefined) {
          target.parBalance = sr.parBalance;
          if (sr.refs?.parBalance) target.refs = { ...target.refs, parBalance: sr.refs.parBalance };
          mergedAny = true;
        }
        if (target.ocRatioPct === undefined && sr.ocRatioPct !== undefined) {
          target.ocRatioPct = sr.ocRatioPct;
          if (sr.refs?.ocRatioPct) target.refs = { ...target.refs, ocRatioPct: sr.refs.ocRatioPct };
          mergedAny = true;
        }
        if (target.ocTriggerPct === undefined && sr.ocTriggerPct !== undefined) {
          target.ocTriggerPct = sr.ocTriggerPct;
          if (sr.refs?.ocTriggerPct) target.refs = { ...target.refs, ocTriggerPct: sr.refs.ocTriggerPct };
          mergedAny = true;
        }
        if (target.icRatioPct === undefined && sr.icRatioPct !== undefined) {
          target.icRatioPct = sr.icRatioPct;
          if (sr.refs?.icRatioPct) target.refs = { ...target.refs, icRatioPct: sr.refs.icRatioPct };
          mergedAny = true;
        }
        if (target.icTriggerPct === undefined && sr.icTriggerPct !== undefined) {
          target.icTriggerPct = sr.icTriggerPct;
          if (sr.refs?.icTriggerPct) target.refs = { ...target.refs, icTriggerPct: sr.refs.icTriggerPct };
          mergedAny = true;
        }
      }
      if (mergedAny) {
        for (const rn of secondary.usedRowNums) trancheRowNumbers.add(rn);
      }
    }
  }

  // Second pass: extract single-value CLO key-value lines (skipping tranche table rows)
  for (let r = 1; r <= maxRow; r++) {
    if (trancheRowNumbers.has(r)) continue;
    const rowCells = byRow.get(r);
    if (!rowCells || rowCells.length < 2) continue;

    let labelCell: XlsxCellModel | undefined;
    let labelText = "";
    for (const c of rowCells) {
      const v = c.evaluatedValue !== undefined ? c.evaluatedValue : c.cachedValue;
      if (typeof v !== "string") continue;
      const t = v.trim();
      if (!t || isIndexMarkerCell(t)) continue;
      labelCell = c;
      labelText = t;
      break;
    }
    if (!labelCell || !labelText) continue;

    if (!detectedPeriodsPerYear) {
      if (/\bquarterly\b/i.test(labelText)) detectedPeriodsPerYear = 4;
      else if (/\bmonthly\s+(?:payment|waterfall|distribution|interest)\b/i.test(labelText)) detectedPeriodsPerYear = 12;
      else if (/\bsemi[\s-]*annual\b/i.test(labelText)) detectedPeriodsPerYear = 2;
    }

    const key = classifyCloLabel(labelText);
    if (!key) continue;

    for (const vc of rowCells) {
      if (vc.col <= labelCell.col) continue;
      const parsed = parseCloCellValue(vc, key, sheetScale, labelText);
      if (!parsed) continue;
      if (!fields[key]) {
        fields[key] = {
          value: parsed.value,
          rawValue: parsed.rawValue,
          isPctFormat: parsed.isPctFormat,
          isBpsText: parsed.isBpsText,
          ref: { sheet: sheet.name, address: vc.address, label: labelText, sourceKind: "xlsx" },
          label: labelText,
          col: vc.col,
          row: r,
          scale: sheetScale,
          currency: parsed.currency,
        };
        if (parsed.currency && !isNonMoneyKey(key)) {
          currencyVotes.set(parsed.currency, (currencyVotes.get(parsed.currency) ?? 0) + 2);
        }
      }
      break;
    }
  }

  const fieldKeys = Object.keys(fields) as Array<keyof CloFieldMap>;
  const anchorCount = fieldKeys.filter((k) => CLO_ANCHOR_KEYS.has(k)).length + (trancheSchedule.length >= 2 ? 3 : 0);

  return {
    fields,
    fieldCount: fieldKeys.length,
    anchorCount,
    trancheSchedule,
    evalErrors,
    currencyVotes,
    detectedPeriodsPerYear,
    scale: sheetScale,
    sheetName: sheet.name,
    warnings: sheetWarnings,
    duplicateTranches,
  };
}

interface PdfExtractionSummary {
  fields: CloFieldMap;
  fieldCount: number;
  anchorCount: number;
  trancheSchedule: CloTrancheRow[];
  currencyVotes: Map<string, number>;
  detectedPeriodsPerYear?: number;
  warnings: string[];
  duplicateTranches: string[];
}

function extractFromPdf(pdfDoc: PdfExtractionResult, overrideCurrency?: string): PdfExtractionSummary {
  const fields: CloFieldMap = {};
  const trancheSchedule: CloTrancheRow[] = [];
  const currencyVotes = new Map<string, number>();
  const warnings: string[] = [];
  const duplicateTranches: string[] = [];
  const seenTrancheKeys = new Set<string>();
  let detectedPeriodsPerYear: number | undefined;
  // RT133-09: Honor explicit options.currency override for PDF isolation parity with XLSX!
  let primaryCcy: string | undefined = overrideCurrency?.toUpperCase();

  for (const tbl of pdfDoc.tables) {
    const tblScale = Number(tbl.bannerScale ?? 1n);
    const tblBannerText = [tbl.title ?? "", tbl.bannerText ?? "", ...(tbl.headers ?? [])].join(" ");
    const tblCcy = detectCurrencyFromText(tblBannerText);
    if (tblCcy) {
      if (!primaryCcy) primaryCcy = tblCcy;
      else if (tblCcy !== primaryCcy) {
        warnings.push(`Skipped secondary PDF table on Page ${tbl.page} denominated in ${tblCcy} (primary currency ${primaryCcy}).`);
        continue;
      }
      currencyVotes.set(tblCcy, (currencyVotes.get(tblCcy) ?? 0) + 1);
    }
    // RT133-17: Match "annual" ONLY with payment/waterfall/distribution nouns (not "Annual Compliance Summary"!), and support monthly -> 12!
    if (!detectedPeriodsPerYear) {
      if (/\bquarterly\b/i.test(tblBannerText)) detectedPeriodsPerYear = 4;
      else if (/\bmonthly\s+(?:payment|waterfall|distribution|trustee)\b/i.test(tblBannerText)) detectedPeriodsPerYear = 12;
      else if (/\bsemi[\s-]*annual\b/i.test(tblBannerText)) detectedPeriodsPerYear = 2;
      else if (/\bannual\s+(?:waterfall|interest\s+waterfall|payment|distribution)\b/i.test(tblBannerText)) detectedPeriodsPerYear = 1;
    }

    const hdrs = (tbl.headers ?? []).map((h) => normLabel(h));
    let parIdx = -1;
    let pctIdx = -1;
    let spreadIdx = -1;
    let intIdx = -1;
    let ocRatioIdx = -1;
    let ocTrigIdx = -1;
    let icRatioIdx = -1;
    let icTrigIdx = -1;
    for (let i = 0; i < hdrs.length; i++) {
      const h = hdrs[i]!;
      if (/\b(?:par(?:\s*balance)?|principal|balance|notional)\b/.test(h) && !/%/.test(h) && parIdx < 0) parIdx = i;
      else if (/(?:%\s*of\s*(?:cap|deal|capital|structure)|cap(?:ital)?\s*(?:structure\s*)?%|share\s*\(%\))/i.test(h) && pctIdx < 0) pctIdx = i;
      else if (/\b(?:spread|coupon\s*spread)\b/.test(h) && spreadIdx < 0) spreadIdx = i;
      else if (/\b(?:interest\s*(?:due|paid|amount)?|quarterly\s*interest|annual\s*interest)\b/.test(h) && !/\b(?:coverage|ic|ratio|trigger)\b/.test(h) && intIdx < 0) intIdx = i;
      else if (/\boc\s*(?:trigger|covenant|min(?:imum)?|threshold)\b/.test(h) && ocTrigIdx < 0) ocTrigIdx = i;
      else if (/\boc\s*(?:ratio|test|actual)\b|\bovercollateralization\b/.test(h) && !/\btrigger\b/.test(h) && ocRatioIdx < 0) ocRatioIdx = i;
      else if (/\bic\s*(?:trigger|covenant|min(?:imum)?|threshold)\b/.test(h) && icTrigIdx < 0) icTrigIdx = i;
      else if (/\bic\s*(?:ratio|test|actual)\b|\binterest\s*coverage\b/.test(h) && !/\btrigger\b/.test(h) && icRatioIdx < 0) icRatioIdx = i;
    }

    const hasOcIcHdrs = ocRatioIdx >= 0 || ocTrigIdx >= 0 || icRatioIdx >= 0 || icTrigIdx >= 0;
    const isPdfTrancheTable =
      (parIdx >= 0 && [pctIdx, spreadIdx, intIdx, ocRatioIdx, ocTrigIdx, icRatioIdx, icTrigIdx].filter((x) => x >= 0).length >= 1) ||
      (hasOcIcHdrs && [ocRatioIdx, ocTrigIdx, icRatioIdx, icTrigIdx].filter((x) => x >= 0).length >= 2);

    const parsePdfNumeric = (rawText: string, kind: "MONEY" | "PCT" | "OC_IC_PCT" | "BPS", appliedScale?: bigint): number | undefined => {
      const t = rawText.trim();
      if (!t || /^(?:—|–|-|n\/a|na|nr|none)$/i.test(t)) return undefined;
      if (kind === "BPS") {
        const spMatch = /(?:sofr|libor|euribor|s)\s*\+\s*(\d+(?:\.\d+)?)\s*(%|bps)?/i.exec(t);
        if (spMatch) {
          const n = Number(spMatch[1]);
          if (Number.isFinite(n)) {
            const unit = spMatch[2] ?? "";
            return unit === "%" ? n * 100 : n <= 20 && !unit ? n * 100 : n;
          }
        }
      }
      const isPctTxt = /%/.test(t);
      const isBpsTxt = /\bbps\b/i.test(t);
      const { text: normT, wordScale } = normalizeSpacedWordSuffix(t);
      const parsed = parseFinancialNumber(normT, { bannerScale: 1n, allowYearLikeNumber: false });
      if (!parsed) return undefined;
      const num = Number(parsed.valueMicro) / 1_000_000;
      if (!Number.isFinite(num)) return undefined;
      if (kind === "PCT") return isPctTxt ? num : num > 0 && num <= 1.0 ? num * 100 : num;
      if (kind === "OC_IC_PCT") return isPctTxt ? num : num > 0 && num <= 5.0 ? num * 100 : num;
      if (kind === "BPS") return isBpsTxt ? num : isPctTxt ? num * 100 : num > 0 && num <= 0.25 ? num * 10_000 : num;
      // RT133-01: Never double-scale when `parsed.scaleMultiplier > 1n` or `wordScale > 1`!
      const hasInline = parsed.scaleMultiplier > 1n || wordScale > 1;
      const sc = hasInline ? wordScale : Number(appliedScale ?? BigInt(tblScale));
      return num * sc;
    };

    for (let rIdx = 0; rIdx < tbl.rows.length; rIdx++) {
      const row = tbl.rows[rIdx]!;
      const label = row.label.trim();
      if (!label || isIndexMarkerCell(label)) continue;

      if (isPdfTrancheTable) {
        const tm = isTrancheLabel(label);
        if (tm.matched && (tm.isClassBased || hasOcIcHdrs)) {
          const mkRef = (colName: string): CloCellRef => ({
            sheet: `PDF p.${tbl.page} (${colName})`,
            address: `R${rIdx + 1}`,
            label,
            sourceKind: "pdf",
          });
          // RT133-08: Strict column-anchor lookup ONLY (never dense-index fallback into wrong column!)
          const getCellByHdr = (idx: number) => (idx >= 0 ? row.cells.find((c) => c.colIndex === idx) : undefined);

          // RT133-09: Enforce currency on PDF tranche monetary cells!
          const checkTrancheCellCcy = (rawText: string): boolean => {
            const ccy = detectCurrencyFromText(rawText);
            if (!ccy) return true;
            if (!primaryCcy) {
              primaryCcy = ccy;
              currencyVotes.set(ccy, (currencyVotes.get(ccy) ?? 0) + 1);
              return true;
            }
            if (ccy !== primaryCcy) {
              warnings.push(`Ignored mixed-currency PDF tranche cell for "${label}" (${ccy} vs primary ${primaryCcy}).`);
              return false;
            }
            currencyVotes.set(ccy, (currencyVotes.get(ccy) ?? 0) + 1);
            return true;
          };

          const tr: CloTrancheRow = { trancheLabel: label, row: rIdx + 1, isEquity: tm.isEquity, refs: {} };
          const cPar = getCellByHdr(parIdx);
          if (cPar && checkTrancheCellCcy(cPar.rawText)) {
            const v = parsePdfNumeric(cPar.rawText, "MONEY", cPar.appliedScale);
            if (v !== undefined) {
              tr.parBalance = v;
              tr.refs!.parBalance = mkRef("Par");
            }
          }
          const cPct = getCellByHdr(pctIdx);
          if (cPct) {
            const v = parsePdfNumeric(cPct.rawText, "PCT");
            if (v !== undefined) {
              tr.pctOfCapStruct = v;
              tr.refs!.pctOfCapStruct = mkRef("% Cap");
            }
          }
          const cSp = getCellByHdr(spreadIdx);
          if (cSp) {
            const v = parsePdfNumeric(cSp.rawText, "BPS");
            if (v !== undefined) {
              tr.spreadBps = v;
              tr.refs!.spreadBps = mkRef("Spread");
            }
          }
          const cInt = getCellByHdr(intIdx);
          if (cInt && checkTrancheCellCcy(cInt.rawText)) {
            const v = parsePdfNumeric(cInt.rawText, "MONEY", cInt.appliedScale);
            if (v !== undefined) {
              tr.interestDue = v;
              tr.refs!.interestDue = mkRef("Interest");
            }
          }
          const cOcR = getCellByHdr(ocRatioIdx);
          if (cOcR) {
            const v = parsePdfNumeric(cOcR.rawText, "OC_IC_PCT");
            if (v !== undefined) {
              tr.ocRatioPct = v;
              tr.refs!.ocRatioPct = mkRef("OC Ratio");
            }
          }
          const cOcT = getCellByHdr(ocTrigIdx);
          if (cOcT) {
            const v = parsePdfNumeric(cOcT.rawText, "OC_IC_PCT");
            if (v !== undefined) {
              tr.ocTriggerPct = v;
              tr.refs!.ocTriggerPct = mkRef("OC Trigger");
            }
          }
          const cIcR = getCellByHdr(icRatioIdx);
          if (cIcR) {
            const v = parsePdfNumeric(cIcR.rawText, "OC_IC_PCT");
            if (v !== undefined) {
              tr.icRatioPct = v;
              tr.refs!.icRatioPct = mkRef("IC Ratio");
            }
          }
          const cIcT = getCellByHdr(icTrigIdx);
          if (cIcT) {
            const v = parsePdfNumeric(cIcT.rawText, "OC_IC_PCT");
            if (v !== undefined) {
              tr.icTriggerPct = v;
              tr.refs!.icTriggerPct = mkRef("IC Trigger");
            }
          }
          if (tr.parBalance !== undefined || tr.ocRatioPct !== undefined || tr.icRatioPct !== undefined || tr.ocTriggerPct !== undefined || tr.icTriggerPct !== undefined) {
            const tk = normTrancheKey(label);
            // If this is a complementary OC/IC table for an existing tranche, merge instead of duplicating!
            const existing = trancheSchedule.find((x) => normTrancheKey(x.trancheLabel) === tk);
            if (existing && existing.ocRatioPct === undefined && (tr.ocRatioPct !== undefined || tr.icRatioPct !== undefined)) {
              existing.ocRatioPct = existing.ocRatioPct ?? tr.ocRatioPct;
              existing.ocTriggerPct = existing.ocTriggerPct ?? tr.ocTriggerPct;
              existing.icRatioPct = existing.icRatioPct ?? tr.icRatioPct;
              existing.icTriggerPct = existing.icTriggerPct ?? tr.icTriggerPct;
              existing.refs = { ...tr.refs, ...existing.refs };
            } else {
              if (seenTrancheKeys.has(tk)) duplicateTranches.push(label);
              seenTrancheKeys.add(tk);
              trancheSchedule.push(tr);
            }
          }
          continue;
        }
      }

      const key = classifyCloLabel(label);
      if (!key || fields[key]) continue;
      for (const c of row.cells) {
        const rawText = c.rawText.trim();
        if (!rawText) continue;
        const cellCcy = detectCurrencyFromText(rawText);
        if (cellCcy && !isNonMoneyKey(key)) {
          if (!primaryCcy) primaryCcy = cellCcy;
          else if (cellCcy !== primaryCcy) {
            warnings.push(`Ignored PDF value for "${label}" in ${cellCcy} (primary currency ${primaryCcy}).`);
            break;
          }
          currencyVotes.set(cellCcy, (currencyVotes.get(cellCcy) ?? 0) + 2);
        }
        const kind = CLO_PCT_KEYS.has(key) ? (CLO_OC_IC_PCT_KEYS.has(key) ? "OC_IC_PCT" : "PCT") : CLO_BPS_KEYS.has(key) ? "BPS" : isNonMoneyKey(key) ? "BPS" : "MONEY";
        let val: number | undefined;
        if (CLO_SCORE_KEYS.has(key) || CLO_YEARS_KEYS.has(key)) {
          const p = parseFinancialNumber(rawText, { bannerScale: 1n, allowYearLikeNumber: false });
          if (p) val = Number(p.valueMicro) / 1_000_000;
        } else {
          const labelScale = detectUnitScaleFromLabel(label);
          const appliedSc = labelScale ? BigInt(labelScale) : c.appliedScale;
          val = parsePdfNumeric(rawText, kind, appliedSc);
        }
        if (val !== undefined && Number.isFinite(val)) {
          fields[key] = {
            value: val,
            rawValue: val,
            isPctFormat: /%/.test(rawText),
            isBpsText: /\bbps\b/i.test(rawText),
            ref: { sheet: `PDF p.${tbl.page}`, address: `R${rIdx + 1}`, label, sourceKind: "pdf" },
            label,
            col: 1,
            row: rIdx + 1,
            scale: tblScale,
            currency: cellCcy ?? tblCcy,
          };
          break;
        }
      }
    }
  }

  const fieldKeys = Object.keys(fields) as Array<keyof CloFieldMap>;
  const anchorCount = fieldKeys.filter((k) => CLO_ANCHOR_KEYS.has(k)).length + (trancheSchedule.length >= 2 ? 3 : 0);

  return {
    fields,
    fieldCount: fieldKeys.length,
    anchorCount,
    trancheSchedule,
    currencyVotes,
    detectedPeriodsPerYear,
    warnings,
    duplicateTranches,
  };
}

export function formatCloMoney(amount: number, currency = "USD"): string {
  if (!Number.isFinite(amount)) return "—";
  const sign = amount < 0 ? "-" : "";
  const abs = Math.abs(amount);
  const sym =
    currency === "EUR"
      ? "€"
      : currency === "GBP"
        ? "£"
        : currency === "JPY"
          ? "¥"
          : currency === "INR"
            ? "₹"
            : currency === "KRW"
              ? "₩"
              : currency === "CHF"
                ? "CHF "
                : currency === "USD"
                  ? "$"
                  : `${currency} `;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(2)}K`;
  const zeroDec = /^(?:JPY|KRW|VND|CLP|IDR|HUF|ISK|TWD)$/i.test(currency);
  return `${sign}${sym}${abs.toFixed(zeroDec ? 0 : 2)}`;
}

function clampGrade(score: number): "A+" | "A" | "B" | "C" | "D" | "F" {
  if (score >= 95) return "A+";
  if (score >= 88) return "A";
  if (score >= 78) return "B";
  if (score >= 65) return "C";
  if (score >= 50) return "D";
  return "F";
}

export function runCloSecuritizationAudit(
  input: CloAuditInput,
  options?: CloAuditOptions,
): CloAuditReport {
  const maxCccPct = options?.maxCccPct ?? 7.5;
  const minWasBps = options?.minWasBps ?? 325;
  const maxWarf = options?.maxWarf ?? 2900;
  const maxWalYears = options?.maxWalYears ?? 8.0;
  const evaluatedAtIso = new Date().toISOString();
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "CLO Model";

  const warnings: string[] = [];
  const checks: CloAuditCheck[] = [];
  const mergedFields: CloFieldMap = {};
  let trancheSchedule: CloTrancheRow[] = [];
  const allEvalErrors: Array<{ sheet: string; address: string; code: string }> = [];
  const duplicateTranches: string[] = [];
  const currencyVotes = new Map<string, number>();
  let detectedPeriodsPerYear: number | undefined = options?.periodsPerYear;
  let primarySheetName = "CLO";
  let totalAnchorCount = 0;

  if (input.xlsxModel && input.xlsxModel.sheets.length > 0) {
    const sheetResults: SheetExtractionResult[] = [];
    for (const sh of input.xlsxModel.sheets) {
      if (!sheetLooksLikeClo(sh)) continue;
      const res = extractFromXlsxSheet(sh);
      if (res.fieldCount > 0 || res.trancheSchedule.length > 0 || res.evalErrors.length > 0) {
        sheetResults.push(res);
      }
    }
    sheetResults.sort((a, b) => b.anchorCount + b.fieldCount + b.trancheSchedule.length * 3 - (a.anchorCount + a.fieldCount + a.trancheSchedule.length * 3));

    // RT133-09: Lock primary sheet's currency (or "__UNLABELED__") so a secondary EUR sheet NEVER contaminates an unlabeled primary sheet!
    let primarySheetCcy: string | undefined = options?.currency?.toUpperCase();
    let acceptedAnySheet = false;
    for (const sr of sheetResults) {
      let topCcy: string | undefined;
      let topVotes = 0;
      for (const [c, v] of sr.currencyVotes.entries()) {
        if (v > topVotes) {
          topVotes = v;
          topCcy = c;
        }
      }
      if (!acceptedAnySheet) {
        if (primarySheetCcy && topCcy && topCcy !== primarySheetCcy) {
          warnings.push(`Isolated sheet "${sr.sheetName}" denominated in ${topCcy} (requested currency ${primarySheetCcy}).`);
          continue;
        }
        if (!primarySheetCcy) primarySheetCcy = topCcy ?? "__UNLABELED__";
        acceptedAnySheet = true;
      } else {
        if (primarySheetCcy === "__UNLABELED__" && topCcy) {
          warnings.push(`Isolated secondary sheet "${sr.sheetName}" denominated in ${topCcy} from unlabeled primary sheet "${primarySheetName}".`);
          continue;
        }
        if (primarySheetCcy && primarySheetCcy !== "__UNLABELED__" && topCcy && topCcy !== primarySheetCcy) {
          warnings.push(`Isolated secondary sheet "${sr.sheetName}" denominated in ${topCcy} (primary currency ${primarySheetCcy}).`);
          continue;
        }
      }
      if (primarySheetName === "CLO") primarySheetName = sr.sheetName;
      for (const [c, v] of sr.currencyVotes.entries()) currencyVotes.set(c, (currencyVotes.get(c) ?? 0) + v);
      allEvalErrors.push(...sr.evalErrors);
      warnings.push(...sr.warnings);
      duplicateTranches.push(...sr.duplicateTranches);
      if (!detectedPeriodsPerYear && sr.detectedPeriodsPerYear) detectedPeriodsPerYear = sr.detectedPeriodsPerYear;
      totalAnchorCount += sr.anchorCount;

      if (trancheSchedule.length === 0 && sr.trancheSchedule.length > 0) {
        trancheSchedule = sr.trancheSchedule;
      }
      for (const k of Object.keys(sr.fields) as Array<keyof CloFieldMap>) {
        const item = sr.fields[k];
        if (!item) continue;
        if (primarySheetCcy && primarySheetCcy !== "__UNLABELED__" && item.currency && !isNonMoneyKey(k) && item.currency !== primarySheetCcy) {
          warnings.push(`Ignored mixed-currency cell ${item.ref.sheet}!${item.ref.address} (${item.currency} vs primary ${primarySheetCcy}).`);
          continue;
        }
        if (!mergedFields[k]) mergedFields[k] = item;
      }
    }
  }

  // RT133-21: Automatic PDF fallback if xlsxModel was absent OR yielded no CLO data!
  if (totalAnchorCount < 2 && trancheSchedule.length < 2 && allEvalErrors.length === 0 && input.pdfDoc && input.pdfDoc.tables.length > 0) {
    const pdfRes = extractFromPdf(input.pdfDoc, options?.currency);
    warnings.push(...pdfRes.warnings);
    duplicateTranches.push(...pdfRes.duplicateTranches);
    for (const k of Object.keys(pdfRes.fields) as Array<keyof CloFieldMap>) {
      mergedFields[k] = pdfRes.fields[k];
    }
    trancheSchedule = pdfRes.trancheSchedule;
    totalAnchorCount = pdfRes.anchorCount;
    for (const [c, v] of pdfRes.currencyVotes.entries()) currencyVotes.set(c, (currencyVotes.get(c) ?? 0) + v);
    if (!detectedPeriodsPerYear && pdfRes.detectedPeriodsPerYear) detectedPeriodsPerYear = pdfRes.detectedPeriodsPerYear;
    primarySheetName = "PDF";
  }

  let currency = options?.currency?.toUpperCase() || "USD";
  if (!options?.currency) {
    let bestVotes = 0;
    for (const [c, v] of currencyVotes.entries()) {
      if (v > bestVotes) {
        bestVotes = v;
        currency = c;
      }
    }
  }

  const periodsPerYear = detectedPeriodsPerYear ?? 4;

  if (totalAnchorCount < 2 && trancheSchedule.length < 2 && allEvalErrors.length === 0) {
    return {
      version: CROSSFOOT_VERSION,
      evaluatedAtIso,
      sourceName,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, periodsPerYear, cloScore: 0, cloGrade: "F" },
      trancheSchedule: [],
      checks: [],
      warnings: [
        ...warnings,
        "No Institutional CLO / Securitization OC/IC Coverage Test, ACPA, or Tranche Waterfall schedule detected (need >= 2 CLO anchors or >= 2 rated/equity tranches).",
      ],
    };
  }

  const scaleRef = Math.max(
    Math.abs(mergedFields.acpa?.value ?? 0),
    Math.abs(mergedFields.performingLoanPar?.value ?? 0),
    Math.abs(mergedFields.totalCapitalStructure?.value ?? 0),
    Math.abs(mergedFields.grossCollateralPar?.value ?? 0),
    trancheSchedule.reduce((s, t) => s + Math.abs(t.parBalance ?? 0), 0),
  );
  const moneyTol =
    options?.materiality !== undefined
      ? Math.max(0, options.materiality)
      : scaleRef >= 1e8
        ? 50_000
        : scaleRef >= 1e6
          ? 5_000
          : scaleRef >= 1e4
            ? 100
            : 1;
  const pctTol = 0.05;
  const bpsTol = 1.0;

  let checkSeq = 1;
  const pushCheck = (c: Omit<CloAuditCheck, "id" | "severity" | "currency"> & { currency?: string }) => {
    const id = `CLO-${String(checkSeq++).padStart(2, "0")}`;
    const severity = c.status === "FAIL" ? "RED" : c.status === "WARNING" ? "AMBER" : "GREEN";
    checks.push({ ...c, id, severity, currency: c.currency ?? currency });
  };

  // ── 0. Fail-Closed Formula Integrity Gate ───────────────────────────────────
  const maxErrChecks = 15;
  for (let i = 0; i < Math.min(allEvalErrors.length, maxErrChecks); i++) {
    const err = allEvalErrors[i]!;
    pushCheck({
      kind: "CLO_EVAL_ERROR",
      sheetName: err.sheet,
      category: "Formula Integrity Gate",
      title: `Live Formula Error at ${err.sheet}!${err.address}`,
      unit: "SCORE",
      status: "FAIL",
      detail: `Cell ${err.sheet}!${err.address} evaluated to ${err.code}. CLO trustee OC/IC compliance cannot be certified with live spreadsheet errors.`,
      refs: [{ sheet: err.sheet, address: err.address, sourceKind: "xlsx" }],
    });
  }
  if (allEvalErrors.length > maxErrChecks) {
    warnings.push(`Formula Integrity Gate truncated at ${maxErrChecks} checks (${allEvalErrors.length - maxErrChecks} additional formula errors detected).`);
  }

  // RT133-12: Flag duplicate tranche rows explicitly!
  if (duplicateTranches.length > 0) {
    pushCheck({
      kind: "CLO_OC_TESTS",
      sheetName: primarySheetName,
      category: "Capital Structure & OC Tests",
      title: "Duplicate Tranche Row Guard",
      unit: "SCORE",
      status: "FAIL",
      detail: `Duplicate tranche rows detected (${Array.from(new Set(duplicateTranches)).join(", ")}), risking double-counted cumulative debt and distorted OC/IC coverage ratios.`,
      refs: [],
    });
  }

  // ── 1. Collateral Pool, Haircuts & ACPA ─────────────────────────────────────
  const f = mergedFields;

  // RT133-06: Strict non-negativity domain guards on balances, inflows, diversions & equity distributions!
  const nonNegChecks: Array<[keyof CloFieldMap, string]> = [
    ["performingLoanPar", "Performing Loan Par"],
    ["principalCash", "Principal Cash"],
    ["cccPar", "CCC / Caa Collateral Par"],
    ["acpa", "Adjusted Collateral Principal Amount (ACPA)"],
    ["totalRatedDebt", "Total Rated Debt"],
    ["subordinatedNotesPar", "Subordinated Notes (Equity) Par"],
    ["totalCapitalStructure", "Total Capital Structure"],
    ["grossInterestProceeds", "Gross Collateral Interest Proceeds"],
    ["totalRatedTrancheInterest", "Total Rated Tranche Interest Due"],
    ["interestDiversionAmount", "Interest Diversion Amount"],
    ["residualEquityDist", "Residual CLO Equity Distribution"],
  ];
  for (const [k, label] of nonNegChecks) {
    const item = f[k];
    if (item && item.value < -1e-6) {
      pushCheck({
        kind: k === "interestDiversionAmount" || k === "residualEquityDist" || k === "grossInterestProceeds" || k === "totalRatedTrancheInterest" ? "CLO_IC_WATERFALL" : "CLO_COLLATERAL_ACPA",
        sheetName: item.ref.sheet,
        category: "Domain Integrity Guard",
        title: `Non-Negative ${label} Guard`,
        expectedValue: 0,
        actualValue: item.value,
        variance: item.value,
        unit: "MONEY",
        status: "FAIL",
        detail: `${label} is negative (${formatCloMoney(item.value, currency)}). In institutional CLO indentures, ${label.toLowerCase()} cannot be negative.`,
        refs: [item.ref],
      });
    }
  }
  if (f.targetPar && f.targetPar.value <= 0) {
    pushCheck({
      kind: "CLO_COLLATERAL_ACPA",
      sheetName: f.targetPar.ref.sheet,
      category: "Domain Integrity Guard",
      title: "Positive Initial Target Par Guard",
      expectedValue: 1,
      actualValue: f.targetPar.value,
      variance: f.targetPar.value,
      unit: "MONEY",
      status: "FAIL",
      detail: `Initial Target Par must be strictly positive (got ${formatCloMoney(f.targetPar.value, currency)}).`,
      refs: [f.targetPar.ref],
    });
  }

  // RT133-06: Normalize trustee deduction lines (haircuts & fees) so BOTH positive-cost (`5.0`) and negative-outflow (`-5.0` / `(5.0)`) trustee conventions reconcile cleanly!
  const haircutItems = [f.cccExcessHaircut, f.defaultedHaircut, f.discountHaircut].filter((x): x is ExtractedItem => Boolean(x));
  const negHaircuts = haircutItems.filter((x) => x.value < -1e-6);
  const posHaircuts = haircutItems.filter((x) => x.value > 1e-6);
  if (negHaircuts.length > 0 && posHaircuts.length > 0) {
    warnings.push("Mixed positive and negative sign conventions detected across collateral haircut lines; normalized deduction magnitudes via Math.abs().");
  }
  const cccHaircutMag = f.cccExcessHaircut !== undefined ? Math.abs(f.cccExcessHaircut.value) : undefined;
  const defHaircutMag = f.defaultedHaircut !== undefined ? Math.abs(f.defaultedHaircut.value) : undefined;
  const discHaircutMag = f.discountHaircut !== undefined ? Math.abs(f.discountHaircut.value) : undefined;

  const feeItems = [f.trusteeAdminFees, f.seniorMgmtFee, f.subordinatedMgmtFee, f.incentiveMgmtFee].filter((x): x is ExtractedItem => Boolean(x));
  const negFees = feeItems.filter((x) => x.value < -1e-6);
  const posFees = feeItems.filter((x) => x.value > 1e-6);
  if (negFees.length > 0 && posFees.length > 0) {
    warnings.push("Mixed positive and negative sign conventions detected across CLO fee waterfall lines; normalized deduction magnitudes via Math.abs().");
  }
  const trusteeFeeMag = f.trusteeAdminFees !== undefined ? Math.abs(f.trusteeAdminFees.value) : 0;
  const seniorMgmtMag = f.seniorMgmtFee !== undefined ? Math.abs(f.seniorMgmtFee.value) : 0;
  const subMgmtMag = f.subordinatedMgmtFee !== undefined ? Math.abs(f.subordinatedMgmtFee.value) : 0;
  const incentiveMgmtMag = f.incentiveMgmtFee !== undefined ? Math.abs(f.incentiveMgmtFee.value) : 0;

  // Gross Collateral Principal = Performing Par + Principal Cash
  const computedGrossPar =
    f.performingLoanPar !== undefined
      ? f.performingLoanPar.value + (f.principalCash?.value ?? 0)
      : f.grossCollateralPar?.value;
  if (f.performingLoanPar !== undefined && f.principalCash !== undefined && f.grossCollateralPar !== undefined) {
    const expGross = f.performingLoanPar.value + f.principalCash.value;
    const diff = f.grossCollateralPar.value - expGross;
    const pass = Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "CLO_COLLATERAL_ACPA",
      sheetName: f.grossCollateralPar.ref.sheet,
      category: "Collateral Pool & ACPA",
      title: "Gross Collateral Principal Footing (Performing Par + Principal Cash)",
      expectedValue: expGross,
      actualValue: f.grossCollateralPar.value,
      variance: diff,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Gross Collateral Principal ${formatCloMoney(f.grossCollateralPar.value, currency)} reconciles exactly to Performing Par (${formatCloMoney(f.performingLoanPar.value, currency)}) + Principal Cash (${formatCloMoney(f.principalCash.value, currency)}).`
        : `Gross Collateral Principal ${formatCloMoney(f.grossCollateralPar.value, currency)} differs from Performing Par + Principal Cash (${formatCloMoney(expGross, currency)}) by ${formatCloMoney(diff, currency)}.`,
      refs: [f.performingLoanPar.ref, f.principalCash.ref, f.grossCollateralPar.ref],
    });
  }

  // ACPA = Gross Collateral Principal - |Haircuts|
  const hasAnyHaircut = haircutItems.length > 0;
  const totalHaircuts = (cccHaircutMag ?? 0) + (defHaircutMag ?? 0) + (discHaircutMag ?? 0);
  const effectiveAcpa =
    f.acpa?.value ??
    (computedGrossPar !== undefined && hasAnyHaircut ? computedGrossPar - totalHaircuts : computedGrossPar);

  if (computedGrossPar !== undefined && f.acpa !== undefined && (hasAnyHaircut || f.performingLoanPar !== undefined)) {
    const expAcpa = computedGrossPar - totalHaircuts;
    const diff = f.acpa.value - expAcpa;
    const pass = Math.abs(diff) <= moneyTol;
    const refs: CloCellRef[] = [f.acpa.ref];
    if (f.performingLoanPar) refs.push(f.performingLoanPar.ref);
    if (f.principalCash) refs.push(f.principalCash.ref);
    if (f.grossCollateralPar && !f.performingLoanPar) refs.push(f.grossCollateralPar.ref);
    if (f.cccExcessHaircut) refs.push(f.cccExcessHaircut.ref);
    if (f.defaultedHaircut) refs.push(f.defaultedHaircut.ref);
    if (f.discountHaircut) refs.push(f.discountHaircut.ref);
    pushCheck({
      kind: "CLO_COLLATERAL_ACPA",
      sheetName: f.acpa.ref.sheet,
      category: "Collateral Pool & ACPA",
      title: "Adjusted Collateral Principal Amount (ACPA) Haircut Bridge",
      expectedValue: expAcpa,
      actualValue: f.acpa.value,
      variance: diff,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `ACPA ${formatCloMoney(f.acpa.value, currency)} equals Gross Principal (${formatCloMoney(computedGrossPar, currency)}) minus Haircuts (${formatCloMoney(totalHaircuts, currency)}).`
        : `ACPA ${formatCloMoney(f.acpa.value, currency)} does not foot to Gross Principal (${formatCloMoney(computedGrossPar, currency)}) − Haircuts (${formatCloMoney(totalHaircuts, currency)}) = ${formatCloMoney(expAcpa, currency)} (Δ ${formatCloMoney(diff, currency)}).`,
      refs,
    });
  }

  // CCC Bucket % & Concentration Limit Gate (RT133-14 hardened!)
  const denomForCcc = computedGrossPar ?? effectiveAcpa;
  let effectiveCccPct = f.cccBucketPct?.value;
  if (f.cccPar !== undefined && denomForCcc !== undefined && denomForCcc > 0) {
    if (f.cccPar.value > denomForCcc + moneyTol) {
      pushCheck({
        kind: "CLO_COLLATERAL_ACPA",
        sheetName: f.cccPar.ref.sheet,
        category: "Collateral Pool & ACPA",
        title: "CCC / Caa Par Upper-Bound Guard (CCC Par <= Collateral Par)",
        expectedValue: denomForCcc,
        actualValue: f.cccPar.value,
        variance: f.cccPar.value - denomForCcc,
        unit: "MONEY",
        status: "FAIL",
        detail: `CCC Par (${formatCloMoney(f.cccPar.value, currency)}) exceeds Total Collateral Par (${formatCloMoney(denomForCcc, currency)}).`,
        refs: [f.cccPar.ref],
      });
    }
    const compCccPct = (f.cccPar.value / denomForCcc) * 100;
    if (f.cccBucketPct !== undefined) {
      const diff = f.cccBucketPct.value - compCccPct;
      const pass = Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "CLO_COLLATERAL_ACPA",
        sheetName: f.cccBucketPct.ref.sheet,
        category: "Collateral Pool & ACPA",
        title: "CCC / Caa Bucket Concentration (%) Reconciliation",
        expectedValue: compCccPct,
        actualValue: f.cccBucketPct.value,
        variance: diff,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `CCC Bucket ${f.cccBucketPct.value.toFixed(2)}% reconciles to CCC Par / Collateral Par (${compCccPct.toFixed(2)}%).`
          : `Reported CCC Bucket ${f.cccBucketPct.value.toFixed(2)}% differs from computed ${compCccPct.toFixed(2)}% (Δ ${diff.toFixed(2)}%).`,
        refs: [f.cccPar.ref, f.cccBucketPct.ref],
      });
    } else {
      effectiveCccPct = compCccPct;
    }
  }
  if (effectiveCccPct !== undefined) {
    const outOfRange = effectiveCccPct < -1e-6 || effectiveCccPct > 100 + 1e-6;
    const exceedsCcc = !outOfRange && effectiveCccPct > maxCccPct + 1e-6;
    const missingExplicitHaircut = exceedsCcc && cccHaircutMag !== undefined && cccHaircutMag <= moneyTol;
    const omittedHaircutUnapplied =
      exceedsCcc &&
      cccHaircutMag === undefined &&
      computedGrossPar !== undefined &&
      effectiveAcpa !== undefined &&
      effectiveAcpa >= computedGrossPar - moneyTol;
    const missingHaircut = missingExplicitHaircut || omittedHaircutUnapplied;
    pushCheck({
      kind: "CLO_COLLATERAL_ACPA",
      sheetName: f.cccBucketPct?.ref.sheet ?? f.cccPar?.ref.sheet ?? primarySheetName,
      category: "Collateral Pool & ACPA",
      title: `CCC / Caa Excess Concentration Limit (${maxCccPct.toFixed(2)}% Cap)`,
      expectedValue: maxCccPct,
      actualValue: effectiveCccPct,
      variance: effectiveCccPct - maxCccPct,
      unit: "PCT",
      status: outOfRange || missingHaircut ? "FAIL" : exceedsCcc ? "WARNING" : "PASS",
      detail: outOfRange
        ? `CCC Bucket (${effectiveCccPct.toFixed(2)}%) is outside valid [0%, 100%] bounds.`
        : missingHaircut
          ? `CCC Bucket ${effectiveCccPct.toFixed(2)}% exceeds ${maxCccPct.toFixed(2)}% indenture cap, yet CCC Excess Haircut is ${cccHaircutMag !== undefined ? formatCloMoney(cccHaircutMag, currency) : "omitted with ACPA = Gross Par"} — ACPA is overstated!`
          : exceedsCcc
            ? `CCC Bucket ${effectiveCccPct.toFixed(2)}% exceeds ${maxCccPct.toFixed(2)}% cap (market-value haircut applied: ${cccHaircutMag !== undefined ? formatCloMoney(cccHaircutMag, currency) : "verify MV haircut"}).`
            : `CCC Bucket ${effectiveCccPct.toFixed(2)}% is within the ${maxCccPct.toFixed(2)}% indenture threshold.`,
      refs: [f.cccBucketPct?.ref, f.cccPar?.ref, f.cccExcessHaircut?.ref].filter((r): r is CloCellRef => Boolean(r)),
    });
  }

  // Par Build / (Par Burn) vs Target Par
  let effectiveParBuild = f.parBuildBurn?.value;
  if (f.targetPar !== undefined && f.targetPar.value > 0 && effectiveAcpa !== undefined) {
    const compParBuild = effectiveAcpa - f.targetPar.value;
    if (f.parBuildBurn !== undefined) {
      const diff = f.parBuildBurn.value - compParBuild;
      const pass = Math.abs(diff) <= moneyTol;
      pushCheck({
        kind: "CLO_COLLATERAL_ACPA",
        sheetName: f.parBuildBurn.ref.sheet,
        category: "Collateral Pool & ACPA",
        title: "Par Build / (Par Burn) vs Initial Target Par",
        expectedValue: compParBuild,
        actualValue: f.parBuildBurn.value,
        variance: diff,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Par Build/(Burn) ${formatCloMoney(f.parBuildBurn.value, currency)} equals ACPA (${formatCloMoney(effectiveAcpa, currency)}) − Target Par (${formatCloMoney(f.targetPar.value, currency)}).`
          : `Reported Par Build/(Burn) ${formatCloMoney(f.parBuildBurn.value, currency)} disagrees with ACPA − Target Par (${formatCloMoney(compParBuild, currency)}).`,
        refs: [f.targetPar.ref, f.parBuildBurn.ref, ...(f.acpa ? [f.acpa.ref] : [])],
      });
    } else {
      effectiveParBuild = compParBuild;
    }
    if (compParBuild < -0.01 * f.targetPar.value) {
      pushCheck({
        kind: "CLO_COLLATERAL_ACPA",
        sheetName: f.targetPar.ref.sheet,
        category: "Collateral Pool & ACPA",
        title: "Material Collateral Par Burn Watch (>1.0% Erosion)",
        expectedValue: 0,
        actualValue: compParBuild,
        variance: compParBuild,
        unit: "MONEY",
        status: "WARNING",
        detail: `Collateral pool has suffered ${formatCloMoney(compParBuild, currency)} (${((compParBuild / f.targetPar.value) * 100).toFixed(2)}%) net par erosion vs Target Par ${formatCloMoney(f.targetPar.value, currency)}.`,
        refs: [f.targetPar.ref, ...(f.acpa ? [f.acpa.ref] : [])],
      });
    }
  }

  // Collateral Quality Tests (WAS, WARF, WAL, Diversity Score)
  if (f.wasBps !== undefined) {
    const pass = f.wasBps.value >= minWasBps - bpsTol;
    const neg = f.wasBps.value < 0;
    pushCheck({
      kind: "CLO_COLLATERAL_ACPA",
      sheetName: f.wasBps.ref.sheet,
      category: "Collateral Quality Tests",
      title: `Minimum Weighted Average Spread (WAS >= ${minWasBps} bps)`,
      expectedValue: minWasBps,
      actualValue: f.wasBps.value,
      variance: f.wasBps.value - minWasBps,
      unit: "BPS",
      status: neg ? "FAIL" : pass ? "PASS" : "WARNING",
      detail: neg
        ? `Weighted Average Spread is negative (${f.wasBps.value.toFixed(1)} bps).`
        : pass
          ? `WAS ${f.wasBps.value.toFixed(1)} bps clears the ${minWasBps} bps minimum spread covenant (+${(f.wasBps.value - minWasBps).toFixed(1)} bps cushion).`
          : `WAS ${f.wasBps.value.toFixed(1)} bps is below the ${minWasBps} bps minimum spread covenant (${(f.wasBps.value - minWasBps).toFixed(1)} bps shortfall).`,
      refs: [f.wasBps.ref],
    });
  }
  if (f.warf !== undefined) {
    const neg = f.warf.value <= 0;
    const pass = !neg && f.warf.value <= maxWarf + 1e-6;
    pushCheck({
      kind: "CLO_COLLATERAL_ACPA",
      sheetName: f.warf.ref.sheet,
      category: "Collateral Quality Tests",
      title: `Maximum Weighted Average Rating Factor (WARF <= ${maxWarf})`,
      expectedValue: maxWarf,
      actualValue: f.warf.value,
      variance: f.warf.value - maxWarf,
      unit: "SCORE",
      status: neg ? "FAIL" : pass ? "PASS" : "WARNING",
      detail: neg
        ? `WARF score (${f.warf.value.toFixed(0)}) must be positive.`
        : pass
          ? `WARF ${f.warf.value.toFixed(0)} complies with the ${maxWarf} maximum rating factor test (${(maxWarf - f.warf.value).toFixed(0)} pts headroom).`
          : `WARF ${f.warf.value.toFixed(0)} breaches the ${maxWarf} maximum rating factor limit (+${(f.warf.value - maxWarf).toFixed(0)} pts — maintain-or-improve trading restriction).`,
      refs: [f.warf.ref],
    });
  }
  if (f.walYears !== undefined) {
    const neg = f.walYears.value < 0;
    const pass = !neg && f.walYears.value <= maxWalYears + 0.01;
    pushCheck({
      kind: "CLO_COLLATERAL_ACPA",
      sheetName: f.walYears.ref.sheet,
      category: "Collateral Quality Tests",
      title: `Maximum Weighted Average Life (WAL <= ${maxWalYears.toFixed(2)} yrs)`,
      expectedValue: maxWalYears,
      actualValue: f.walYears.value,
      variance: f.walYears.value - maxWalYears,
      unit: "YEARS",
      status: neg ? "FAIL" : pass ? "PASS" : "WARNING",
      detail: neg
        ? `WAL (${f.walYears.value.toFixed(2)} yrs) cannot be negative.`
        : pass
          ? `WAL ${f.walYears.value.toFixed(2)} yrs satisfies the ${maxWalYears.toFixed(2)}-year maximum life covenant.`
          : `WAL ${f.walYears.value.toFixed(2)} yrs exceeds the ${maxWalYears.toFixed(2)}-year covenant (+${(f.walYears.value - maxWalYears).toFixed(2)} yrs).`,
      refs: [f.walYears.ref],
    });
  }
  if (f.diversityScore !== undefined) {
    const neg = f.diversityScore.value <= 0;
    // RT133-18: Align expectedValue (35) with the < 35 watch threshold!
    pushCheck({
      kind: "CLO_COLLATERAL_ACPA",
      sheetName: f.diversityScore.ref.sheet,
      category: "Collateral Quality Tests",
      title: "Moody's Portfolio Diversity Score (>= 35)",
      expectedValue: 35,
      actualValue: f.diversityScore.value,
      variance: f.diversityScore.value - 35,
      unit: "SCORE",
      status: neg ? "FAIL" : f.diversityScore.value < 35 ? "WARNING" : "PASS",
      detail: neg
        ? `Diversity Score (${f.diversityScore.value.toFixed(1)}) must be positive.`
        : `Portfolio Diversity Score is ${f.diversityScore.value.toFixed(1)}${f.diversityScore.value < 35 ? " (concentrated pool < 35)" : " (well-diversified BSL pool)"}.`,
      refs: [f.diversityScore.ref],
    });
  }

  // ── 2. Capital Structure, Multi-Tranche Schedule & OC Coverage Tests ────────
  const ratedTranches = trancheSchedule.filter((t) => !t.isEquity);
  const equityTranches = trancheSchedule.filter((t) => t.isEquity);
  const sumRatedPar = ratedTranches.reduce((s, t) => s + (t.parBalance ?? 0), 0);
  const sumEquityPar = equityTranches.reduce((s, t) => s + (t.parBalance ?? 0), 0);
  const sumAllTranchePar = trancheSchedule.reduce((s, t) => s + (t.parBalance ?? 0), 0);

  const effectiveRatedDebt = f.totalRatedDebt?.value ?? (ratedTranches.some((t) => t.parBalance !== undefined) ? sumRatedPar : undefined);
  const effectiveSubNotes = f.subordinatedNotesPar?.value ?? (equityTranches.some((t) => t.parBalance !== undefined) ? sumEquityPar : undefined);
  const effectiveTotalCap =
    f.totalCapitalStructure?.value ??
    (sumAllTranchePar > 0
      ? sumAllTranchePar
      : effectiveRatedDebt !== undefined && effectiveSubNotes !== undefined
        ? effectiveRatedDebt + effectiveSubNotes
        : undefined);

  let anyOcBreach = false;
  let anyIcBreach = false;

  for (const t of trancheSchedule) {
    if (t.parBalance !== undefined && t.parBalance < -1e-6) {
      pushCheck({
        kind: "CLO_OC_TESTS",
        sheetName: t.refs?.parBalance?.sheet ?? primarySheetName,
        category: "Capital Structure & OC Tests",
        title: `Non-Negative Par Balance Guard (${t.trancheLabel})`,
        expectedValue: 0,
        actualValue: t.parBalance,
        variance: t.parBalance,
        unit: "MONEY",
        status: "FAIL",
        detail: `Tranche "${t.trancheLabel}" has negative par balance ${formatCloMoney(t.parBalance, currency)}.`,
        refs: t.refs?.parBalance ? [t.refs.parBalance] : [],
      });
    }
  }

  if (trancheSchedule.length >= 2 && trancheSchedule.every((t) => t.parBalance !== undefined)) {
    const allRefs = trancheSchedule.map((t) => t.refs?.parBalance).filter((r): r is CloCellRef => Boolean(r));
    if (f.totalCapitalStructure !== undefined) {
      const diff = f.totalCapitalStructure.value - sumAllTranchePar;
      const pass = Math.abs(diff) <= moneyTol;
      pushCheck({
        kind: "CLO_OC_TESTS",
        sheetName: f.totalCapitalStructure.ref.sheet,
        category: "Capital Structure & OC Tests",
        title: "CLO Capital Structure Footing (Sum of Tranches === Total Deal Size)",
        expectedValue: sumAllTranchePar,
        actualValue: f.totalCapitalStructure.value,
        variance: diff,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Total Capital Structure ${formatCloMoney(f.totalCapitalStructure.value, currency)} foots exactly across ${trancheSchedule.length} tranches.`
          : `Total Capital Structure ${formatCloMoney(f.totalCapitalStructure.value, currency)} disagrees with sum of tranches (${formatCloMoney(sumAllTranchePar, currency)}) by ${formatCloMoney(diff, currency)}.`,
        refs: [...allRefs, f.totalCapitalStructure.ref],
      });
    }
    if (f.totalRatedDebt !== undefined && ratedTranches.length > 0) {
      const diff = f.totalRatedDebt.value - sumRatedPar;
      const pass = Math.abs(diff) <= moneyTol;
      pushCheck({
        kind: "CLO_OC_TESTS",
        sheetName: f.totalRatedDebt.ref.sheet,
        category: "Capital Structure & OC Tests",
        title: "Total Rated Debt Footing (Sum of Rated Notes)",
        expectedValue: sumRatedPar,
        actualValue: f.totalRatedDebt.value,
        variance: diff,
        unit: "MONEY",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Total Rated Debt ${formatCloMoney(f.totalRatedDebt.value, currency)} foots exactly across ${ratedTranches.length} rated tranches.`
          : `Total Rated Debt ${formatCloMoney(f.totalRatedDebt.value, currency)} differs from sum of rated tranches (${formatCloMoney(sumRatedPar, currency)}) by ${formatCloMoney(diff, currency)}.`,
        refs: [...ratedTranches.map((t) => t.refs?.parBalance).filter((r): r is CloCellRef => Boolean(r)), f.totalRatedDebt.ref],
      });
    }
  } else if (f.totalRatedDebt !== undefined && f.subordinatedNotesPar !== undefined && f.totalCapitalStructure !== undefined) {
    const expTotal = f.totalRatedDebt.value + f.subordinatedNotesPar.value;
    const diff = f.totalCapitalStructure.value - expTotal;
    const pass = Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "CLO_OC_TESTS",
      sheetName: f.totalCapitalStructure.ref.sheet,
      category: "Capital Structure & OC Tests",
      title: "CLO Capital Structure Footing (Rated Debt + Subordinated Notes)",
      expectedValue: expTotal,
      actualValue: f.totalCapitalStructure.value,
      variance: diff,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Total Capital Structure ${formatCloMoney(f.totalCapitalStructure.value, currency)} equals Rated Debt + Subordinated Notes.`
        : `Total Capital Structure ${formatCloMoney(f.totalCapitalStructure.value, currency)} differs from Rated Debt + Subordinated Notes (${formatCloMoney(expTotal, currency)}) by ${formatCloMoney(diff, currency)}.`,
      refs: [f.totalRatedDebt.ref, f.subordinatedNotesPar.ref, f.totalCapitalStructure.ref],
    });
  }

  const tranchesWithPct = trancheSchedule.filter((t) => t.pctOfCapStruct !== undefined);
  if (tranchesWithPct.length >= 2 && tranchesWithPct.length === trancheSchedule.length) {
    const sumPct = tranchesWithPct.reduce((s, t) => s + (t.pctOfCapStruct ?? 0), 0);
    const diff = sumPct - 100;
    const pass = Math.abs(diff) <= 0.15;
    pushCheck({
      kind: "CLO_OC_TESTS",
      sheetName: tranchesWithPct[0]!.refs?.pctOfCapStruct?.sheet ?? primarySheetName,
      category: "Capital Structure & OC Tests",
      title: "Capital Structure Share Weighting (Tranche % === 100.00%)",
      expectedValue: 100,
      actualValue: sumPct,
      variance: diff,
      unit: "PCT",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Tranche capital structure weights sum cleanly to ${sumPct.toFixed(2)}%.`
        : `Tranche capital structure weights sum to ${sumPct.toFixed(2)}% instead of 100.00% (Δ ${diff.toFixed(2)}%).`,
      refs: tranchesWithPct.map((t) => t.refs?.pctOfCapStruct).filter((r): r is CloCellRef => Boolean(r)),
    });
  }
  if (effectiveTotalCap !== undefined && effectiveTotalCap > 0) {
    for (const t of trancheSchedule) {
      if (t.parBalance !== undefined && t.pctOfCapStruct !== undefined) {
        const expPct = (t.parBalance / effectiveTotalCap) * 100;
        const diff = t.pctOfCapStruct - expPct;
        if (Math.abs(diff) > 0.15) {
          pushCheck({
            kind: "CLO_OC_TESTS",
            sheetName: t.refs?.pctOfCapStruct?.sheet ?? primarySheetName,
            category: "Capital Structure & OC Tests",
            title: `${t.trancheLabel} Capital Structure Share (%) Reconciliation`,
            expectedValue: expPct,
            actualValue: t.pctOfCapStruct,
            variance: diff,
            unit: "PCT",
            status: "FAIL",
            detail: `${t.trancheLabel} reports ${t.pctOfCapStruct.toFixed(2)}% of capital structure vs Par / Total Cap = ${expPct.toFixed(2)}%.`,
            refs: [t.refs?.parBalance, t.refs?.pctOfCapStruct].filter((r): r is CloCellRef => Boolean(r)),
          });
        }
      }
    }
  }

  // Equity Cushion (%) check
  let effectiveEquityCushionPct = f.equityCushionPct?.value;
  if (effectiveSubNotes !== undefined && effectiveTotalCap !== undefined && effectiveTotalCap > 0) {
    const compEqCushion = (effectiveSubNotes / effectiveTotalCap) * 100;
    if (f.equityCushionPct !== undefined) {
      const diff = f.equityCushionPct.value - compEqCushion;
      const pass = Math.abs(diff) <= 0.15;
      pushCheck({
        kind: "CLO_OC_TESTS",
        sheetName: f.equityCushionPct.ref.sheet,
        category: "Capital Structure & OC Tests",
        title: "Subordinated Notes / Equity Cushion (%) Reconciliation",
        expectedValue: compEqCushion,
        actualValue: f.equityCushionPct.value,
        variance: diff,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Equity Cushion ${f.equityCushionPct.value.toFixed(2)}% reconciles to Subordinated Notes / Total Capital Structure (${compEqCushion.toFixed(2)}%).`
          : `Reported Equity Cushion ${f.equityCushionPct.value.toFixed(2)}% differs from computed ${compEqCushion.toFixed(2)}%.`,
        refs: [f.equityCushionPct.ref, ...(f.subordinatedNotesPar ? [f.subordinatedNotesPar.ref] : [])],
      });
    } else {
      effectiveEquityCushionPct = compEqCushion;
    }
    if (compEqCushion < 6.0) {
      pushCheck({
        kind: "CLO_OC_TESTS",
        sheetName: f.subordinatedNotesPar?.ref.sheet ?? primarySheetName,
        category: "Capital Structure & OC Tests",
        title: "Thin CLO Equity Subordination Cushion (<6.0%)",
        expectedValue: 8.0,
        actualValue: compEqCushion,
        variance: compEqCushion - 8.0,
        unit: "PCT",
        status: "WARNING",
        detail: `Subordinated Notes represent only ${compEqCushion.toFixed(2)}% of capital structure (typical institutional BSL CLO equity tranche is 8%–11%).`,
        refs: f.subordinatedNotesPar ? [f.subordinatedNotesPar.ref] : [],
      });
    }
  }

  // Per-Tranche Cumulative Debt -> OC Ratio Formula Proof & Fail-Closed Covenant Trigger Gate (RT133-05 + RT133-16!)
  let cumDebt = 0;
  let allPriorParPresent = true;
  let derivedSeniorOc: number | undefined;
  let derivedSeniorOcTrig: number | undefined;
  let derivedJuniorOc: number | undefined;
  let derivedJuniorOcTrig: number | undefined;

  for (const t of ratedTranches) {
    if (t.parBalance !== undefined && t.parBalance > 0) {
      cumDebt += t.parBalance;
    } else {
      allPriorParPresent = false;
    }
    const compOc = allPriorParPresent && effectiveAcpa !== undefined && cumDebt > 0 ? (effectiveAcpa / cumDebt) * 100 : undefined;

    if (compOc !== undefined && t.ocRatioPct !== undefined) {
      const diff = t.ocRatioPct - compOc;
      const pass = Math.abs(diff) <= pctTol;
      pushCheck({
        kind: "CLO_OC_TESTS",
        sheetName: t.refs?.ocRatioPct?.sheet ?? primarySheetName,
        category: "OC Coverage Tests",
        title: `${t.trancheLabel} OC Ratio (%) Proof (ACPA / Cumulative Debt)`,
        expectedValue: compOc,
        actualValue: t.ocRatioPct,
        variance: diff,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `${t.trancheLabel} OC Ratio ${t.ocRatioPct.toFixed(2)}% matches ACPA (${formatCloMoney(effectiveAcpa!, currency)}) / Cum Debt (${formatCloMoney(cumDebt, currency)}) = ${compOc.toFixed(2)}%.`
          : `${t.trancheLabel} OC Ratio ${t.ocRatioPct.toFixed(2)}% disagrees with ACPA / Cum Debt (${compOc.toFixed(2)}%) by ${diff.toFixed(2)}%.`,
        refs: [t.refs?.ocRatioPct, t.refs?.parBalance, f.acpa?.ref].filter((r): r is CloCellRef => Boolean(r)),
      });
    }

    const activeOc = compOc ?? t.ocRatioPct;
    if (derivedSeniorOc === undefined && activeOc !== undefined) {
      derivedSeniorOc = activeOc;
      derivedSeniorOcTrig = t.ocTriggerPct;
    }
    if (activeOc !== undefined && t.ocTriggerPct !== undefined) {
      // RT133-05: Fail closed — trigger breach if EITHER computed OC OR reported OC falls below trigger!
      const compBreached = compOc !== undefined && compOc < t.ocTriggerPct - 1e-6;
      const repBreached = t.ocRatioPct !== undefined && t.ocRatioPct < t.ocTriggerPct - 1e-6;
      const breached = compBreached || repBreached;
      const worstOc =
        compOc !== undefined && t.ocRatioPct !== undefined ? Math.min(compOc, t.ocRatioPct) : activeOc;
      const cushion = worstOc - t.ocTriggerPct;
      const thin = !breached && cushion < 1.0;
      if (breached) anyOcBreach = true;
      derivedJuniorOc = worstOc;
      derivedJuniorOcTrig = t.ocTriggerPct;

      const breachSrc =
        compBreached && repBreached
          ? "computed & reported"
          : repBreached
            ? `reported ${t.ocRatioPct!.toFixed(2)}%`
            : `computed ${compOc!.toFixed(2)}%`;

      pushCheck({
        kind: "CLO_OC_TESTS",
        sheetName: t.refs?.ocTriggerPct?.sheet ?? t.refs?.ocRatioPct?.sheet ?? primarySheetName,
        category: "OC Coverage Tests",
        title: `${t.trancheLabel} OC Coverage Covenant Test (Trigger >= ${t.ocTriggerPct.toFixed(2)}%)`,
        expectedValue: t.ocTriggerPct,
        actualValue: worstOc,
        variance: cushion,
        unit: "PCT",
        status: breached ? "FAIL" : thin ? "WARNING" : "PASS",
        detail: breached
          ? `OC TEST BREACH (${breachSrc}): ${t.trancheLabel} OC Ratio ${worstOc.toFixed(2)}% is below Trigger ${t.ocTriggerPct.toFixed(2)}% (${cushion.toFixed(2)}% deficit) — Indenture mandates Interest/Principal redirection to senior tranche paydown!`
          : thin
            ? `THIN OC CUSHION: ${t.trancheLabel} OC Ratio ${worstOc.toFixed(2)}% clears Trigger ${t.ocTriggerPct.toFixed(2)}% by only +${cushion.toFixed(2)}% (<100 bps).`
            : `${t.trancheLabel} OC Ratio ${worstOc.toFixed(2)}% passes Trigger ${t.ocTriggerPct.toFixed(2)}% (+${cushion.toFixed(2)}% cushion).`,
        refs: [t.refs?.ocRatioPct, t.refs?.ocTriggerPct].filter((r): r is CloCellRef => Boolean(r)),
      });
    }
  }

  // RT133-04: Full Summary OC Coverage Tests (Class A, Senior A/B, Mezz C/D, Junior E/BB, Reinvestment OC)
  const summaryOcPairs: Array<[ExtractedItem | undefined, ExtractedItem | undefined, string, boolean]> = [
    [f.classAOcRatioPct, f.classAOcTriggerPct, "Class A (AAA) OC Coverage Test", true],
    [f.seniorOcRatioPct, f.seniorOcTriggerPct, "Senior (Class A/B) OC Coverage Test", true],
    [f.mezzOcRatioPct, f.mezzOcTriggerPct, "Mezzanine (Class C/D) OC Coverage Test", true],
    [f.juniorOcRatioPct, f.juniorOcTriggerPct, "Junior (Class E / BB) OC Coverage Test", true],
    [f.reinvestmentOcRatioPct, f.reinvestmentOcTriggerPct, "Interest Diversion / Reinvestment OC Test", false],
  ];
  for (const [ratioItem, trigItem, title, isHardCovenant] of summaryOcPairs) {
    if (ratioItem && trigItem) {
      const cushion = ratioItem.value - trigItem.value;
      const breached = cushion < -1e-6;
      const thin = !breached && cushion < 1.0;
      if (breached && isHardCovenant) anyOcBreach = true;
      pushCheck({
        kind: "CLO_OC_TESTS",
        sheetName: ratioItem.ref.sheet,
        category: "OC Coverage Tests",
        title: `${title} (Trigger >= ${trigItem.value.toFixed(2)}%)`,
        expectedValue: trigItem.value,
        actualValue: ratioItem.value,
        variance: cushion,
        unit: "PCT",
        status: breached ? (isHardCovenant ? "FAIL" : "WARNING") : thin ? "WARNING" : "PASS",
        detail: breached
          ? isHardCovenant
            ? `OC TEST BREACH: ${title} at ${ratioItem.value.toFixed(2)}% is below ${trigItem.value.toFixed(2)}% trigger (${cushion.toFixed(2)}% deficit) — Senior tranche paydown required!`
            : `REINVESTMENT OC BREACH: ${ratioItem.value.toFixed(2)}% < ${trigItem.value.toFixed(2)}% trigger — Up to 50% of residual interest diverted to purchase additional collateral.`
          : thin
            ? `Thin cushion on ${title}: ${ratioItem.value.toFixed(2)}% vs ${trigItem.value.toFixed(2)}% (+${cushion.toFixed(2)}%).`
            : `${title} passes at ${ratioItem.value.toFixed(2)}% vs ${trigItem.value.toFixed(2)}% trigger (+${cushion.toFixed(2)}% cushion).`,
        refs: [ratioItem.ref, trigItem.ref],
      });
    }
  }

  // ── 3. Interest Waterfall, IC Coverage Tests & Equity Distribution ──────────
  const seniorFeeTotal = trusteeFeeMag + seniorMgmtMag;
  const computedNetIntAvail =
    f.grossInterestProceeds !== undefined ? f.grossInterestProceeds.value - seniorFeeTotal : f.netInterestAvailable?.value;
  const effectiveNetIntAvail = f.netInterestAvailable?.value ?? computedNetIntAvail;

  if (f.grossInterestProceeds !== undefined && f.netInterestAvailable !== undefined && (f.trusteeAdminFees !== undefined || f.seniorMgmtFee !== undefined)) {
    const expNet = f.grossInterestProceeds.value - seniorFeeTotal;
    const diff = f.netInterestAvailable.value - expNet;
    const pass = Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "CLO_IC_WATERFALL",
      sheetName: f.netInterestAvailable.ref.sheet,
      category: "Interest Waterfall & IC Tests",
      title: "Net Interest Available Bridge (Gross Interest − Trustee/Admin − Senior Mgmt Fee)",
      expectedValue: expNet,
      actualValue: f.netInterestAvailable.value,
      variance: diff,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Net Interest Available ${formatCloMoney(f.netInterestAvailable.value, currency)} foots to Gross Interest (${formatCloMoney(f.grossInterestProceeds.value, currency)}) minus Senior Fees (${formatCloMoney(seniorFeeTotal, currency)}).`
        : `Net Interest Available ${formatCloMoney(f.netInterestAvailable.value, currency)} differs from Gross Interest − Senior Fees (${formatCloMoney(expNet, currency)}) by ${formatCloMoney(diff, currency)}.`,
      refs: [f.grossInterestProceeds.ref, f.trusteeAdminFees?.ref, f.seniorMgmtFee?.ref, f.netInterestAvailable.ref].filter((r): r is CloCellRef => Boolean(r)),
    });
  }

  const ratedWithInt = ratedTranches.filter((t) => t.interestDue !== undefined);
  const sumRatedInt = ratedWithInt.reduce((s, t) => s + (t.interestDue ?? 0), 0);
  const effectiveRatedInt = f.totalRatedTrancheInterest?.value ?? (ratedWithInt.length > 0 ? sumRatedInt : undefined);

  if (ratedWithInt.length >= 2 && f.totalRatedTrancheInterest !== undefined) {
    const diff = f.totalRatedTrancheInterest.value - sumRatedInt;
    const pass = Math.abs(diff) <= moneyTol;
    pushCheck({
      kind: "CLO_IC_WATERFALL",
      sheetName: f.totalRatedTrancheInterest.ref.sheet,
      category: "Interest Waterfall & IC Tests",
      title: "Total Rated Tranche Interest Footing",
      expectedValue: sumRatedInt,
      actualValue: f.totalRatedTrancheInterest.value,
      variance: diff,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Total Rated Tranche Interest ${formatCloMoney(f.totalRatedTrancheInterest.value, currency)} foots exactly across ${ratedWithInt.length} rated tranches.`
        : `Total Rated Tranche Interest ${formatCloMoney(f.totalRatedTrancheInterest.value, currency)} disagrees with sum of tranche interest (${formatCloMoney(sumRatedInt, currency)}) by ${formatCloMoney(diff, currency)}.`,
      refs: [...ratedWithInt.map((t) => t.refs?.interestDue).filter((r): r is CloCellRef => Boolean(r)), f.totalRatedTrancheInterest.ref],
    });
  }

  // Per-Tranche Cumulative Interest -> IC Ratio Proof & Fail-Closed Covenant Gate (RT133-05 + RT133-16!)
  let cumInt = 0;
  let allPriorIntPresent = true;
  for (const t of ratedTranches) {
    if (t.interestDue !== undefined && t.interestDue > 0) {
      cumInt += t.interestDue;
    } else {
      allPriorIntPresent = false;
    }
    const compIc = allPriorIntPresent && effectiveNetIntAvail !== undefined && cumInt > 0 ? (effectiveNetIntAvail / cumInt) * 100 : undefined;

    if (compIc !== undefined && t.icRatioPct !== undefined) {
      const diff = t.icRatioPct - compIc;
      const pass = Math.abs(diff) <= 0.1;
      pushCheck({
        kind: "CLO_IC_WATERFALL",
        sheetName: t.refs?.icRatioPct?.sheet ?? primarySheetName,
        category: "Interest Waterfall & IC Tests",
        title: `${t.trancheLabel} IC Ratio (%) Proof (Net Interest / Cumulative Tranche Interest)`,
        expectedValue: compIc,
        actualValue: t.icRatioPct,
        variance: diff,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `${t.trancheLabel} IC Ratio ${t.icRatioPct.toFixed(2)}% matches Net Interest (${formatCloMoney(effectiveNetIntAvail!, currency)}) / Cum Interest (${formatCloMoney(cumInt, currency)}) = ${compIc.toFixed(2)}%.`
          : `${t.trancheLabel} IC Ratio ${t.icRatioPct.toFixed(2)}% disagrees with Net Interest / Cum Interest (${compIc.toFixed(2)}%) by ${diff.toFixed(2)}%.`,
        refs: [t.refs?.icRatioPct, t.refs?.interestDue, f.netInterestAvailable?.ref].filter((r): r is CloCellRef => Boolean(r)),
      });
    }

    const activeIc = compIc ?? t.icRatioPct;
    if (activeIc !== undefined && t.icTriggerPct !== undefined) {
      const compBreached = compIc !== undefined && compIc < t.icTriggerPct - 1e-6;
      const repBreached = t.icRatioPct !== undefined && t.icRatioPct < t.icTriggerPct - 1e-6;
      const breached = compBreached || repBreached;
      const worstIc =
        compIc !== undefined && t.icRatioPct !== undefined ? Math.min(compIc, t.icRatioPct) : activeIc;
      const cushion = worstIc - t.icTriggerPct;
      const thin = !breached && cushion < 5.0;
      if (breached) anyIcBreach = true;
      pushCheck({
        kind: "CLO_IC_WATERFALL",
        sheetName: t.refs?.icTriggerPct?.sheet ?? t.refs?.icRatioPct?.sheet ?? primarySheetName,
        category: "Interest Waterfall & IC Tests",
        title: `${t.trancheLabel} IC Coverage Covenant Test (Trigger >= ${t.icTriggerPct.toFixed(2)}%)`,
        expectedValue: t.icTriggerPct,
        actualValue: worstIc,
        variance: cushion,
        unit: "PCT",
        status: breached ? "FAIL" : thin ? "WARNING" : "PASS",
        detail: breached
          ? `IC TEST BREACH: ${t.trancheLabel} IC Ratio ${worstIc.toFixed(2)}% falls below Trigger ${t.icTriggerPct.toFixed(2)}% (${cushion.toFixed(2)}% deficit) — Senior tranche paydown triggered!`
          : thin
            ? `THIN IC CUSHION: ${t.trancheLabel} IC Ratio ${worstIc.toFixed(2)}% exceeds Trigger ${t.icTriggerPct.toFixed(2)}% by only +${cushion.toFixed(2)}%.`
            : `${t.trancheLabel} IC Ratio ${worstIc.toFixed(2)}% passes Trigger ${t.icTriggerPct.toFixed(2)}% (+${cushion.toFixed(2)}% cushion).`,
        refs: [t.refs?.icRatioPct, t.refs?.icTriggerPct].filter((r): r is CloCellRef => Boolean(r)),
      });
    }
  }

  // RT133-04: Summary-Level IC Coverage Covenant Tests (Senior A/B, Mezz C/D, Junior E/BB)
  const summaryIcPairs: Array<[ExtractedItem | undefined, ExtractedItem | undefined, string]> = [
    [f.seniorIcRatioPct, f.seniorIcTriggerPct, "Senior (Class A/B) IC Coverage Test"],
    [f.mezzIcRatioPct, f.mezzIcTriggerPct, "Mezzanine (Class C/D) IC Coverage Test"],
    [f.juniorIcRatioPct, f.juniorIcTriggerPct, "Junior (Class E / BB) IC Coverage Test"],
  ];
  for (const [ratioItem, trigItem, title] of summaryIcPairs) {
    if (ratioItem && trigItem) {
      const cushion = ratioItem.value - trigItem.value;
      const breached = cushion < -1e-6;
      const thin = !breached && cushion < 5.0;
      if (breached) anyIcBreach = true;
      pushCheck({
        kind: "CLO_IC_WATERFALL",
        sheetName: ratioItem.ref.sheet,
        category: "Interest Waterfall & IC Tests",
        title: `${title} (Trigger >= ${trigItem.value.toFixed(2)}%)`,
        expectedValue: trigItem.value,
        actualValue: ratioItem.value,
        variance: cushion,
        unit: "PCT",
        status: breached ? "FAIL" : thin ? "WARNING" : "PASS",
        detail: breached
          ? `IC TEST BREACH: ${title} at ${ratioItem.value.toFixed(2)}% falls below ${trigItem.value.toFixed(2)}% trigger (${cushion.toFixed(2)}% deficit) — Senior tranche paydown triggered!`
          : thin
            ? `Thin cushion on ${title}: ${ratioItem.value.toFixed(2)}% vs ${trigItem.value.toFixed(2)}% (+${cushion.toFixed(2)}%).`
            : `${title} passes at ${ratioItem.value.toFixed(2)}% vs ${trigItem.value.toFixed(2)}% trigger (+${cushion.toFixed(2)}% cushion).`,
        refs: [ratioItem.ref, trigItem.ref],
      });
    }
  }

  // Residual Equity Cash Distribution Waterfall Proof (ZERO Leakage!)
  const intDiversion = f.interestDiversionAmount !== undefined ? Math.max(0, f.interestDiversionAmount.value) : 0;
  const computedResidualEq =
    effectiveNetIntAvail !== undefined && effectiveRatedInt !== undefined
      ? effectiveNetIntAvail - effectiveRatedInt - subMgmtMag - incentiveMgmtMag - intDiversion
      : f.residualEquityDist?.value;
  const effectiveResidualEq = f.residualEquityDist?.value ?? computedResidualEq;

  if (effectiveNetIntAvail !== undefined && effectiveRatedInt !== undefined && f.residualEquityDist !== undefined) {
    const expEqDist = Math.max(0, effectiveNetIntAvail - effectiveRatedInt - subMgmtMag - incentiveMgmtMag - intDiversion);
    const diff = f.residualEquityDist.value - expEqDist;
    const pass = Math.abs(diff) <= moneyTol && f.residualEquityDist.value >= -1e-6;
    pushCheck({
      kind: "CLO_IC_WATERFALL",
      sheetName: f.residualEquityDist.ref.sheet,
      category: "Interest Waterfall & IC Tests",
      title: "Residual CLO Equity Distribution Waterfall Footing (ZERO Leakage)",
      expectedValue: expEqDist,
      actualValue: f.residualEquityDist.value,
      variance: diff,
      unit: "MONEY",
      status: pass ? "PASS" : "FAIL",
      detail: pass
        ? `Residual Equity Distribution ${formatCloMoney(f.residualEquityDist.value, currency)} foots exactly to Net Interest (${formatCloMoney(effectiveNetIntAvail, currency)}) − Rated Interest (${formatCloMoney(effectiveRatedInt, currency)}) − Sub Mgmt Fee (${formatCloMoney(subMgmtMag, currency)})${incentiveMgmtMag > 0 ? ` − Incentive Fee (${formatCloMoney(incentiveMgmtMag, currency)})` : ""}${intDiversion > 0 ? ` − Diversion (${formatCloMoney(intDiversion, currency)})` : ""}.`
        : `Residual Equity Distribution ${formatCloMoney(f.residualEquityDist.value, currency)} leaks ${formatCloMoney(diff, currency)} vs Waterfall Residual (${formatCloMoney(expEqDist, currency)}).`,
      refs: [
        f.netInterestAvailable?.ref,
        f.totalRatedTrancheInterest?.ref,
        f.subordinatedMgmtFee?.ref,
        f.incentiveMgmtFee?.ref,
        f.interestDiversionAmount?.ref,
        f.residualEquityDist.ref,
      ].filter((r): r is CloCellRef => Boolean(r)),
    });
  }

  // CRITICAL INDENTURE GATE: Equity CANNOT receive distributions while ANY OC or IC Coverage Test is in BREACH!
  let equityPaidDuringBreach = false;
  if ((anyOcBreach || anyIcBreach) && effectiveResidualEq !== undefined && effectiveResidualEq > moneyTol) {
    equityPaidDuringBreach = true;
    pushCheck({
      kind: "CLO_IC_WATERFALL",
      sheetName: f.residualEquityDist?.ref.sheet ?? primarySheetName,
      category: "Indenture Priority-of-Payments Gate",
      title: "CRITICAL INDENTURE VIOLATION: Equity Paid During Active OC/IC Test Breach",
      expectedValue: 0,
      actualValue: effectiveResidualEq,
      variance: effectiveResidualEq,
      unit: "MONEY",
      status: "FAIL",
      detail: `Model distributes ${formatCloMoney(effectiveResidualEq, currency)} to Subordinated Notes (CLO Equity) while an OC/IC Coverage Test is in BREACH! Under CLO Indenture Priority of Payments, 100% of excess interest must divert to pay down Senior Notes until tests cure.`,
      refs: f.residualEquityDist ? [f.residualEquityDist.ref] : [],
    });
  }

  // Annualized Equity Cash-on-Cash Distribution Yield (%)
  let effectiveAnnEqYield = f.annualizedEquityCashYieldPct?.value;
  if (effectiveResidualEq !== undefined && effectiveResidualEq >= 0 && effectiveSubNotes !== undefined && effectiveSubNotes > 0) {
    const compYield = ((effectiveResidualEq * periodsPerYear) / effectiveSubNotes) * 100;
    if (f.annualizedEquityCashYieldPct !== undefined) {
      const diff = f.annualizedEquityCashYieldPct.value - compYield;
      const pass = Math.abs(diff) <= 0.15;
      pushCheck({
        kind: "CLO_IC_WATERFALL",
        sheetName: f.annualizedEquityCashYieldPct.ref.sheet,
        category: "CLO Equity Returns",
        title: `Annualized CLO Equity Cash-on-Cash Yield (%) (${periodsPerYear}×/yr)`,
        expectedValue: compYield,
        actualValue: f.annualizedEquityCashYieldPct.value,
        variance: diff,
        unit: "PCT",
        status: pass ? "PASS" : "FAIL",
        detail: pass
          ? `Annualized Equity Cash-on-Cash Yield ${f.annualizedEquityCashYieldPct.value.toFixed(2)}% reconciles to (${formatCloMoney(effectiveResidualEq, currency)} × ${periodsPerYear}) / ${formatCloMoney(effectiveSubNotes, currency)} = ${compYield.toFixed(2)}%.`
          : `Reported Annualized Equity Yield ${f.annualizedEquityCashYieldPct.value.toFixed(2)}% differs from computed ${compYield.toFixed(2)}% (Δ ${diff.toFixed(2)}%).`,
        refs: [
          f.annualizedEquityCashYieldPct.ref,
          ...(f.residualEquityDist ? [f.residualEquityDist.ref] : []),
          ...(f.subordinatedNotesPar ? [f.subordinatedNotesPar.ref] : []),
        ],
      });
    } else {
      effectiveAnnEqYield = compYield;
    }
  }

  // RT133-15: Equity Tranche IRR Domain Validation!
  if (f.equityIrrPct !== undefined) {
    const irr = f.equityIrrPct.value;
    const invalidIrr = !Number.isFinite(irr) || irr < -100;
    const extremeIrr = !invalidIrr && irr > 100;
    pushCheck({
      kind: "CLO_IC_WATERFALL",
      sheetName: f.equityIrrPct.ref.sheet,
      category: "CLO Equity Returns",
      title: "CLO Equity Tranche IRR Domain & Plausibility Check",
      expectedValue: 15,
      actualValue: irr,
      variance: irr - 15,
      unit: "PCT",
      status: invalidIrr ? "FAIL" : extremeIrr ? "WARNING" : "PASS",
      detail: invalidIrr
        ? `CLO Equity Tranche IRR (${irr.toFixed(2)}%) is below -100% — mathematically impossible for limited-liability subordinated notes.`
        : extremeIrr
          ? `CLO Equity Tranche IRR (${irr.toFixed(2)}%) exceeds 100% — verify cash-flow timing, reinvestment period, and terminal liquidation assumptions.`
          : `CLO Equity Tranche IRR is ${irr.toFixed(2)}% (within institutional CLO equity distribution bounds).`,
      refs: [f.equityIrrPct.ref],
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
      metrics: { currency, periodsPerYear, cloScore: 0, cloGrade: "F" },
      trancheSchedule,
      checks: [],
      warnings: [...warnings, "CLO fields detected, but insufficient paired data to execute deterministic OC/IC or waterfall checks."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CloAuditReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let cloScore = Math.max(0, Math.min(100, Math.round(100 - failCount * 16 - warningCount * 5)));
  if (allEvalErrors.length > 0 || anyOcBreach || anyIcBreach || equityPaidDuringBreach) {
    cloScore = Math.min(cloScore, 40);
  }
  const cloGrade = clampGrade(cloScore);

  const metrics: CloMetrics = {
    currency,
    performingLoanPar: f.performingLoanPar?.value,
    principalCash: f.principalCash?.value,
    grossCollateralPar: computedGrossPar,
    cccPar: f.cccPar?.value,
    cccBucketPct: effectiveCccPct,
    cccExcessHaircut: cccHaircutMag,
    defaultedHaircut: defHaircutMag,
    discountHaircut: discHaircutMag,
    acpa: effectiveAcpa,
    targetPar: f.targetPar?.value,
    parBuildBurn: effectiveParBuild,
    wasBps: f.wasBps?.value,
    warf: f.warf?.value,
    walYears: f.walYears?.value,
    diversityScore: f.diversityScore?.value,
    totalRatedDebt: effectiveRatedDebt,
    subordinatedNotesPar: effectiveSubNotes,
    totalCapitalStructure: effectiveTotalCap,
    equityCushionPct: effectiveEquityCushionPct,
    classAOcRatioPct: f.classAOcRatioPct?.value,
    classAOcTriggerPct: f.classAOcTriggerPct?.value,
    seniorOcRatioPct: f.seniorOcRatioPct?.value ?? f.classAOcRatioPct?.value ?? derivedSeniorOc,
    seniorOcTriggerPct: f.seniorOcTriggerPct?.value ?? f.classAOcTriggerPct?.value ?? derivedSeniorOcTrig,
    mezzOcRatioPct: f.mezzOcRatioPct?.value,
    mezzOcTriggerPct: f.mezzOcTriggerPct?.value,
    juniorOcRatioPct: f.juniorOcRatioPct?.value ?? derivedJuniorOc,
    juniorOcTriggerPct: f.juniorOcTriggerPct?.value ?? derivedJuniorOcTrig,
    reinvestmentOcRatioPct: f.reinvestmentOcRatioPct?.value,
    reinvestmentOcTriggerPct: f.reinvestmentOcTriggerPct?.value,
    grossInterestProceeds: f.grossInterestProceeds?.value,
    trusteeAdminFees: f.trusteeAdminFees !== undefined ? trusteeFeeMag : undefined,
    seniorMgmtFee: f.seniorMgmtFee !== undefined ? seniorMgmtMag : undefined,
    netInterestAvailable: effectiveNetIntAvail,
    totalRatedTrancheInterest: effectiveRatedInt,
    subordinatedMgmtFee: f.subordinatedMgmtFee !== undefined ? subMgmtMag : undefined,
    incentiveMgmtFee: f.incentiveMgmtFee !== undefined ? incentiveMgmtMag : undefined,
    interestDiversionAmount: f.interestDiversionAmount?.value,
    seniorIcRatioPct: f.seniorIcRatioPct?.value,
    seniorIcTriggerPct: f.seniorIcTriggerPct?.value,
    mezzIcRatioPct: f.mezzIcRatioPct?.value,
    mezzIcTriggerPct: f.mezzIcTriggerPct?.value,
    juniorIcRatioPct: f.juniorIcRatioPct?.value,
    juniorIcTriggerPct: f.juniorIcTriggerPct?.value,
    residualEquityDist: effectiveResidualEq,
    annualizedEquityCashYieldPct: effectiveAnnEqYield,
    equityIrrPct: f.equityIrrPct?.value,
    periodsPerYear,
    cloScore,
    cloGrade,
  };

  return {
    version: CROSSFOOT_VERSION,
    evaluatedAtIso,
    sourceName,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics,
    trancheSchedule,
    checks,
    warnings,
  };
}

export function renderCloSecuritizationMarkdown(
  report: CloAuditReport,
  engagement?: EngagementMetadata,
): string {
  // RT133-18: Strip control/bidi chars and escape `[` `]` as well as markdown formatting chars!
  const esc = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\r\n\u2028\u2029]+/g, " ")
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/[`*_~<>[\]]/g, "\\$&");

  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fmtM = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? formatCloMoney(v, ccy) : "—");
  const fmtP = (v: number | undefined) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fmtCheckVal = (v: number | undefined, unit: CloAuditCheck["unit"], c: string) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "BPS") return `${v.toFixed(1)} bps`;
    if (unit === "YEARS") return `${v.toFixed(2)} yrs`;
    if (unit === "SCORE") return v.toFixed(0);
    return formatCloMoney(v, c);
  };

  const lines: string[] = [
    `# Crossfoot Institutional CLO & Securitization OC/IC Audit Memo`,
    ``,
    `- **Engine Version:** v${esc(report.version)}`,
    `- **Source:** ${esc(report.sourceName)}`,
    ...(engagement?.clientName ? [`- **CLO Manager / Deal:** ${esc(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Payment / Determination Date:** ${esc(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${esc(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${esc(engagement.reviewer)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** — CLO Integrity Score **${m.cloScore}/100 (${m.cloGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    ``,
    `## Key Collateral, OC/IC & Equity Waterfall Metrics (${esc(ccy)})`,
    ``,
    `| Metric | Value |`,
    `| --- | --- |`,
    `| Adjusted Collateral Principal Amount (ACPA) | ${fmtM(m.acpa)}${m.parBuildBurn !== undefined && Number.isFinite(m.parBuildBurn) ? ` (Par Build/Burn: ${fmtM(m.parBuildBurn)})` : ""} |`,
    `| Haircuts (CCC / Defaulted / Discount) | ${fmtM(m.cccExcessHaircut)} / ${fmtM(m.defaultedHaircut)} / ${fmtM(m.discountHaircut)} |`,
    `| Total Capital Structure (Rated Debt / Equity) | ${fmtM(m.totalCapitalStructure)} (${fmtM(m.totalRatedDebt)} / ${fmtM(m.subordinatedNotesPar)}) |`,
    `| CCC / Caa Bucket (%) | ${fmtP(m.cccBucketPct)} |`,
    `| Collateral Quality (WAS / WARF / WAL / Diversity) | ${m.wasBps !== undefined && Number.isFinite(m.wasBps) ? `${m.wasBps.toFixed(1)} bps` : "—"} / ${m.warf !== undefined && Number.isFinite(m.warf) ? m.warf.toFixed(0) : "—"} / ${m.walYears !== undefined && Number.isFinite(m.walYears) ? `${m.walYears.toFixed(2)} yrs` : "—"} / ${m.diversityScore !== undefined && Number.isFinite(m.diversityScore) ? m.diversityScore.toFixed(1) : "—"} |`,
    `| Senior / Junior / Reinvestment OC Ratio (%) | ${fmtP(m.seniorOcRatioPct)} / ${fmtP(m.juniorOcRatioPct)} / ${fmtP(m.reinvestmentOcRatioPct)} |`,
    `| Net Interest Available | ${fmtM(m.netInterestAvailable)} |`,
    `| Residual CLO Equity Distribution | ${fmtM(m.residualEquityDist)} (Ann. Yield ${fmtP(m.annualizedEquityCashYieldPct)}${m.equityIrrPct !== undefined && Number.isFinite(m.equityIrrPct) ? ` · Equity IRR ${fmtP(m.equityIrrPct)}` : ""}) |`,
    ``,
  ];

  if (report.trancheSchedule.length > 0) {
    lines.push(
      `## Tranche Capital Structure & OC/IC Coverage Schedule`,
      ``,
      `| Tranche | Par Balance | % Cap | Spread | Interest Due | OC Ratio | OC Trigger | IC Ratio | IC Trigger |`,
      `| --- | --- | --- | --- | --- | --- | --- | --- | --- |`,
    );
    for (const t of report.trancheSchedule) {
      lines.push(
        `| ${esc(t.trancheLabel)} | ${fmtM(t.parBalance)} | ${fmtP(t.pctOfCapStruct)} | ${t.spreadBps !== undefined && Number.isFinite(t.spreadBps) ? `${t.spreadBps.toFixed(0)} bps` : "—"} | ${fmtM(t.interestDue)} | ${fmtP(t.ocRatioPct)} | ${fmtP(t.ocTriggerPct)} | ${fmtP(t.icRatioPct)} | ${fmtP(t.icTriggerPct)} |`,
      );
    }
    lines.push(``);
  }

  lines.push(
    `## Deterministic Audit Proofs (${report.checks.length} Checks)`,
    ``,
    `| ID | Category | Proof | Expected | Actual | Status | Cells |`,
    `| --- | --- | --- | --- | --- | --- | --- |`,
  );
  for (const c of report.checks) {
    const refs = Array.from(new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? r.sheet : `${r.sheet}!${r.address}`)))).join(", ") || "—";
    lines.push(
      `| ${esc(c.id)} | ${esc(c.category)} | ${esc(c.title)} | ${esc(fmtCheckVal(c.expectedValue, c.unit, c.currency))} | ${esc(fmtCheckVal(c.actualValue, c.unit, c.currency))} | **${c.status}** | ${esc(refs)} |`,
    );
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings & Scope Notes`, ``);
    for (const w of report.warnings) {
      lines.push(`- ${esc(w)}`);
    }
  }

  return lines.join("\n") + "\n";
}
