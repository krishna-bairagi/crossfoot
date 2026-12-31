/**
 * Crossfoot v15.0.0 — LANDMARK Enterprise Platform Super-Engine #28 (1,630 CANONICAL FUNCTIONS!):
 * Institutional Structured Credit — CMBS & RMBS Tranche Prepayment (CPR / PSA / SMM),
 * CDR / Loss Severity Waterfall, Subordination Credit Enhancement & Breakeven Default Engine
 *
 * Deterministic, zero-upload verification of CMBS/RMBS Remittance Reports, Agency/Non-QM MBS Deal Models,
 * Conduit/SASB Commercial Mortgage Securitizations & Tranche Cash-Flow Waterfalls:
 *  1. Prepayment Speed & Pool Roll-Forward Proofs (CPR / PSA / SMM):
 *     SMM (%) = (1 − (1 − CPR/100)^(1/12)) × 100;
 *     PSA Ramp Proof: CPR (%) = (PSA/100) × min(WALA, 30) × 0.2%;
 *     Monthly Unscheduled Prepayment = (Beginning Pool − Scheduled Principal) × (SMM/100);
 *     Ending Pool Balance = Beginning Pool − Scheduled Principal − Prepayments − Liquidated Defaults;
 *     Pool Factor = Current/Ending Pool Balance / Original Pool Balance (bounds [0, 1])
 *  2. Default, Loss Severity & Cumulative Loss Waterfall (CDR / MDR / LGD):
 *     MDR (%) = (1 − (1 − CDR/100)^(1/12)) × 100;
 *     Loss Severity (LGD %) = 100% − Recovery Rate %;
 *     Monthly Realized Loss = Monthly Defaults × (Loss Severity / 100);
 *     Cumulative Net Loss (%) = Cumulative Realized Losses / Original Pool Balance × 100;
 *     60+ Day Delinquency / Special Servicing Rate Cap (Watch > maxDelinqPct [5%], FAIL > 12%)
 *  3. Collateral Quality, Excess Spread & CMBS Credit Metrics (DSCR / LTV / Debt Yield):
 *     Net WAC (%) = Gross WAC − Servicing Fee Rate − Trustee/Admin Fee Rate;
 *     Excess Spread (%) = Net WAC − Weighted Average Bond Coupon (Watch < 0%, FAIL < -0.50%);
 *     CMBS Debt Yield (%) = Pool NOI / Current Pool Balance × 100 (Watch < minDebtYieldPct [8%], FAIL < 6%);
 *     Pool WA DSCR Floor (Watch < minDscr [1.25x], CRITICAL FAIL < 1.00x);
 *     Pool WA LTV Cap (Watch > maxLtvPct [75%], FAIL > 90%)
 *  4. Subordination Credit Enhancement (CE) & Breakeven Default Analysis:
 *     Total Credit Enhancement (%) = Subordination (%) + Overcollateralization (%) + Reserve Account (%);
 *     Breakeven Cumulative Default (%) = Credit Enhancement (%) / (Loss Severity / 100);
 *     Senior Credit Enhancement Floor (Watch < minSeniorCePct [15%], CRITICAL FAIL < 5%)
 *  5. Multi-Tranche CMBS / RMBS Capital Stack Schedule (XLSX & PDF):
 *     Separates P&I Tranches from Interest-Only (IO) Notional Classes (zero IO double-counting!),
 *     Per-Tranche Pool Factor Proof (Current / Original), Duplicate Tranche Guard,
 *     Strict Reverse-Sequential Subordination Proof (Junior Balances / Total P&I Pool),
 *     CRITICAL Reverse-Sequential Loss Allocation Guard (no senior write-down while junior tranches have positive balance!),
 *     Total P&I Balances & Weighted-Average Coupon Footings to Summary Metrics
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

export interface CmbsCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type CmbsCheckKind =
  | "CMBS_EVAL_ERROR"
  | "CMBS_PREPAY_POOL"
  | "CMBS_DEFAULT_CREDIT"
  | "CMBS_TRANCHE_WATERFALL";

export interface CmbsAuditCheck {
  id: string;
  kind: CmbsCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULT" | "YRS" | "FACTOR";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: CmbsCellRef[];
}

export interface CmbsTrancheRow {
  trancheName: string;
  row: number;
  rating?: string;
  isIoClass: boolean;
  originalBalance?: number;
  currentBalance?: number;
  poolFactor?: number;
  couponPct?: number;
  subordinationPct?: number;
  walYrs?: number;
  realizedLoss?: number;
  refs?: Partial<
    Record<"originalBalance" | "currentBalance" | "poolFactor" | "couponPct" | "subordinationPct" | "walYrs" | "realizedLoss", CmbsCellRef>
  >;
}

export interface CmbsRmbsMetrics {
  currency: string;
  // Pool & Prepayment
  originalPoolBalance?: number;
  beginningPoolBalance?: number;
  scheduledPrincipal?: number;
  unscheduledPrepayments?: number;
  liquidatedDefaults?: number;
  endingPoolBalance?: number;
  poolFactor?: number;
  cprPct?: number;
  smmPct?: number;
  psaSpeed?: number;
  walaMonths?: number;
  wamMonths?: number;
  // Default, Loss Severity & Credit
  cdrPct?: number;
  mdrPct?: number;
  lossSeverityPct?: number;
  recoveryRatePct?: number;
  monthlyRealizedLoss?: number;
  cumulativeRealizedLoss?: number;
  cumulativeLossPct?: number;
  delinquency60PlusPct?: number;
  // Collateral Quality & Excess Spread
  grossWacPct?: number;
  servicingFeePct?: number;
  trusteeFeePct?: number;
  netWacPct?: number;
  waBondCouponPct?: number;
  excessSpreadPct?: number;
  poolNoi?: number;
  debtYieldPct?: number;
  waDscrX?: number;
  waLtvPct?: number;
  // Credit Enhancement & Breakeven
  subordinationPct?: number;
  ocPct?: number;
  reserveAcctPct?: number;
  totalCreditEnhancementPct?: number;
  breakevenDefaultPct?: number;
  // Tranche Aggregates (P&I only, excluding IO notional!)
  trancheCount: number;
  piTrancheCount: number;
  ioTrancheCount: number;
  trancheTotalOrigBal?: number;
  trancheTotalCurrBal?: number;
  trancheWaCouponPct?: number;
  trancheWaWalYrs?: number;
  cmbsScore: number;
  cmbsGrade: "A+" | "A" | "B+" | "B" | "C" | "D" | "F";
}

export interface CmbsRmbsAuditOptions {
  minDscr?: number; // Default 1.25x (CRITICAL FAIL < 1.00x)
  maxLtvPct?: number; // Default 75% (FAIL > 90%)
  minDebtYieldPct?: number; // Default 8.0% (FAIL < 6.0%)
  maxDelinqPct?: number; // Default 5.0% (FAIL > 12.0%)
  minSeniorCePct?: number; // Default 15.0% (CRITICAL FAIL < 5.0%)
  currency?: string;
  materiality?: number;
}

export interface CmbsRmbsAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "none";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: CmbsRmbsMetrics;
  checks: CmbsAuditCheck[];
  tranches: CmbsTrancheRow[];
  warnings: string[];
}

type FieldKey =
  | "originalPoolBalance"
  | "beginningPoolBalance"
  | "scheduledPrincipal"
  | "unscheduledPrepayments"
  | "liquidatedDefaults"
  | "endingPoolBalance"
  | "poolFactor"
  | "cprPct"
  | "smmPct"
  | "psaSpeed"
  | "walaMonths"
  | "wamMonths"
  | "cdrPct"
  | "mdrPct"
  | "lossSeverityPct"
  | "recoveryRatePct"
  | "monthlyRealizedLoss"
  | "cumulativeRealizedLoss"
  | "cumulativeLossPct"
  | "delinquency60PlusPct"
  | "grossWacPct"
  | "servicingFeePct"
  | "trusteeFeePct"
  | "netWacPct"
  | "waBondCouponPct"
  | "excessSpreadPct"
  | "poolNoi"
  | "debtYieldPct"
  | "waDscrX"
  | "waLtvPct"
  | "subordinationPct"
  | "ocPct"
  | "reserveAcctPct"
  | "totalCreditEnhancementPct"
  | "breakevenDefaultPct";

interface ExtractedField {
  value: number;
  ref: CmbsCellRef;
  score: number;
}

const KNOWN_ISO_CCY_SRC =
  "(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|INR|KRW|BRL|MXN|TWD|SEK|NOK|DKK|ZAR|PLN|AED|SAR|NZD)";

const EXPLICIT_CMBS_SHEET_RE =
  /(?:^|[\s_\-/])(?:cmbs|rmbs|mbs|abs|remit(?:tance)?|prepay(?:ment)?|waterfall|tranche(?:s)?|collateral|securitiz(?:ation|ed)|conduit|sasb|mortgage[\s_-]*pool)(?:$|[\s_\-/])/i;

const STRONG_CMBS_ANCHORS = new Set<FieldKey>([
  "cprPct",
  "smmPct",
  "psaSpeed",
  "cdrPct",
  "mdrPct",
  "lossSeverityPct",
  "grossWacPct",
  "netWacPct",
  "excessSpreadPct",
  "subordinationPct",
  "totalCreditEnhancementPct",
  "breakevenDefaultPct",
  "poolFactor",
  "delinquency60PlusPct",
  "originalPoolBalance",
  "endingPoolBalance",
]);

const PCT_FIELDS = new Set<FieldKey>([
  "cprPct",
  "smmPct",
  "cdrPct",
  "mdrPct",
  "lossSeverityPct",
  "recoveryRatePct",
  "cumulativeLossPct",
  "delinquency60PlusPct",
  "grossWacPct",
  "servicingFeePct",
  "trusteeFeePct",
  "netWacPct",
  "waBondCouponPct",
  "excessSpreadPct",
  "debtYieldPct",
  "waLtvPct",
  "subordinationPct",
  "ocPct",
  "reserveAcctPct",
  "totalCreditEnhancementPct",
  "breakevenDefaultPct",
]);

const SCALAR_NON_MONEY_FIELDS = new Set<FieldKey>([
  ...PCT_FIELDS,
  "poolFactor",
  "psaSpeed",
  "walaMonths",
  "wamMonths",
  "waDscrX",
]);

function detectCurrencyFromText(text: string): string | undefined {
  const s = text.trim();
  if (!s) return undefined;
  if (/(?:US\$|\bUSD\b)/i.test(s)) return "USD";
  if (/(?:€|\bEUR\b)/i.test(s)) return "EUR";
  if (/(?:£|\bGBP\b)/i.test(s)) return "GBP";
  if (/(?:CHF|\bCHF\b)/i.test(s)) return "CHF";
  if (/(?:C\$|\bCAD\b)/i.test(s)) return "CAD";
  if (/(?:A\$|\bAUD\b)/i.test(s)) return "AUD";
  if (/(?:¥|\bJPY\b)/i.test(s)) return "JPY";
  if (/\$/.test(s)) return "USD";
  return undefined;
}

function detectCmbsBannerScale(text: string): { multiplier: number; currency?: string } {
  const s = text.trim();
  if (!s) return { multiplier: 1 };
  const ccy = detectCurrencyFromText(s);
  const scaleBig = detectScaleBanner(s);
  if (scaleBig > 1n) return { multiplier: Number(scaleBig), currency: ccy };
  const lower = s.toLowerCase();
  if (/\(\s*(?:[$€£¥]|usd|eur|gbp|chf|cad|aud)?\s*(?:in\s+)?(?:trillions?|tn|t)\s*\)|\bin\s+(?:[$€£¥]|usd|eur|gbp)?\s*trillions?\b/i.test(lower)) {
    return { multiplier: 1_000_000_000_000, currency: ccy };
  }
  if (/\(\s*(?:[$€£¥]|usd|eur|gbp|chf|cad|aud)?\s*(?:in\s+)?(?:billions?|bn|b)\s*\)|\bin\s+(?:[$€£¥]|usd|eur|gbp)?\s*billions?\b/i.test(lower)) {
    return { multiplier: 1_000_000_000, currency: ccy };
  }
  if (/\(\s*(?:[$€£¥]|usd|eur|gbp|chf|cad|aud)?\s*(?:in\s+)?(?:millions?|mm|mn|m)\s*\)|\bin\s+(?:[$€£¥]|usd|eur|gbp)?\s*(?:millions?|mm)\b/i.test(lower)) {
    return { multiplier: 1_000_000, currency: ccy };
  }
  if (/\(\s*(?:[$€£¥]|usd|eur|gbp|chf|cad|aud)?\s*(?:in\s+)?(?:thousands?|000'?s?|k)\s*\)|\bin\s+(?:[$€£¥]|usd|eur|gbp)?\s*(?:thousands?|000'?s?)\b/i.test(lower)) {
    return { multiplier: 1_000, currency: ccy };
  }
  return { multiplier: 1, currency: ccy };
}

function detectInlineScale(label: string): number {
  const s = label.toLowerCase();
  if (new RegExp(`\\(\\s*(?:[$€£¥]|${KNOWN_ISO_CCY_SRC})?\\s*(?:tn|t|trillions?)\\s*\\)`, "i").test(s)) return 1_000_000_000_000;
  if (new RegExp(`\\(\\s*(?:[$€£¥]|${KNOWN_ISO_CCY_SRC})?\\s*(?:bn|b|billions?)\\s*\\)`, "i").test(s)) return 1_000_000_000;
  if (new RegExp(`\\(\\s*(?:[$€£¥]|${KNOWN_ISO_CCY_SRC})?\\s*(?:mm|mn|m|millions?)\\s*\\)`, "i").test(s)) return 1_000_000;
  if (new RegExp(`\\(\\s*(?:[$€£¥]|${KNOWN_ISO_CCY_SRC})?\\s*(?:k|000'?s?|thousands?)\\s*\\)`, "i").test(s)) return 1_000;
  return 0;
}

export function formatCmbsMoney(v: number, ccy: string): string {
  const sym = ccy === "EUR" ? "€" : ccy === "GBP" ? "£" : ccy === "JPY" ? "¥" : ccy === "CHF" ? "CHF " : "$";
  const sign = v < 0 ? "-" : "";
  const a = Math.abs(v);
  if (a >= 1_000_000_000) return `${sign}${sym}${(a / 1_000_000_000).toFixed(2)}B`;
  if (a >= 1_000_000) return `${sign}${sym}${(a / 1_000_000).toFixed(2)}M`;
  if (a >= 1_000) return `${sign}${sym}${(a / 1_000).toFixed(1)}K`;
  return `${sign}${sym}${a.toFixed(0)}`;
}

function formatCmbsVal(v: number | undefined, unit: CmbsAuditCheck["unit"], ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  if (unit === "MONEY") return formatCmbsMoney(v, ccy);
  if (unit === "PCT") return `${v.toFixed(3)}%`;
  if (unit === "MULT") return `${v.toFixed(2)}x`;
  if (unit === "FACTOR") return v.toFixed(4);
  return `${v.toFixed(2)} yrs`;
}

function getCellValue(cell: XlsxCellModel): number | string | boolean | null | undefined {
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

function getCellError(cell: XlsxCellModel): string | undefined {
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#EVAL_ERROR";
  const v = getCellValue(cell);
  if (typeof v === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!)$/i.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return undefined;
}

function parseInlineNumericValue(raw: string): { value: number; isPct: boolean; isBps: boolean; ccy?: string } | undefined {
  const s = raw.replace(/\u00a0/g, " ").trim();
  if (!s || /^[-–—]+$/.test(s) || /^(?:n\/a|na|nm|tbd|none)$/i.test(s)) return undefined;
  const ccy = detectCurrencyFromText(s);
  const isPct = /%/.test(s);
  const isBps = /\bbps?\b/i.test(s);
  const isParenNeg = /^\(.*\)$/.test(s);
  let clean = s
    .replace(/[()]/g, "")
    .replace(/[%$,€£¥]/g, "")
    .replace(/\b(?:bps?|yrs?|years?|mos?|months?|psa|cpr|cdr|x)\b|×/gi, "")
    .trim();
  clean = clean.replace(new RegExp(`\\b${KNOWN_ISO_CCY_SRC}\\b`, "gi"), "").trim();
  let mult = 1;
  const suf = /^([+-]?\d[\d,]*(?:\.\d+)?)\s*(T|B|Bn|MM|Mn|M|K)?$/i.exec(clean);
  if (!suf) return undefined;
  const num = Number(suf[1]!.replace(/,/g, ""));
  if (!Number.isFinite(num)) return undefined;
  const tag = suf[2]?.toUpperCase();
  if (tag === "T") mult = 1_000_000_000_000;
  else if (tag === "B" || tag === "BN") mult = 1_000_000_000;
  else if (tag === "M" || tag === "MM" || tag === "MN") mult = 1_000_000;
  else if (tag === "K") mult = 1_000;
  const signed = isParenNeg ? -Math.abs(num) : num;
  return { value: signed * mult, isPct, isBps, ccy };
}

function getNumericCell(cell: XlsxCellModel): { value: number; isPctFormat: boolean; isBpsFormat: boolean } | null {
  if (cell.isDateFmt || cell.isZeroDash) return null;
  const v = getCellValue(cell);
  if (typeof v === "number" && Number.isFinite(v)) {
    const isPctFormat = Boolean(cell.isPercentFmt || (cell.numFmt && /%/.test(cell.numFmt)));
    const isBpsFormat = Boolean(cell.isBpsFmt || (cell.numFmt && /bps/i.test(cell.numFmt)));
    return { value: v, isPctFormat, isBpsFormat };
  }
  if (typeof v === "string") {
    const p = parseInlineNumericValue(v);
    if (p) return { value: p.value, isPctFormat: p.isPct, isBpsFormat: p.isBps };
  }
  return null;
}

function normalizePctValue(
  rawVal: number,
  isPctFormat: boolean,
  isBpsLabel: boolean,
  rawStr?: string,
  isBpsFormat?: boolean,
): number {
  const hasExplicitPctStr = Boolean(rawStr && /%/.test(rawStr));
  if (hasExplicitPctStr) return rawVal;
  if (isPctFormat) return rawVal * 100;
  if (isBpsLabel || isBpsFormat) return rawVal / 100;
  return rawVal;
}

function classifyCmbsLabel(label: string): { key: FieldKey; priority: number; isBpsLabel: boolean } | null {
  const raw = label.replace(/\s+/g, " ").trim();
  if (!raw || raw.length > 135) return null;
  const s = raw.toLowerCase();
  const isBpsLabel = /\bbps?\b|\bbasis\s*points?\b/i.test(s);
  const isPctHint = /%|\bpct\b|\bpercent\b|\brate\b|\bratio\b/i.test(s);
  // RT140-04: Expand monetary exclusion nouns so "Excess Spread Reserve", "Subordination Reserve", "Credit Enhancement Cash" never misclassify as % ratios!
  const isMoneyHint = new RegExp(
    `\\(\\s*(?:[$€£¥]|${KNOWN_ISO_CCY_SRC})\\s*(?:t|tn|b|bn|m|mm|mn|k)?\\s*\\)|\\b(?:dollars?|amount|balance|principal|notional|noi|reserve(?!\\s*(?:account|fund)\\s*(?:pct\\b|percent\\b|ratio\\b|%|\\(\\s*%\\s*\\)|enhancement\\b))|fund(?!\\s*(?:pct\\b|percent\\b|ratio\\b|%|\\(\\s*%\\s*\\)|enhancement\\b))|account(?!\\s*(?:pct\\b|percent\\b|ratio\\b|%|\\(\\s*%\\s*\\)|enhancement\\b))|cash(?:\\s*flow)?|deposit|proceeds|distribution|income|loss(?:es)?(?!\\s*(?:severity|given\\s*default|rate\\b|pct\\b|percent\\b|%|\\(\\s*%\\s*\\)))|write[\\s-]*down|shortfall|deficit|haircut|adjustment|facility|exposure|payment|charge|fee(?!\\s*rate)|impact)\\b`,
    "i",
  ).test(s);

  // Prepayment Speed & Pool Balances
  if (/\b(?:constant\s*prepayment\s*rate|\bcpr\b)\b/.test(s) && !isMoneyHint) {
    return { key: "cprPct", priority: 15, isBpsLabel };
  }
  if (/\b(?:single\s*monthly\s*mortality|\bsmm\b)\b/.test(s) && !isMoneyHint) {
    return { key: "smmPct", priority: 15, isBpsLabel };
  }
  if (/\b(?:psa\s*(?:prepayment\s*)?speed|psa\s*benchmark|prepayment\s*speed\s*\(\s*psa\s*\)|\bpsa\b)\b/.test(s) && !isMoneyHint) {
    return { key: "psaSpeed", priority: 14, isBpsLabel: false };
  }
  if (/\b(?:weighted[\s-]*average\s*loan\s*age|\bwala\b)\b/.test(s)) {
    return { key: "walaMonths", priority: 13, isBpsLabel: false };
  }
  if (/\b(?:weighted[\s-]*average\s*maturity|\bwam\b)\b/.test(s)) {
    return { key: "wamMonths", priority: 13, isBpsLabel: false };
  }
  if (/\b(?:pool\s*factor|current\s*pool\s*factor|collateral\s*factor)\b/.test(s) && !isMoneyHint) {
    return { key: "poolFactor", priority: 14, isBpsLabel: false };
  }
  if (/\boriginal\s*(?:pool|collateral|mortgage\s*pool|deal|cut[\s-]*off)\s*balance\b/.test(s) && !isPctHint) {
    return { key: "originalPoolBalance", priority: 14, isBpsLabel: false };
  }
  if (/\b(?:beginning|opening|prior[\s-]*period)\s*(?:pool|collateral|mortgage\s*pool)\s*balance\b/.test(s) && !isPctHint) {
    return { key: "beginningPoolBalance", priority: 14, isBpsLabel: false };
  }
  if (/\b(?:ending|current|closing)\s*(?:pool|collateral|mortgage\s*pool)\s*balance\b/.test(s) && !isPctHint) {
    return { key: "endingPoolBalance", priority: 14, isBpsLabel: false };
  }
  if (/\bscheduled\s*principal(?:\s*(?:amortization|paydown|payments?))?\b/.test(s) && !isPctHint) {
    return { key: "scheduledPrincipal", priority: 13, isBpsLabel: false };
  }
  if (/\b(?:unscheduled\s*prepayments?|monthly\s*prepayments?|voluntary\s*prepayments?|principal\s*prepayments?)\b/.test(s) && !isPctHint) {
    return { key: "unscheduledPrepayments", priority: 13, isBpsLabel: false };
  }
  if (/\b(?:liquidated\s*defaults?|monthly\s*(?:defaulted\s*principal|defaults?|liquidations?)|defaulted\s*principal)\b/.test(s) && !isPctHint) {
    return { key: "liquidatedDefaults", priority: 13, isBpsLabel: false };
  }

  // Default, Loss Severity & Cumulative Losses
  if (/\b(?:constant\s*default\s*rate|\bcdr\b)\b/.test(s) && !isMoneyHint) {
    return { key: "cdrPct", priority: 15, isBpsLabel };
  }
  if (/\b(?:monthly\s*default\s*rate|\bmdr\b)\b/.test(s) && !isMoneyHint) {
    return { key: "mdrPct", priority: 15, isBpsLabel };
  }
  if (/\b(?:loss\s*severity|loss\s*given\s*default|\blgd\b)\b/.test(s) && !isMoneyHint) {
    return { key: "lossSeverityPct", priority: 14, isBpsLabel };
  }
  if (/\b(?:collateral\s*|liquidation\s*)?recovery\s*rate\b/.test(s) && !isMoneyHint) {
    return { key: "recoveryRatePct", priority: 13, isBpsLabel };
  }
  if (/\b(?:monthly|period)\s*realized\s*loss(?:es)?\b/.test(s) && !isPctHint) {
    return { key: "monthlyRealizedLoss", priority: 13, isBpsLabel: false };
  }
  if (/\bcumulative\s*(?:net\s*|realized\s*)?loss(?:es)?\s*(?:rate\b|pct\b|percent\b|%|\(\s*%\s*\))/.test(s) && !isMoneyHint) {
    return { key: "cumulativeLossPct", priority: 14, isBpsLabel };
  }
  if (/\bcumulative\s*(?:net\s*|realized\s*)?loss(?:es)?\b/.test(s) && !isPctHint) {
    return { key: "cumulativeRealizedLoss", priority: 13, isBpsLabel: false };
  }
  if (/\b(?:60\+?\s*day\s*delinquen(?:cy|t)|delinquency\s*rate|special\s*servicing\s*(?:rate|transfer\s*rate|%))\b/.test(s) && !isMoneyHint) {
    return { key: "delinquency60PlusPct", priority: 14, isBpsLabel };
  }

  // Collateral Quality, WAC, Excess Spread & CMBS Metrics
  if (/\bgross\s*(?:wac|weighted[\s-]*average\s*coupon)\b/.test(s) && !isMoneyHint) {
    return { key: "grossWacPct", priority: 14, isBpsLabel };
  }
  if (/\b(?:master\s*)?servicing\s*fee(?:\s*rate)?\b/.test(s) && !isMoneyHint) {
    return { key: "servicingFeePct", priority: 13, isBpsLabel };
  }
  if (/\b(?:trustee|admin(?:istrative)?|operating\s*advisor)\s*fee(?:\s*rate)?\b/.test(s) && !isMoneyHint) {
    return { key: "trusteeFeePct", priority: 13, isBpsLabel };
  }
  if (/\bnet\s*(?:wac|pass[\s-]*through\s*rate|weighted[\s-]*average\s*coupon)\b/.test(s) && !isMoneyHint) {
    return { key: "netWacPct", priority: 14, isBpsLabel };
  }
  if (/\b(?:weighted[\s-]*average\s*(?:bond|tranche|note)\s*coupon|wa\s*(?:bond|tranche)\s*coupon)\b/.test(s) && !isMoneyHint) {
    return { key: "waBondCouponPct", priority: 14, isBpsLabel };
  }
  if (/\bexcess\s*spread\b/.test(s) && !isMoneyHint) {
    return { key: "excessSpreadPct", priority: 14, isBpsLabel };
  }
  if (/\b(?:pool|underwritten|uw|collateral|property)\s*noi\b|\bnet\s*operating\s*income\b/.test(s) && !isPctHint) {
    return { key: "poolNoi", priority: 13, isBpsLabel: false };
  }
  if (/\b(?:cmbs\s*|underwritten\s*|uw\s*|pool\s*)?debt\s*yield\b/.test(s) && !isMoneyHint) {
    return { key: "debtYieldPct", priority: 14, isBpsLabel };
  }
  if (/\b(?:pool\s*|underwritten\s*|uw\s*|weighted[\s-]*average\s*|wa\s*)?dscr\b/.test(s) && !isMoneyHint) {
    return { key: "waDscrX", priority: 13, isBpsLabel: false };
  }
  if (/\b(?:pool\s*|underwritten\s*|uw\s*|weighted[\s-]*average\s*|wa\s*)?(?:ltv|loan[\s-]*to[\s-]*value)\b/.test(s) && !isMoneyHint) {
    return { key: "waLtvPct", priority: 13, isBpsLabel };
  }

  // Credit Enhancement & Breakeven Default
  if (/\bbreakeven\s*(?:cum(?:ulative)?\s*)?default(?:\s*rate)?\b/.test(s) && !isMoneyHint) {
    return { key: "breakevenDefaultPct", priority: 15, isBpsLabel };
  }
  if (/\b(?:total\s*|senior\s*|aaa\s*)?credit\s*enhancement\b/.test(s) && !isMoneyHint) {
    return { key: "totalCreditEnhancementPct", priority: 15, isBpsLabel };
  }
  if (/\b(?:senior\s*|aaa\s*|tranche\s*)?subordination\b/.test(s) && !isMoneyHint) {
    return { key: "subordinationPct", priority: 14, isBpsLabel };
  }
  if (/\b(?:overcollateralization|\boc\b)\s*(?:pct\b|percent\b|ratio\b|%|\(\s*%\s*\)|enhancement\b)/.test(s) && !isMoneyHint) {
    return { key: "ocPct", priority: 13, isBpsLabel };
  }
  if (/\breserve\s*(?:account|fund)\s*(?:pct\b|percent\b|ratio\b|%|\(\s*%\s*\)|enhancement\b)/.test(s) && !isMoneyHint) {
    return { key: "reserveAcctPct", priority: 13, isBpsLabel };
  }

  return null;
}

// RT140-06: Reject Ex-IO / Non-IO false positives & detect XA / X1 / Class A-X / Class 1-X IO classes!
function isIoClassLabel(name: string, rating?: string): boolean {
  const s = `${name} ${rating ?? ""}`.toLowerCase();
  if (/\b(?:ex[\s-]*io|non[\s-]*io|excluding\s*io)\b/.test(s)) return false;
  return (
    /\b(?:class\s*x(?:[\s-]?[a-z0-9]+)?|\bx-[a-z0-9]+\b|\bx[a-z]\b|\bx\d+[a-z]?\b|[a-z0-9]+-x\b|(?<!ex[\s-])\bio\b|interest[\s-]*only)\b/.test(s) &&
    !/\b(?:xl|xx|xs)\b/.test(name.trim().toLowerCase())
  );
}

// RT140-01: Canonical tranche seniority rank (lower = more senior; pari-passu classes share identical rank!)
function trancheSeniorityRank(t: CmbsTrancheRow): number {
  const r = (t.rating ?? "").trim().toUpperCase().replace(/\s+/g, "");
  if (r) {
    if (/^(?:AAA|AAA\(SF\)|AAA\*?)$/.test(r)) return 1;
    if (/^(?:AA\+|AA1)$/.test(r)) return 2;
    if (/^(?:AA|AA2)$/.test(r)) return 3;
    if (/^(?:AA-|AA3)$/.test(r)) return 4;
    if (/^(?:A\+|A1)$/.test(r)) return 5;
    if (/^(?:A|A2)$/.test(r)) return 6;
    if (/^(?:A-|A3)$/.test(r)) return 7;
    if (/^(?:BBB\+|BAA1)$/.test(r)) return 8;
    if (/^(?:BBB|BAA2)$/.test(r)) return 9;
    if (/^(?:BBB-|BAA3)$/.test(r)) return 10;
    if (/^(?:BB\+|BA1)$/.test(r)) return 11;
    if (/^(?:BB|BA2)$/.test(r)) return 12;
    if (/^(?:BB-|BA3)$/.test(r)) return 13;
    if (/^(?:B\+|B1)$/.test(r)) return 14;
    if (/^(?:B|B2)$/.test(r)) return 15;
    if (/^(?:B-|B3)$/.test(r)) return 16;
    if (/^(?:CCC|CAA|CC|C|D|NR|UNRATED|RESIDUAL|EQUITY)/.test(r)) return 18;
  }
  const n = t.trancheName.toLowerCase();
  if (/\b(?:class\s*)?a[\s-]*s\b|\bam\b|\baj\b/.test(n)) return 3;
  if (/\b(?:class\s*)?a(?:[\s-]*\d+[a-z]?)?\b|\bsenior\b/.test(n)) return 1;
  if (/\b(?:class\s*)?b(?:[\s-]*\d+[a-z]?)?\b/.test(n)) return 6;
  if (/\b(?:class\s*)?c(?:[\s-]*\d+[a-z]?)?\b/.test(n)) return 9;
  if (/\b(?:class\s*)?d(?:[\s-]*\d+[a-z]?)?\b/.test(n)) return 12;
  if (/\b(?:class\s*)?e(?:[\s-]*\d+[a-z]?)?\b/.test(n)) return 15;
  if (/\b(?:class\s*)?(?:f|g|h|nr|r|residual|equity|sub)\b/.test(n)) return 18;
  return 20;
}

function isSummaryTotalRowLabel(label: string): boolean {
  const s = label.replace(/\s+/g, " ").trim().toLowerCase();
  return /^(?:total|subtotal|sub-total|grand\s*total|summary|pool\s*total|deal\s*total|weighted\s*avg|wtd\s*avg)\b/.test(s);
}

function scoreSheetForCmbs(sheet: XlsxSheetModel): number {
  let score = EXPLICIT_CMBS_SHEET_RE.test(sheet.name) ? 20 : 0;
  const seen = new Set<FieldKey>();
  for (const c of sheet.cells.values()) {
    const v = getCellValue(c);
    if (typeof v !== "string") continue;
    const cls = classifyCmbsLabel(v);
    if (cls && !seen.has(cls.key)) {
      seen.add(cls.key);
      score += STRONG_CMBS_ANCHORS.has(cls.key) ? 6 : 2;
    }
  }
  return score;
}

function extractTranchesFromSheet(sheet: XlsxSheetModel, sheetScale: number): { rows: CmbsTrancheRow[]; isOrigSubordHeader: boolean } {
  const byRow = new Map<number, XlsxCellModel[]>();
  for (const c of sheet.cells.values()) {
    const arr = byRow.get(c.row) ?? [];
    arr.push(c);
    byRow.set(c.row, arr);
  }
  const rowNums = Array.from(byRow.keys()).sort((a, b) => a - b);

  type ColRole = "name" | "rating" | "origBal" | "currBal" | "factor" | "coupon" | "subord" | "wal" | "loss";
  let isOrigSubordHeader = false;
  const classifyHeader = (h: string): { role: ColRole; scale: number; isBps: boolean } | null => {
    const s = h.replace(/\s+/g, " ").trim().toLowerCase();
    if (!s) return null;
    const scale = detectInlineScale(h);
    const isBps = /\bbps?\b/.test(s);
    if (/^(?:tranche|class|certificate|bond|note|series)\b/.test(s)) return { role: "name", scale: 0, isBps: false };
    if (/^(?:rating|s&p|moody|fitch|dbrs|grade)\b/.test(s)) return { role: "rating", scale: 0, isBps: false };
    if (/\b(?:orig(?:inal)?\s*(?:bal(?:ance)?|size|face|par)|initial\s*bal(?:ance)?)\b/.test(s)) return { role: "origBal", scale, isBps: false };
    if (/\b(?:curr(?:ent)?\s*(?:bal(?:ance)?|face|par)|ending\s*bal(?:ance)?|notional)\b/.test(s)) return { role: "currBal", scale, isBps: false };
    if (/\b(?:factor|pool\s*factor)\b/.test(s)) return { role: "factor", scale: 0, isBps: false };
    // RT140-05: Exclude non-coupon rate headers ("Default Rate", "Recovery Rate", "Loss Severity") from coupon & loss!
    if (/\b(?:coupon|pass[\s-]*through|rate)\b/.test(s) && !/\b(?:default|delinq|recovery|prepay|cpr|cdr|smm|mdr|loss|severity|fee|discount)\b/.test(s)) {
      return { role: "coupon", scale: 0, isBps };
    }
    if (/\b(?:subord(?:ination)?|credit\s*enh(?:ancement)?|\bce\b)\b/.test(s)) {
      if (/\b(?:orig(?:inal)?|initial|at[\s-]*issue)\b/.test(s)) isOrigSubordHeader = true;
      return { role: "subord", scale: 0, isBps };
    }
    if (/\b(?:wal|weighted[\s-]*avg\s*life|avg\s*life)\b/.test(s)) return { role: "wal", scale: 0, isBps: false };
    if (/\b(?:loss|write[\s-]*down|cum(?:ulative)?\s*loss)\b/.test(s) && !/\b(?:severity|rate|pct|percent|lgd)\b|%/.test(s)) {
      return { role: "loss", scale, isBps: false };
    }
    return null;
  };

  let headerRow = -1;
  const colRoles = new Map<number, { role: ColRole; scale: number; isBps: boolean }>();
  for (const r of rowNums) {
    const cells = byRow.get(r)!;
    const found = new Map<number, { role: ColRole; scale: number; isBps: boolean }>();
    const roles = new Set<ColRole>();
    for (const c of cells) {
      const v = getCellValue(c);
      if (typeof v !== "string") continue;
      const cls = classifyHeader(v);
      if (cls && !roles.has(cls.role)) {
        found.set(c.col, cls);
        roles.add(cls.role);
      }
    }
    if (roles.has("name") && (roles.has("origBal") || roles.has("currBal")) && roles.size >= 3) {
      headerRow = r;
      for (const [col, info] of found.entries()) colRoles.set(col, info);
      break;
    }
  }
  if (headerRow < 0) return { rows: [], isOrigSubordHeader: false };

  const nameCol = Array.from(colRoles.entries()).find(([, v]) => v.role === "name")![0];
  const rows: CmbsTrancheRow[] = [];
  for (const r of rowNums) {
    if (r <= headerRow) continue;
    const cells = byRow.get(r)!;
    const cellByCol = new Map<number, XlsxCellModel>();
    for (const c of cells) cellByCol.set(c.col, c);
    const nameCell = cellByCol.get(nameCol);
    const nameVal = nameCell ? getCellValue(nameCell) : undefined;
    if (typeof nameVal !== "string") {
      if (rows.length > 0) break;
      continue;
    }
    const nameStr = nameVal.replace(/\s+/g, " ").trim();
    if (!nameStr || isSummaryTotalRowLabel(nameStr)) {
      if (rows.length > 0) break;
      continue;
    }

    const rowObj: CmbsTrancheRow = {
      trancheName: nameStr,
      row: r,
      isIoClass: isIoClassLabel(nameStr),
      refs: {},
    };
    let numHits = 0;
    for (const [col, info] of colRoles.entries()) {
      if (info.role === "name") continue;
      const cell = cellByCol.get(col);
      if (!cell) continue;
      const rawV = getCellValue(cell);
      if (info.role === "rating") {
        if (typeof rawV === "string" && rawV.trim()) {
          rowObj.rating = rawV.trim();
          if (isIoClassLabel(nameStr, rowObj.rating)) rowObj.isIoClass = true;
        }
        continue;
      }
      const num = getNumericCell(cell);
      if (!num) continue;
      numHits++;
      const ref: CmbsCellRef = { sheet: sheet.name, address: cell.address, label: `${nameStr} ${info.role}`, sourceKind: "xlsx" };
      const rawStr = typeof rawV === "string" ? rawV : undefined;
      const effScale = info.scale > 0 ? info.scale : sheetScale;
      const moneyVal =
        cell.inlineSuffixScaled || (rawStr && /\d\s*(?:T|B|Bn|M|MM|Mn|K)\b/i.test(rawStr)) ? num.value : num.value * effScale;

      switch (info.role) {
        case "origBal":
          rowObj.originalBalance = moneyVal;
          rowObj.refs!.originalBalance = ref;
          break;
        case "currBal":
          rowObj.currentBalance = moneyVal;
          rowObj.refs!.currentBalance = ref;
          break;
        case "factor":
          // RT140-03: Only divide by 100 when string explicitly carries "%"; leave plain decimal factors > 1.05 unscaled so over-par Guard catches them!
          rowObj.poolFactor = rawStr && /%/.test(rawStr) ? num.value / 100 : num.value;
          rowObj.refs!.poolFactor = ref;
          break;
        case "coupon":
          rowObj.couponPct = normalizePctValue(num.value, num.isPctFormat, info.isBps, rawStr, num.isBpsFormat);
          rowObj.refs!.couponPct = ref;
          break;
        case "subord":
          rowObj.subordinationPct = normalizePctValue(num.value, num.isPctFormat, info.isBps, rawStr, num.isBpsFormat);
          rowObj.refs!.subordinationPct = ref;
          break;
        case "wal":
          rowObj.walYrs = num.value;
          rowObj.refs!.walYrs = ref;
          break;
        case "loss":
          rowObj.realizedLoss = moneyVal;
          rowObj.refs!.realizedLoss = ref;
          break;
      }
    }
    if (numHits >= 2) rows.push(rowObj);
  }
  return { rows, isOrigSubordHeader };
}

function extractTranchesFromPdf(pdfModel: PdfExtractionResult, docScale: number): { rows: CmbsTrancheRow[]; isOrigSubordHeader: boolean } {
  const results: CmbsTrancheRow[] = [];
  let isOrigSubordHeader = false;
  for (let tblIdx = 0; tblIdx < pdfModel.tables.length; tblIdx++) {
    const tbl = pdfModel.tables[tblIdx]!;
    if (!tbl.headers || tbl.headers.length < 3 || !tbl.rows || tbl.rows.length < 2) continue;
    type ColRole = "name" | "rating" | "origBal" | "currBal" | "factor" | "coupon" | "subord" | "wal" | "loss";
    const classify = (h: string): { role: ColRole; scale: number; isBps: boolean } | null => {
      const s = h.replace(/\s+/g, " ").trim().toLowerCase();
      const scale = detectInlineScale(h);
      const isBps = /\bbps?\b/.test(s);
      if (/^(?:tranche|class|certificate|bond|note|series)\b/.test(s)) return { role: "name", scale: 0, isBps: false };
      if (/^(?:rating|s&p|moody|fitch|dbrs|grade)\b/.test(s)) return { role: "rating", scale: 0, isBps: false };
      if (/\b(?:orig(?:inal)?\s*(?:bal(?:ance)?|size|face|par)|initial\s*bal(?:ance)?)\b/.test(s)) return { role: "origBal", scale, isBps: false };
      if (/\b(?:curr(?:ent)?\s*(?:bal(?:ance)?|face|par)|ending\s*bal(?:ance)?|notional)\b/.test(s)) return { role: "currBal", scale, isBps: false };
      if (/\b(?:factor|pool\s*factor)\b/.test(s)) return { role: "factor", scale: 0, isBps: false };
      if (/\b(?:coupon|pass[\s-]*through|rate)\b/.test(s) && !/\b(?:default|delinq|recovery|prepay|cpr|cdr|smm|mdr|loss|severity|fee|discount)\b/.test(s)) {
        return { role: "coupon", scale: 0, isBps };
      }
      if (/\b(?:subord(?:ination)?|credit\s*enh(?:ancement)?|\bce\b)\b/.test(s)) {
        if (/\b(?:orig(?:inal)?|initial|at[\s-]*issue)\b/.test(s)) isOrigSubordHeader = true;
        return { role: "subord", scale: 0, isBps };
      }
      if (/\b(?:wal|weighted[\s-]*avg\s*life|avg\s*life)\b/.test(s)) return { role: "wal", scale: 0, isBps: false };
      if (/\b(?:loss|write[\s-]*down|cum(?:ulative)?\s*loss)\b/.test(s) && !/\b(?:severity|rate|pct|percent|lgd)\b|%/.test(s)) {
        return { role: "loss", scale, isBps: false };
      }
      return null;
    };
    const roleByIdx = new Map<number, { role: ColRole; scale: number; isBps: boolean }>();
    const roles = new Set<ColRole>();
    tbl.headers.forEach((h, idx) => {
      const c = classify(h);
      if (c && !roles.has(c.role)) {
        roleByIdx.set(idx, c);
        roles.add(c.role);
      }
    });
    if (!(roles.has("origBal") || roles.has("currBal")) || roles.size < 3) continue;

    const firstHeaderIsLabel = roleByIdx.get(0)?.role === "name";
    const firstRowMinColIdx = tbl.rows.reduce((min, r) => {
      for (const c of r.cells) if (c.colIndex < min) min = c.colIndex;
      return min;
    }, Number.POSITIVE_INFINITY);
    const colOffset = firstHeaderIsLabel && firstRowMinColIdx === 0 ? 1 : 0;
    const tblScale = Math.max(docScale, Number(tbl.bannerScale) || 1);

    for (let rIdx = 0; rIdx < tbl.rows.length; rIdx++) {
      const r = tbl.rows[rIdx]!;
      if (r.isTotal || r.isSubtotal) continue;
      const nameStr = r.label.replace(/\s+/g, " ").trim();
      if (!nameStr || isSummaryTotalRowLabel(nameStr)) continue;
      const rowObj: CmbsTrancheRow = {
        trancheName: nameStr,
        row: rIdx + 1,
        isIoClass: isIoClassLabel(nameStr),
        refs: {},
      };
      let hits = 0;
      for (const cell of r.cells) {
        const info = roleByIdx.get(cell.colIndex + colOffset);
        if (!info || info.role === "name") continue;
        if (info.role === "rating") {
          const t = cell.rawText.replace(/\s+/g, " ").trim();
          if (t) {
            rowObj.rating = t;
            if (isIoClassLabel(nameStr, t)) rowObj.isIoClass = true;
          }
          continue;
        }
        if (cell.parsed.isZeroDash || /^(?:[-–—]+|n\/a|na)$/i.test(cell.rawText.trim())) continue;
        const parsed = parseInlineNumericValue(cell.rawText);
        const rawVal = parsed ? parsed.value : Number(cell.parsed.displayedValueMicro) / 1_000_000;
        if (!Number.isFinite(rawVal)) continue;
        const scaledMoneyVal =
          info.scale > 0 && cell.scaleSource === "banner"
            ? rawVal * info.scale
            : cell.scaleSource !== "none"
              ? Number(cell.parsed.valueMicro) / 1_000_000
              : /\d\s*(?:T|B|Bn|M|MM|Mn|K)\b/i.test(cell.rawText)
                ? rawVal
                : rawVal * (info.scale > 0 ? info.scale : tblScale);
        hits++;
        const ref: CmbsCellRef = {
          sheet: `Page ${tbl.page}`,
          address: `T${tblIdx + 1}R${rIdx + 1}C${cell.colIndex + 1}`,
          label: `${nameStr} ${info.role}`,
          sourceKind: "pdf",
        };
        switch (info.role) {
          case "origBal":
            rowObj.originalBalance = scaledMoneyVal;
            rowObj.refs!.originalBalance = ref;
            break;
          case "currBal":
            rowObj.currentBalance = scaledMoneyVal;
            rowObj.refs!.currentBalance = ref;
            break;
          case "factor":
            rowObj.poolFactor = parsed?.isPct || cell.parsed.isPercent ? rawVal / 100 : rawVal;
            rowObj.refs!.poolFactor = ref;
            break;
          case "coupon":
            rowObj.couponPct = (info.isBps || parsed?.isBps) && !(parsed?.isPct) ? rawVal / 100 : rawVal;
            rowObj.refs!.couponPct = ref;
            break;
          case "subord":
            rowObj.subordinationPct = (info.isBps || parsed?.isBps) && !(parsed?.isPct) ? rawVal / 100 : rawVal;
            rowObj.refs!.subordinationPct = ref;
            break;
          case "wal":
            rowObj.walYrs = rawVal;
            rowObj.refs!.walYrs = ref;
            break;
          case "loss":
            rowObj.realizedLoss = scaledMoneyVal;
            rowObj.refs!.realizedLoss = ref;
            break;
        }
      }
      if (hits >= 2) results.push(rowObj);
    }
    if (results.length >= 2) break;
  }
  return { rows: results, isOrigSubordHeader };
}

export function runCmbsRmbsPrepayAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: CmbsRmbsAuditOptions = {},
): CmbsRmbsAuditReport {
  const minDscr = options.minDscr !== undefined && Number.isFinite(options.minDscr) ? options.minDscr : 1.25;
  const maxLtvPct = options.maxLtvPct !== undefined && Number.isFinite(options.maxLtvPct) ? options.maxLtvPct : 75.0;
  const minDebtYieldPct = options.minDebtYieldPct !== undefined && Number.isFinite(options.minDebtYieldPct) ? options.minDebtYieldPct : 8.0;
  const maxDelinqPct = options.maxDelinqPct !== undefined && Number.isFinite(options.maxDelinqPct) ? options.maxDelinqPct : 5.0;
  const minSeniorCePct = options.minSeniorCePct !== undefined && Number.isFinite(options.minSeniorCePct) ? options.minSeniorCePct : 15.0;

  const evaluatedAtIso = new Date().toISOString();
  const warnings: string[] = [];
  const mergedFields = new Map<FieldKey, ExtractedField>();
  const currencyVotes = new Map<string, number>();
  const allEvalErrors: Array<{ sheet: string; address: string; error: string }> = [];
  let tranches: CmbsTrancheRow[] = [];
  let isOrigSubordHeader = false;
  let primarySheetName = "CMBS / RMBS Remittance";
  let sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Untitled CMBS/RMBS Pack";
  let sourceKind: "xlsx" | "pdf" | "none" = "none";

  const addCurrencyVote = (ccy: string | undefined, weight = 1) => {
    if (!ccy) return;
    const u = ccy.toUpperCase();
    currencyVotes.set(u, (currencyVotes.get(u) ?? 0) + weight);
  };

  const upsertField = (key: FieldKey, ef: ExtractedField) => {
    const prev = mergedFields.get(key);
    if (!prev || ef.score > prev.score) mergedFields.set(key, ef);
  };

  const ingestXlsx = (wb: XlsxWorkbookModel) => {
    sourceKind = "xlsx";
    sourceName = wb.fileName;

    const scoredSheets = wb.sheets.map((s) => ({ sheet: s, score: scoreSheetForCmbs(s) }));
    const hasExplicitSheet = scoredSheets.some((x) => EXPLICIT_CMBS_SHEET_RE.test(x.sheet.name));
    const candidateSheets = scoredSheets
      .filter((x) => (hasExplicitSheet ? EXPLICIT_CMBS_SHEET_RE.test(x.sheet.name) || x.score >= 15 : x.score >= 10))
      .sort((a, b) => b.score - a.score);
    const sheetsToScan = candidateSheets.length > 0 ? candidateSheets : scoredSheets.filter((x) => x.score > 0);
    if (sheetsToScan[0]) primarySheetName = sheetsToScan[0].sheet.name;

    for (const { sheet, score: sheetScore } of sheetsToScan) {
      let sheetScale = 1;
      let sheetCcy: string | undefined;
      for (const c of sheet.cells.values()) {
        const cv = getCellValue(c);
        if (c.row <= 8 && typeof cv === "string") {
          const b = detectCmbsBannerScale(cv);
          if (b.multiplier > sheetScale) sheetScale = b.multiplier;
          if (b.currency && !sheetCcy) sheetCcy = b.currency;
        }
        const cerr = getCellError(c);
        if (cerr) allEvalErrors.push({ sheet: sheet.name, address: c.address, error: cerr });
      }
      if (sheetCcy) addCurrencyVote(sheetCcy, 3);

      if (tranches.length === 0) {
        const t = extractTranchesFromSheet(sheet, sheetScale);
        if (t.rows.length > 0) {
          tranches = t.rows;
          isOrigSubordHeader = t.isOrigSubordHeader;
        }
      }

      const byRow = new Map<number, XlsxCellModel[]>();
      for (const c of sheet.cells.values()) {
        const list = byRow.get(c.row) ?? [];
        list.push(c);
        byRow.set(c.row, list);
      }
      const noteCols = new Set<number>();
      for (const [colIdx, hdr] of sheet.headersByCol.entries()) {
        if (/^(?:note|notes|ref|refs|footnote|#|no\.?|id)$/i.test(hdr.trim())) noteCols.add(colIdx);
      }

      for (const cells of byRow.values()) {
        cells.sort((a, b) => a.col - b.col);
        for (let i = 0; i < cells.length; i++) {
          const labelCell = cells[i]!;
          const lv = getCellValue(labelCell);
          if (typeof lv !== "string") continue;
          const labelText = lv.replace(/\s+/g, " ").trim();
          const cls = classifyCmbsLabel(labelText);
          if (!cls) continue;

          let valCell: XlsxCellModel | undefined;
          let numInfo: { value: number; isPctFormat: boolean; isBpsFormat: boolean } | null = null;
          for (let j = i + 1; j < cells.length; j++) {
            const cand = cells[j]!;
            if (noteCols.has(cand.col)) continue;
            if (cand.isZeroDash || (typeof getCellValue(cand) === "string" && /^[-–—]+$/.test(String(getCellValue(cand)).trim()))) {
              break;
            }
            const parsed = getNumericCell(cand);
            if (!parsed) continue;
            valCell = cand;
            numInfo = parsed;
            break;
          }
          if (!valCell || !numInfo) continue;

          const vcv = getCellValue(valCell);
          const rawStr = typeof vcv === "string" ? vcv : undefined;
          const rowCcy =
            detectCurrencyFromText(labelText) ??
            (rawStr ? detectCurrencyFromText(rawStr) : undefined) ??
            (valCell.numFmt ? detectCurrencyFromText(valCell.numFmt) : undefined);
          if (rowCcy) addCurrencyVote(rowCcy, 2);

          let finalVal = numInfo.value;
          if (!SCALAR_NON_MONEY_FIELDS.has(cls.key)) {
            const inlineScale = detectInlineScale(labelText);
            const effScale = inlineScale > 0 ? inlineScale : sheetScale;
            if (!valCell.inlineSuffixScaled && !(rawStr && /\d\s*(?:T|B|Bn|M|MM|Mn|K)\b/i.test(rawStr))) {
              finalVal *= effScale;
            }
          } else if (PCT_FIELDS.has(cls.key)) {
            finalVal = normalizePctValue(numInfo.value, numInfo.isPctFormat, cls.isBpsLabel, rawStr, numInfo.isBpsFormat);
          } else if (cls.key === "poolFactor") {
            // RT140-03: Only divide by 100 when string explicitly carries "%"; leave plain numeric factors > 1.05 unscaled so Pool Factor Domain Guard catches them!
            if (rawStr && /%/.test(rawStr)) finalVal = finalVal / 100;
          } else if (cls.key === "psaSpeed" && numInfo.isPctFormat && !(rawStr && /%/.test(rawStr))) {
            finalVal = finalVal * 100;
          }

          upsertField(cls.key, {
            value: finalVal,
            ref: { sheet: sheet.name, address: valCell.address, label: labelText, sourceKind: "xlsx" },
            score: sheetScore + cls.priority,
          });
        }
      }
    }
  };

  const ingestPdf = (pdf: PdfExtractionResult) => {
    sourceKind = "pdf";
    sourceName = pdf.fileName;
    primarySheetName = "Page 1";

    let docScale = 1;
    for (const tbl of pdf.tables) {
      const b = detectCmbsBannerScale([tbl.title, tbl.bannerText ?? ""].join(" "));
      const tScale = Math.max(b.multiplier, Number(tbl.bannerScale) || 1);
      if (tScale > docScale) docScale = tScale;
      if (b.currency) addCurrencyVote(b.currency, 3);
    }

    const pdfTr = extractTranchesFromPdf(pdf, docScale);
    tranches = pdfTr.rows;
    isOrigSubordHeader = pdfTr.isOrigSubordHeader;

    for (let tblIdx = 0; tblIdx < pdf.tables.length; tblIdx++) {
      const tbl = pdf.tables[tblIdx]!;
      let tblScale = Math.max(docScale, Number(tbl.bannerScale) || 1);
      const tb = detectCmbsBannerScale([tbl.title, tbl.bannerText ?? "", ...tbl.headers].join(" "));
      if (tb.multiplier > 1) tblScale = tb.multiplier;
      if (tb.currency) addCurrencyVote(tb.currency, 2);

      for (let rIdx = 0; rIdx < tbl.rows.length; rIdx++) {
        const r = tbl.rows[rIdx]!;
        const cls = classifyCmbsLabel(r.label);
        if (!cls) continue;
        const firstCell = r.cells.find((c) => {
          if (c.parsed.isZeroDash || /^(?:[-–—]+|n\/a|na)$/i.test(c.rawText.trim())) return false;
          const p = parseInlineNumericValue(c.rawText);
          return p !== undefined || Number.isFinite(Number(c.parsed.displayedValueMicro));
        });
        if (!firstCell) continue;
        const parsed = parseInlineNumericValue(firstCell.rawText);
        let val = parsed ? parsed.value : Number(firstCell.parsed.displayedValueMicro) / 1_000_000;
        if (!Number.isFinite(val)) continue;
        const rowCcy = detectCurrencyFromText(r.label) ?? parsed?.ccy ?? firstCell.parsed.currency;
        if (rowCcy) addCurrencyVote(rowCcy, 2);

        if (!SCALAR_NON_MONEY_FIELDS.has(cls.key)) {
          const inlineScale = detectInlineScale(r.label);
          const effScale = inlineScale > 0 ? inlineScale : tblScale;
          if (inlineScale > 0 && firstCell.scaleSource === "banner") {
            val = (parsed ? parsed.value : Number(firstCell.parsed.displayedValueMicro) / 1_000_000) * inlineScale;
          } else if (firstCell.scaleSource !== "none") {
            val = Number(firstCell.parsed.valueMicro) / 1_000_000;
          } else if (!(parsed && /\d\s*(?:T|B|Bn|M|MM|Mn|K)\b/i.test(firstCell.rawText))) {
            val *= effScale;
          }
        } else if (PCT_FIELDS.has(cls.key)) {
          const isCellPct = Boolean(parsed?.isPct || firstCell.parsed.isPercent);
          if ((cls.isBpsLabel || parsed?.isBps || firstCell.parsed.isBps) && !isCellPct) val = val / 100;
        } else if (cls.key === "poolFactor") {
          if (parsed?.isPct || firstCell.parsed.isPercent) val = val / 100;
        }

        upsertField(cls.key, {
          value: val,
          ref: { sheet: `Page ${tbl.page}`, address: `T${tblIdx + 1}R${rIdx + 1}C${firstCell.colIndex + 1}`, label: r.label, sourceKind: "pdf" },
          score: 20 + cls.priority,
        });
      }
    }

    for (let ni = 0; ni < pdf.narrativeClaims.length; ni++) {
      const nc = pdf.narrativeClaims[ni]!;
      if (nc.parsed.isZeroDash) continue;
      const cls = classifyCmbsLabel(nc.label);
      if (!cls) continue;
      let val = Number(SCALAR_NON_MONEY_FIELDS.has(cls.key) ? nc.parsed.displayedValueMicro : nc.parsed.valueMicro) / 1_000_000;
      if (!Number.isFinite(val)) continue;
      const rowCcy = detectCurrencyFromText(nc.label) ?? nc.parsed.currency;
      if (rowCcy) addCurrencyVote(rowCcy, 2);
      if (PCT_FIELDS.has(cls.key) && (cls.isBpsLabel || nc.parsed.isBps) && !nc.parsed.isPercent) val = val / 100;
      else if (cls.key === "poolFactor" && nc.parsed.isPercent) val = val / 100;
      upsertField(cls.key, {
        value: val,
        ref: { sheet: `Page ${nc.page}`, address: `N${ni + 1}`, label: nc.label, sourceKind: "pdf" },
        score: 12 + cls.priority,
      });
    }
  };

  if (input.xlsxModel) ingestXlsx(input.xlsxModel);
  const hasStrongXlsx = Array.from(mergedFields.keys()).some((k) => STRONG_CMBS_ANCHORS.has(k));
  const hasXlsxAnchors = (mergedFields.size >= 2 && hasStrongXlsx) || tranches.length >= 2;
  if (!hasXlsxAnchors && input.pdfModel) {
    mergedFields.clear();
    currencyVotes.clear();
    allEvalErrors.length = 0;
    warnings.length = 0;
    tranches = [];
    ingestPdf(input.pdfModel);
  } else if (hasXlsxAnchors && input.pdfModel) {
    warnings.push(`Audited primary XLSX workbook (${sourceName}); companion PDF (${input.pdfModel.fileName}) was not merged into scalar CMBS/RMBS totals.`);
  }

  const hasStrongAnchor = Array.from(mergedFields.keys()).some((k) => STRONG_CMBS_ANCHORS.has(k));
  const hasAnchorSignals =
    (mergedFields.size >= 2 && hasStrongAnchor) ||
    tranches.length >= 2 ||
    (hasStrongAnchor && allEvalErrors.length > 0);

  let currency = options.currency?.trim().toUpperCase() || "";
  if (!currency) {
    let bestCcy = "USD";
    let bestVotes = 0;
    for (const [ccy, votes] of currencyVotes.entries()) {
      if (votes > bestVotes) {
        bestVotes = votes;
        bestCcy = ccy;
      }
    }
    currency = bestCcy;
  }

  if (!hasAnchorSignals) {
    warnings.push(
      "No Institutional Structured Credit CMBS / RMBS Prepayment (CPR/PSA/SMM), CDR/Severity Loss Waterfall, Subordination CE, or Tranche Capital Stack anchors were detected.",
    );
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, trancheCount: 0, piTrancheCount: 0, ioTrancheCount: 0, cmbsScore: 0, cmbsGrade: "F" },
      checks: [],
      tranches: [],
      warnings,
    };
  }

  const getVal = (k: FieldKey): number | undefined => mergedFields.get(k)?.value;
  const getRef = (k: FieldKey): CmbsCellRef[] => {
    const f = mergedFields.get(k);
    return f ? [f.ref] : [];
  };
  const dedupeRefs = (refs: CmbsCellRef[]): CmbsCellRef[] => {
    const seen = new Set<string>();
    const out: CmbsCellRef[] = [];
    for (const r of refs) {
      const k = `${r.sourceKind ?? "xlsx"}:${r.sheet}!${r.address}`;
      if (!seen.has(k)) {
        seen.add(k);
        out.push(r);
      }
    }
    return out;
  };

  const checks: CmbsAuditCheck[] = [];
  let seq = 0;
  let criticalBreach = false;
  const pushCheck = (
    kind: CmbsCheckKind,
    category: string,
    title: string,
    unit: CmbsAuditCheck["unit"],
    status: "PASS" | "WARNING" | "FAIL",
    detail: string,
    refs: CmbsCellRef[],
    expectedValue?: number,
    actualValue?: number,
    isCritical = false,
  ) => {
    seq++;
    if (status === "FAIL" && isCritical) criticalBreach = true;
    const variance =
      expectedValue !== undefined && actualValue !== undefined && Number.isFinite(expectedValue) && Number.isFinite(actualValue)
        ? actualValue - expectedValue
        : undefined;
    checks.push({
      id: `MB-${String(seq).padStart(2, "0")}`,
      kind,
      sheetName: refs[0]?.sheet ?? primarySheetName,
      category,
      title,
      expectedValue,
      actualValue,
      variance,
      unit,
      currency,
      status,
      severity: status === "PASS" ? "GREEN" : status === "WARNING" ? "AMBER" : "RED",
      detail,
      refs: dedupeRefs(refs),
    });
  };

  // 0. Formula Integrity Gate
  if (allEvalErrors.length > 0) {
    const first = allEvalErrors.slice(0, 6);
    pushCheck(
      "CMBS_EVAL_ERROR",
      "Formula Integrity Gate",
      "Spreadsheet Formula Error Gate (Zero #DIV/0! / #VALUE! / #REF!)",
      "MULT",
      "FAIL",
      `Detected ${allEvalErrors.length} spreadsheet formula evaluation error(s) on CMBS/RMBS sheet(s): ${first.map((e) => `${e.sheet}!${e.address} (${e.error})`).join(", ")}.`,
      first.map((e) => ({ sheet: e.sheet, address: e.address, label: e.error, sourceKind: "xlsx" })),
      0,
      allEvalErrors.length,
      true,
    );
  }

  const originalPoolBalance = getVal("originalPoolBalance");
  const beginningPoolBalance = getVal("beginningPoolBalance");
  const scheduledPrincipal = getVal("scheduledPrincipal");
  const unscheduledPrepayments = getVal("unscheduledPrepayments");
  const liquidatedDefaults = getVal("liquidatedDefaults");
  const endingPoolBalance = getVal("endingPoolBalance");
  const poolFactor = getVal("poolFactor");
  const cprPct = getVal("cprPct");
  const smmPct = getVal("smmPct");
  const psaSpeed = getVal("psaSpeed");
  const walaMonths = getVal("walaMonths");
  const wamMonths = getVal("wamMonths");

  const cdrPct = getVal("cdrPct");
  const mdrPct = getVal("mdrPct");
  const lossSeverityPct = getVal("lossSeverityPct");
  const recoveryRatePct = getVal("recoveryRatePct");
  const monthlyRealizedLoss = getVal("monthlyRealizedLoss");
  const cumulativeRealizedLoss = getVal("cumulativeRealizedLoss");
  const cumulativeLossPct = getVal("cumulativeLossPct");
  const delinquency60PlusPct = getVal("delinquency60PlusPct");

  const grossWacPct = getVal("grossWacPct");
  const servicingFeePct = getVal("servicingFeePct");
  const trusteeFeePct = getVal("trusteeFeePct");
  const netWacPct = getVal("netWacPct");
  const waBondCouponPct = getVal("waBondCouponPct");
  const excessSpreadPct = getVal("excessSpreadPct");
  const poolNoi = getVal("poolNoi");
  const debtYieldPct = getVal("debtYieldPct");
  const waDscrX = getVal("waDscrX");
  const waLtvPct = getVal("waLtvPct");

  const subordinationPct = getVal("subordinationPct");
  const ocPct = getVal("ocPct");
  const reserveAcctPct = getVal("reserveAcctPct");
  const totalCreditEnhancementPct = getVal("totalCreditEnhancementPct");
  const breakevenDefaultPct = getVal("breakevenDefaultPct");

  const scaleAnchor = Math.max(
    Math.abs(originalPoolBalance ?? 0),
    Math.abs(beginningPoolBalance ?? 0),
    Math.abs(endingPoolBalance ?? 0),
    1,
  );
  const moneyTol =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : Math.max(1000, scaleAnchor * 0.001);

  // Domain bounds guards
  const nonNegMoney: Array<[FieldKey, string, number | undefined, CmbsCheckKind]> = [
    ["originalPoolBalance", "Original Pool Balance", originalPoolBalance, "CMBS_PREPAY_POOL"],
    ["beginningPoolBalance", "Beginning Pool Balance", beginningPoolBalance, "CMBS_PREPAY_POOL"],
    ["endingPoolBalance", "Ending Pool Balance", endingPoolBalance, "CMBS_PREPAY_POOL"],
    ["scheduledPrincipal", "Scheduled Principal", scheduledPrincipal, "CMBS_PREPAY_POOL"],
    ["unscheduledPrepayments", "Unscheduled Prepayments", unscheduledPrepayments, "CMBS_PREPAY_POOL"],
    ["liquidatedDefaults", "Liquidated Defaults", liquidatedDefaults, "CMBS_DEFAULT_CREDIT"],
    ["monthlyRealizedLoss", "Monthly Realized Loss", monthlyRealizedLoss, "CMBS_DEFAULT_CREDIT"],
    ["cumulativeRealizedLoss", "Cumulative Realized Loss", cumulativeRealizedLoss, "CMBS_DEFAULT_CREDIT"],
    ["poolNoi", "Pool NOI", poolNoi, "CMBS_DEFAULT_CREDIT"],
  ];
  for (const [k, lbl, v, ck] of nonNegMoney) {
    if (v !== undefined && v < 0) {
      pushCheck(ck, "Input Domain Integrity", `Non-Negative Domain Guard (${lbl})`, "MONEY", "FAIL", `${lbl} is negative (${formatCmbsMoney(v, currency)}).`, getRef(k), 0, v, true);
    }
  }
  const pctRangeChecks: Array<[FieldKey, string, number | undefined, number, number, CmbsCheckKind]> = [
    ["cprPct", "CPR (%)", cprPct, 0, 100, "CMBS_PREPAY_POOL"],
    ["smmPct", "SMM (%)", smmPct, 0, 100, "CMBS_PREPAY_POOL"],
    ["cdrPct", "CDR (%)", cdrPct, 0, 100, "CMBS_DEFAULT_CREDIT"],
    ["mdrPct", "MDR (%)", mdrPct, 0, 100, "CMBS_DEFAULT_CREDIT"],
    ["lossSeverityPct", "Loss Severity (%)", lossSeverityPct, 0, 100, "CMBS_DEFAULT_CREDIT"],
    ["recoveryRatePct", "Recovery Rate (%)", recoveryRatePct, 0, 100, "CMBS_DEFAULT_CREDIT"],
  ];
  for (const [k, lbl, v, lo, hi, ck] of pctRangeChecks) {
    if (v !== undefined && (v < lo || v > hi)) {
      pushCheck(ck, "Input Domain Integrity", `Rate Domain Guard (${lbl} in [${lo}%, ${hi}%])`, "PCT", "FAIL", `${lbl} (${v.toFixed(2)}%) falls outside valid [${lo}%, ${hi}%] bounds.`, getRef(k), hi, v, true);
    }
  }
  if (poolFactor !== undefined && (poolFactor < 0 || poolFactor > 1.005)) {
    pushCheck("CMBS_PREPAY_POOL", "Input Domain Integrity", "Pool Factor Domain Guard ([0.0000, 1.0000])", "FACTOR", "FAIL", `Pool Factor (${poolFactor.toFixed(4)}) falls outside [0, 1].`, getRef("poolFactor"), 1, poolFactor, true);
  }
  // RT140-07: Additional domain, non-negative & structural consistency guards
  const nonNegScalarChecks: Array<[FieldKey, string, number | undefined, CmbsAuditCheck["unit"], CmbsCheckKind]> = [
    ["psaSpeed", "PSA Speed", psaSpeed, "PCT", "CMBS_PREPAY_POOL"],
    ["walaMonths", "WALA (months)", walaMonths, "MULT", "CMBS_PREPAY_POOL"],
    ["delinquency60PlusPct", "60+ Day Delinquency Rate", delinquency60PlusPct, "PCT", "CMBS_DEFAULT_CREDIT"],
    ["waLtvPct", "Pool WA LTV", waLtvPct, "PCT", "CMBS_DEFAULT_CREDIT"],
    ["waDscrX", "Pool WA DSCR", waDscrX, "MULT", "CMBS_DEFAULT_CREDIT"],
    ["subordinationPct", "Subordination (%)", subordinationPct, "PCT", "CMBS_TRANCHE_WATERFALL"],
    ["ocPct", "Overcollateralization (%)", ocPct, "PCT", "CMBS_TRANCHE_WATERFALL"],
    ["reserveAcctPct", "Reserve Account (%)", reserveAcctPct, "PCT", "CMBS_TRANCHE_WATERFALL"],
  ];
  for (const [k, lbl, v, unit, ck] of nonNegScalarChecks) {
    if (v !== undefined && v < 0) {
      pushCheck(ck, "Input Domain Integrity", `Non-Negative Domain Guard (${lbl})`, unit, "FAIL", `${lbl} is reported as negative (${formatCmbsVal(v, unit, currency)}).`, getRef(k), 0, v, true);
    }
  }
  if (beginningPoolBalance !== undefined && beginningPoolBalance >= 0 && scheduledPrincipal !== undefined && scheduledPrincipal > beginningPoolBalance + moneyTol) {
    pushCheck("CMBS_PREPAY_POOL", "Input Domain Integrity", "Scheduled Principal <= Beginning Pool Guard", "MONEY", "FAIL", `Scheduled Principal (${formatCmbsMoney(scheduledPrincipal, currency)}) exceeds Beginning Pool Balance (${formatCmbsMoney(beginningPoolBalance, currency)}).`, [...getRef("scheduledPrincipal"), ...getRef("beginningPoolBalance")], beginningPoolBalance, scheduledPrincipal, true);
  }
  if (beginningPoolBalance !== undefined && beginningPoolBalance >= 0 && endingPoolBalance !== undefined && endingPoolBalance > beginningPoolBalance + moneyTol) {
    pushCheck("CMBS_PREPAY_POOL", "Input Domain Integrity", "Ending Pool <= Beginning Pool Guard", "MONEY", "FAIL", `Ending Pool Balance (${formatCmbsMoney(endingPoolBalance, currency)}) exceeds Beginning Pool Balance (${formatCmbsMoney(beginningPoolBalance, currency)}).`, [...getRef("endingPoolBalance"), ...getRef("beginningPoolBalance")], beginningPoolBalance, endingPoolBalance, true);
  }
  if (originalPoolBalance !== undefined && originalPoolBalance >= 0 && endingPoolBalance !== undefined && endingPoolBalance > originalPoolBalance + moneyTol) {
    pushCheck("CMBS_PREPAY_POOL", "Input Domain Integrity", "Ending Pool <= Original Pool Guard", "MONEY", "FAIL", `Ending Pool Balance (${formatCmbsMoney(endingPoolBalance, currency)}) exceeds Original Pool Balance (${formatCmbsMoney(originalPoolBalance, currency)}).`, [...getRef("endingPoolBalance"), ...getRef("originalPoolBalance")], originalPoolBalance, endingPoolBalance, true);
  }
  if (liquidatedDefaults !== undefined && liquidatedDefaults >= 0 && monthlyRealizedLoss !== undefined && monthlyRealizedLoss > liquidatedDefaults + moneyTol) {
    pushCheck("CMBS_DEFAULT_CREDIT", "Input Domain Integrity", "Monthly Realized Loss <= Liquidated Defaults Guard", "MONEY", "FAIL", `Monthly Realized Loss (${formatCmbsMoney(monthlyRealizedLoss, currency)}) exceeds Liquidated Defaults (${formatCmbsMoney(liquidatedDefaults, currency)}).`, [...getRef("monthlyRealizedLoss"), ...getRef("liquidatedDefaults")], liquidatedDefaults, monthlyRealizedLoss, true);
  }
  if (originalPoolBalance !== undefined && originalPoolBalance >= 0 && cumulativeRealizedLoss !== undefined && cumulativeRealizedLoss > originalPoolBalance + moneyTol) {
    pushCheck("CMBS_DEFAULT_CREDIT", "Input Domain Integrity", "Cumulative Realized Loss <= Original Pool Guard", "MONEY", "FAIL", `Cumulative Realized Loss (${formatCmbsMoney(cumulativeRealizedLoss, currency)}) exceeds Original Pool Balance (${formatCmbsMoney(originalPoolBalance, currency)}).`, [...getRef("cumulativeRealizedLoss"), ...getRef("originalPoolBalance")], originalPoolBalance, cumulativeRealizedLoss, true);
  }

  // ── 1. Prepayment Speed (CPR / PSA / SMM) & Pool Roll-Forward Proofs ──
  if (psaSpeed !== undefined && walaMonths !== undefined && cprPct !== undefined && psaSpeed >= 0 && walaMonths >= 0 && cprPct >= 0 && cprPct <= 100) {
    const expCprFromPsa = (psaSpeed / 100) * Math.min(walaMonths, 30) * 0.2;
    const diff = Math.abs(cprPct - expCprFromPsa);
    const fmtNum = (n: number) => (Number.isInteger(n) ? n.toFixed(0) : n.toFixed(2));
    pushCheck(
      "CMBS_PREPAY_POOL",
      "Prepayment Speed & Pool Roll-Forward",
      "SIFMA PSA Ramp to CPR Proof [PSA% × min(WALA, 30) × 0.2%]",
      "PCT",
      diff <= 0.08 ? "PASS" : "FAIL",
      `Expected CPR ${expCprFromPsa.toFixed(3)}% (${fmtNum(psaSpeed)}% PSA at WALA ${fmtNum(walaMonths)} mos) vs Reported ${cprPct.toFixed(3)}%.`,
      [...getRef("psaSpeed"), ...getRef("walaMonths"), ...getRef("cprPct")],
      expCprFromPsa,
      cprPct,
      diff > 0.5,
    );
  }

  let resolvedSmm = smmPct;
  if (cprPct !== undefined && cprPct >= 0 && cprPct <= 100) {
    const expSmm = (1 - Math.pow(1 - cprPct / 100, 1 / 12)) * 100;
    if (smmPct !== undefined && smmPct >= 0 && smmPct <= 100) {
      const diff = Math.abs(smmPct - expSmm);
      pushCheck(
        "CMBS_PREPAY_POOL",
        "Prepayment Speed & Pool Roll-Forward",
        "CPR-to-SMM Nonlinear Compounding Proof [1 − (1 − CPR)^(1/12)]",
        "PCT",
        diff <= 0.025 ? "PASS" : "FAIL",
        `Expected SMM ${expSmm.toFixed(4)}% from ${cprPct.toFixed(2)}% CPR vs Reported ${smmPct.toFixed(4)}%.`,
        [...getRef("cprPct"), ...getRef("smmPct")],
        expSmm,
        smmPct,
        diff > 0.1,
      );
    } else {
      resolvedSmm = expSmm;
    }
  }

  if (
    beginningPoolBalance !== undefined &&
    beginningPoolBalance > 0 &&
    scheduledPrincipal !== undefined &&
    scheduledPrincipal >= 0 &&
    resolvedSmm !== undefined &&
    resolvedSmm >= 0 &&
    unscheduledPrepayments !== undefined &&
    unscheduledPrepayments >= 0
  ) {
    const expPrepay = Math.max(0, beginningPoolBalance - scheduledPrincipal) * (resolvedSmm / 100);
    const diff = Math.abs(unscheduledPrepayments - expPrepay);
    const pTol = Math.max(moneyTol, Math.abs(expPrepay) * 0.015);
    pushCheck(
      "CMBS_PREPAY_POOL",
      "Prepayment Speed & Pool Roll-Forward",
      "Monthly Unscheduled Prepayment Proof [(Beg Bal − Sched Prin) × SMM]",
      "MONEY",
      diff <= pTol ? "PASS" : "FAIL",
      `Expected Monthly Prepayment ${formatCmbsMoney(expPrepay, currency)} ((${formatCmbsMoney(beginningPoolBalance, currency)} − ${formatCmbsMoney(scheduledPrincipal, currency)}) × ${resolvedSmm.toFixed(4)}%) vs Reported ${formatCmbsMoney(unscheduledPrepayments, currency)}.`,
      [...getRef("beginningPoolBalance"), ...getRef("scheduledPrincipal"), ...getRef("smmPct"), ...getRef("unscheduledPrepayments")],
      expPrepay,
      unscheduledPrepayments,
      diff > pTol * 4,
    );
  }

  const resolvedEndingPool =
    endingPoolBalance ??
    (beginningPoolBalance !== undefined && scheduledPrincipal !== undefined
      ? beginningPoolBalance - scheduledPrincipal - (unscheduledPrepayments ?? 0) - (liquidatedDefaults ?? 0)
      : undefined);
  if (
    beginningPoolBalance !== undefined &&
    scheduledPrincipal !== undefined &&
    endingPoolBalance !== undefined &&
    (unscheduledPrepayments !== undefined || liquidatedDefaults !== undefined)
  ) {
    const expEnd = beginningPoolBalance - scheduledPrincipal - (unscheduledPrepayments ?? 0) - (liquidatedDefaults ?? 0);
    const diff = Math.abs(endingPoolBalance - expEnd);
    pushCheck(
      "CMBS_PREPAY_POOL",
      "Prepayment Speed & Pool Roll-Forward",
      "Pool Balance Roll-Forward (Beg − Sched − Prepay − Defaults = End)",
      "MONEY",
      diff <= moneyTol ? "PASS" : "FAIL",
      `Expected Ending Pool ${formatCmbsMoney(expEnd, currency)} vs Reported ${formatCmbsMoney(endingPoolBalance, currency)}.`,
      [...getRef("beginningPoolBalance"), ...getRef("scheduledPrincipal"), ...getRef("unscheduledPrepayments"), ...getRef("liquidatedDefaults"), ...getRef("endingPoolBalance")],
      expEnd,
      endingPoolBalance,
      diff > moneyTol * 5,
    );
  }

  let resolvedPoolFactor = poolFactor;
  if (poolFactor !== undefined && originalPoolBalance !== undefined && originalPoolBalance <= 0) {
    pushCheck("CMBS_PREPAY_POOL", "Prepayment Speed & Pool Roll-Forward", "Original Pool Balance Denominator Guard (> 0)", "MONEY", "FAIL", `Pool Factor reported while Original Pool Balance (${formatCmbsMoney(originalPoolBalance, currency)}) <= 0.`, [...getRef("originalPoolBalance"), ...getRef("poolFactor")], 1, originalPoolBalance, true);
  } else if (resolvedEndingPool !== undefined && originalPoolBalance !== undefined && originalPoolBalance > 0) {
    const expFactor = resolvedEndingPool / originalPoolBalance;
    if (poolFactor !== undefined) {
      const diff = Math.abs(poolFactor - expFactor);
      pushCheck(
        "CMBS_PREPAY_POOL",
        "Prepayment Speed & Pool Roll-Forward",
        "Collateral Pool Factor Proof (Ending Pool / Original Pool)",
        "FACTOR",
        diff <= 0.002 ? "PASS" : "FAIL",
        `Expected Pool Factor ${expFactor.toFixed(4)} (${formatCmbsMoney(resolvedEndingPool, currency)} / ${formatCmbsMoney(originalPoolBalance, currency)}) vs Reported ${poolFactor.toFixed(4)}.`,
        [...getRef("endingPoolBalance"), ...getRef("originalPoolBalance"), ...getRef("poolFactor")],
        expFactor,
        poolFactor,
        diff > 0.01,
      );
    } else {
      resolvedPoolFactor = expFactor;
    }
  }

  // ── 2. Default (CDR / MDR), Loss Severity & Collateral Credit Quality ──
  let resolvedMdr = mdrPct;
  if (cdrPct !== undefined && cdrPct >= 0 && cdrPct <= 100) {
    const expMdr = (1 - Math.pow(1 - cdrPct / 100, 1 / 12)) * 100;
    if (mdrPct !== undefined && mdrPct >= 0 && mdrPct <= 100) {
      const diff = Math.abs(mdrPct - expMdr);
      pushCheck(
        "CMBS_DEFAULT_CREDIT",
        "Default, Loss Severity & Credit",
        "CDR-to-MDR Nonlinear Compounding Proof [1 − (1 − CDR)^(1/12)]",
        "PCT",
        diff <= 0.025 ? "PASS" : "FAIL",
        `Expected MDR ${expMdr.toFixed(4)}% from ${cdrPct.toFixed(2)}% CDR vs Reported ${mdrPct.toFixed(4)}%.`,
        [...getRef("cdrPct"), ...getRef("mdrPct")],
        expMdr,
        mdrPct,
        diff > 0.1,
      );
    } else {
      resolvedMdr = expMdr;
    }
  }

  if (lossSeverityPct !== undefined && recoveryRatePct !== undefined && lossSeverityPct >= 0 && recoveryRatePct >= 0) {
    const expSev = 100 - recoveryRatePct;
    const diff = Math.abs(lossSeverityPct - expSev);
    pushCheck(
      "CMBS_DEFAULT_CREDIT",
      "Default, Loss Severity & Credit",
      "Loss Severity / Recovery Complement (LGD + Recovery = 100%)",
      "PCT",
      diff <= 0.1 ? "PASS" : "FAIL",
      `Expected Loss Severity ${expSev.toFixed(2)}% (100% − Recovery ${recoveryRatePct.toFixed(2)}%) vs Reported ${lossSeverityPct.toFixed(2)}%.`,
      [...getRef("lossSeverityPct"), ...getRef("recoveryRatePct")],
      expSev,
      lossSeverityPct,
      diff > 0.5,
    );
  }

  if (liquidatedDefaults !== undefined && liquidatedDefaults >= 0 && lossSeverityPct !== undefined && lossSeverityPct >= 0 && monthlyRealizedLoss !== undefined && monthlyRealizedLoss >= 0) {
    const expLoss = liquidatedDefaults * (lossSeverityPct / 100);
    const diff = Math.abs(monthlyRealizedLoss - expLoss);
    const lTol = Math.max(moneyTol, Math.abs(expLoss) * 0.015);
    pushCheck(
      "CMBS_DEFAULT_CREDIT",
      "Default, Loss Severity & Credit",
      "Monthly Realized Loss Proof (Liquidated Defaults × Loss Severity)",
      "MONEY",
      diff <= lTol ? "PASS" : "FAIL",
      `Expected Realized Loss ${formatCmbsMoney(expLoss, currency)} (${formatCmbsMoney(liquidatedDefaults, currency)} × ${lossSeverityPct.toFixed(2)}%) vs Reported ${formatCmbsMoney(monthlyRealizedLoss, currency)}.`,
      [...getRef("liquidatedDefaults"), ...getRef("lossSeverityPct"), ...getRef("monthlyRealizedLoss")],
      expLoss,
      monthlyRealizedLoss,
      diff > lTol * 4,
    );
  }

  let resolvedCumLossPct = cumulativeLossPct;
  if (cumulativeLossPct !== undefined && originalPoolBalance !== undefined && originalPoolBalance <= 0) {
    pushCheck("CMBS_DEFAULT_CREDIT", "Default, Loss Severity & Credit", "Cumulative Loss Denominator Guard (Original Pool > 0)", "MONEY", "FAIL", `Cumulative Loss (${cumulativeLossPct.toFixed(2)}%) reported while Original Pool Balance (${formatCmbsMoney(originalPoolBalance, currency)}) <= 0.`, [...getRef("originalPoolBalance"), ...getRef("cumulativeLossPct")], 1, originalPoolBalance, true);
  } else if (cumulativeRealizedLoss !== undefined && cumulativeRealizedLoss >= 0 && originalPoolBalance !== undefined && originalPoolBalance > 0) {
    const expCumPct = (cumulativeRealizedLoss / originalPoolBalance) * 100;
    if (cumulativeLossPct !== undefined) {
      const diff = Math.abs(cumulativeLossPct - expCumPct);
      pushCheck(
        "CMBS_DEFAULT_CREDIT",
        "Default, Loss Severity & Credit",
        "Cumulative Net Loss Rate Proof (Cum Losses / Original Pool)",
        "PCT",
        diff <= 0.05 ? "PASS" : "FAIL",
        `Expected Cumulative Loss ${expCumPct.toFixed(3)}% (${formatCmbsMoney(cumulativeRealizedLoss, currency)} / ${formatCmbsMoney(originalPoolBalance, currency)}) vs Reported ${cumulativeLossPct.toFixed(3)}%.`,
        [...getRef("cumulativeRealizedLoss"), ...getRef("originalPoolBalance"), ...getRef("cumulativeLossPct")],
        expCumPct,
        cumulativeLossPct,
        diff > 0.25,
      );
    } else {
      resolvedCumLossPct = expCumPct;
    }
  }

  if (delinquency60PlusPct !== undefined) {
    const failCap = Math.max(12.0, maxDelinqPct * 2.0);
    const isFail = delinquency60PlusPct > failCap;
    const status = isFail ? "FAIL" : delinquency60PlusPct > maxDelinqPct ? "WARNING" : "PASS";
    pushCheck(
      "CMBS_DEFAULT_CREDIT",
      "Default, Loss Severity & Credit",
      `60+ Day Delinquency / Special Servicing Cap (<= ${maxDelinqPct.toFixed(1)}%)`,
      "PCT",
      status,
      `60+ Day Delinquency / Special Servicing Rate is ${delinquency60PlusPct.toFixed(2)}% vs watch cap ${maxDelinqPct.toFixed(1)}% (FAIL > ${failCap.toFixed(1)}%).`,
      getRef("delinquency60PlusPct"),
      maxDelinqPct,
      delinquency60PlusPct,
      isFail,
    );
  }

  // Net WAC & Excess Spread
  let resolvedNetWac = netWacPct;
  if (grossWacPct !== undefined && servicingFeePct !== undefined) {
    const expNetWac = grossWacPct - servicingFeePct - (trusteeFeePct ?? 0);
    if (netWacPct !== undefined) {
      const diff = Math.abs(netWacPct - expNetWac);
      pushCheck(
        "CMBS_DEFAULT_CREDIT",
        "Collateral Quality & Excess Spread",
        "Net WAC / Pass-Through Bridge (Gross WAC − Servicing − Trustee Fee)",
        "PCT",
        diff <= 0.03 ? "PASS" : "FAIL",
        `Expected Net WAC ${expNetWac.toFixed(3)}% (${grossWacPct.toFixed(3)}% − ${servicingFeePct.toFixed(3)}%${trusteeFeePct !== undefined ? ` − ${trusteeFeePct.toFixed(3)}%` : ""}) vs Reported ${netWacPct.toFixed(3)}%.`,
        [...getRef("grossWacPct"), ...getRef("servicingFeePct"), ...getRef("trusteeFeePct"), ...getRef("netWacPct")],
        expNetWac,
        netWacPct,
        diff > 0.15,
      );
    } else {
      resolvedNetWac = expNetWac;
    }
  }

  let resolvedExcessSpread = excessSpreadPct;
  if (resolvedNetWac !== undefined && waBondCouponPct !== undefined) {
    const expSpread = resolvedNetWac - waBondCouponPct;
    if (excessSpreadPct !== undefined) {
      const diff = Math.abs(excessSpreadPct - expSpread);
      pushCheck(
        "CMBS_DEFAULT_CREDIT",
        "Collateral Quality & Excess Spread",
        "Excess Spread Proof (Net WAC − WA Bond Coupon)",
        "PCT",
        diff <= 0.03 ? "PASS" : "FAIL",
        `Expected Excess Spread ${expSpread.toFixed(3)}% (Net WAC ${resolvedNetWac.toFixed(3)}% − WA Coupon ${waBondCouponPct.toFixed(3)}%) vs Reported ${excessSpreadPct.toFixed(3)}%.`,
        [...getRef("netWacPct"), ...getRef("waBondCouponPct"), ...getRef("excessSpreadPct")],
        expSpread,
        excessSpreadPct,
        diff > 0.15,
      );
    } else {
      resolvedExcessSpread = expSpread;
    }
  }
  if (resolvedExcessSpread !== undefined) {
    const isFail = resolvedExcessSpread < -0.5;
    const status = isFail ? "FAIL" : resolvedExcessSpread < 0 ? "WARNING" : "PASS";
    pushCheck(
      "CMBS_DEFAULT_CREDIT",
      "Collateral Quality & Excess Spread",
      "Positive Excess Spread Cushion (>= 0.00%)",
      "PCT",
      status,
      `Deal Excess Spread is ${resolvedExcessSpread.toFixed(3)}% (negative carry watch < 0%, FAIL < -0.50%).`,
      getRef("excessSpreadPct").length > 0 ? getRef("excessSpreadPct") : [...getRef("netWacPct"), ...getRef("waBondCouponPct")],
      0,
      resolvedExcessSpread,
      isFail,
    );
  }

  // CMBS NOI Debt Yield, WA DSCR & WA LTV (RT140-07: zero-denominator guard + evaluate floor on verified expDy!)
  let resolvedDebtYield = debtYieldPct;
  const dyBase = resolvedEndingPool ?? originalPoolBalance;
  if (debtYieldPct !== undefined && dyBase !== undefined && dyBase <= 0) {
    pushCheck("CMBS_DEFAULT_CREDIT", "Collateral Quality & Excess Spread", "Debt Yield Denominator Guard (Pool Balance > 0)", "MONEY", "FAIL", `Debt Yield (${debtYieldPct.toFixed(2)}%) reported while Pool Balance (${formatCmbsMoney(dyBase, currency)}) <= 0.`, [...getRef("endingPoolBalance"), ...getRef("originalPoolBalance"), ...getRef("debtYieldPct")], 1, dyBase, true);
    resolvedDebtYield = undefined;
  } else if (poolNoi !== undefined && poolNoi >= 0 && dyBase !== undefined && dyBase > 0) {
    const expDy = (poolNoi / dyBase) * 100;
    resolvedDebtYield = expDy;
    if (debtYieldPct !== undefined) {
      const diff = Math.abs(debtYieldPct - expDy);
      pushCheck(
        "CMBS_DEFAULT_CREDIT",
        "Collateral Quality & Excess Spread",
        "CMBS Debt Yield Proof (Pool NOI / Pool Balance)",
        "PCT",
        diff <= 0.08 ? "PASS" : "FAIL",
        `Expected Debt Yield ${expDy.toFixed(2)}% (${formatCmbsMoney(poolNoi, currency)} / ${formatCmbsMoney(dyBase, currency)}) vs Reported ${debtYieldPct.toFixed(2)}%.`,
        [...getRef("poolNoi"), ...getRef("endingPoolBalance"), ...getRef("originalPoolBalance"), ...getRef("debtYieldPct")],
        expDy,
        debtYieldPct,
        diff > 0.4,
      );
    }
  }
  if (resolvedDebtYield !== undefined) {
    const failFloor = Math.min(6.0, minDebtYieldPct * 0.75);
    const isFail = resolvedDebtYield < failFloor;
    const status = isFail ? "FAIL" : resolvedDebtYield < minDebtYieldPct ? "WARNING" : "PASS";
    pushCheck(
      "CMBS_DEFAULT_CREDIT",
      "Collateral Quality & Excess Spread",
      `CMBS Minimum Debt Yield Floor (>= ${minDebtYieldPct.toFixed(1)}%)`,
      "PCT",
      status,
      `Pool Debt Yield is ${resolvedDebtYield.toFixed(2)}% vs underwriting floor ${minDebtYieldPct.toFixed(1)}% (FAIL < ${failFloor.toFixed(1)}%).`,
      getRef("debtYieldPct").length > 0 ? getRef("debtYieldPct") : [...getRef("poolNoi"), ...getRef("endingPoolBalance")],
      minDebtYieldPct,
      resolvedDebtYield,
      isFail,
    );
  }
  if (waDscrX !== undefined) {
    const critical = waDscrX < 1.0;
    const status = critical ? "FAIL" : waDscrX < minDscr ? "WARNING" : "PASS";
    pushCheck(
      "CMBS_DEFAULT_CREDIT",
      "Collateral Quality & Excess Spread",
      `Pool Weighted-Average DSCR Floor (>= ${minDscr.toFixed(2)}x, Hard Floor 1.00x)`,
      "MULT",
      status,
      `Pool WA DSCR is ${waDscrX.toFixed(2)}x vs covenant target ${minDscr.toFixed(2)}x (CRITICAL FAIL < 1.00x).`,
      getRef("waDscrX"),
      critical ? 1.0 : minDscr,
      waDscrX,
      critical,
    );
  }
  if (waLtvPct !== undefined) {
    const failCap = Math.max(90.0, maxLtvPct + 15.0);
    const isFail = waLtvPct > failCap;
    const status = isFail ? "FAIL" : waLtvPct > maxLtvPct ? "WARNING" : "PASS";
    pushCheck(
      "CMBS_DEFAULT_CREDIT",
      "Collateral Quality & Excess Spread",
      `Pool Weighted-Average LTV Cap (<= ${maxLtvPct.toFixed(1)}%)`,
      "PCT",
      status,
      `Pool WA LTV is ${waLtvPct.toFixed(2)}% vs cap ${maxLtvPct.toFixed(1)}% (FAIL > ${failCap.toFixed(1)}%).`,
      getRef("waLtvPct"),
      maxLtvPct,
      waLtvPct,
      isFail,
    );
  }

  // ── 3. Credit Enhancement (CE) & Breakeven Default Analysis ──
  const resolvedTotalCe =
    totalCreditEnhancementPct ??
    (subordinationPct !== undefined ? subordinationPct + (ocPct ?? 0) + (reserveAcctPct ?? 0) : undefined);
  if (subordinationPct !== undefined && totalCreditEnhancementPct !== undefined && (ocPct !== undefined || reserveAcctPct !== undefined)) {
    const expCe = subordinationPct + (ocPct ?? 0) + (reserveAcctPct ?? 0);
    const diff = Math.abs(totalCreditEnhancementPct - expCe);
    pushCheck(
      "CMBS_TRANCHE_WATERFALL",
      "Credit Enhancement & Breakeven",
      "Total Credit Enhancement Bridge (Subordination + OC + Reserve)",
      "PCT",
      diff <= 0.08 ? "PASS" : "FAIL",
      `Expected Total CE ${expCe.toFixed(2)}% (Subord ${subordinationPct.toFixed(2)}%${ocPct !== undefined ? ` + OC ${ocPct.toFixed(2)}%` : ""}${reserveAcctPct !== undefined ? ` + Reserve ${reserveAcctPct.toFixed(2)}%` : ""}) vs Reported ${totalCreditEnhancementPct.toFixed(2)}%.`,
      [...getRef("subordinationPct"), ...getRef("ocPct"), ...getRef("reserveAcctPct"), ...getRef("totalCreditEnhancementPct")],
      expCe,
      totalCreditEnhancementPct,
      diff > 0.5,
    );
  } else if (subordinationPct !== undefined && totalCreditEnhancementPct !== undefined && totalCreditEnhancementPct < subordinationPct - 0.08) {
    // RT140-07: Total Credit Enhancement cannot be less than Subordination when OC/Reserve are absent!
    pushCheck(
      "CMBS_TRANCHE_WATERFALL",
      "Credit Enhancement & Breakeven",
      "Total Credit Enhancement >= Subordination Coherence Guard",
      "PCT",
      "FAIL",
      `Total Credit Enhancement (${totalCreditEnhancementPct.toFixed(2)}%) is less than Senior Subordination (${subordinationPct.toFixed(2)}%).`,
      [...getRef("subordinationPct"), ...getRef("totalCreditEnhancementPct")],
      subordinationPct,
      totalCreditEnhancementPct,
      true,
    );
  }
  if (resolvedTotalCe !== undefined) {
    const critical = resolvedTotalCe < Math.min(5.0, minSeniorCePct);
    const status = critical ? "FAIL" : resolvedTotalCe < minSeniorCePct ? "WARNING" : "PASS";
    pushCheck(
      "CMBS_TRANCHE_WATERFALL",
      "Credit Enhancement & Breakeven",
      `Senior Credit Enhancement Cushion Floor (>= ${minSeniorCePct.toFixed(1)}%)`,
      "PCT",
      status,
      `Senior Credit Enhancement is ${resolvedTotalCe.toFixed(2)}% vs minimum cushion ${minSeniorCePct.toFixed(1)}% (CRITICAL FAIL < ${Math.min(5.0, minSeniorCePct).toFixed(1)}%).`,
      getRef("totalCreditEnhancementPct").length > 0 ? getRef("totalCreditEnhancementPct") : getRef("subordinationPct"),
      minSeniorCePct,
      resolvedTotalCe,
      critical,
    );
  }

  // RT140-09: Accept either capped 100% or uncapped mathematical CE/Severity when rawBe > 100%!
  let resolvedBreakeven = breakevenDefaultPct;
  if (resolvedTotalCe !== undefined && lossSeverityPct !== undefined && lossSeverityPct > 0) {
    const rawBe = resolvedTotalCe / (lossSeverityPct / 100);
    const cappedBe = Math.min(100, rawBe);
    if (breakevenDefaultPct !== undefined) {
      const diffRaw = Math.abs(breakevenDefaultPct - rawBe);
      const diffCap = Math.abs(breakevenDefaultPct - cappedBe);
      const ok = diffCap <= 0.15 || (rawBe > 100 && diffRaw <= 0.15);
      const shownExp = rawBe > 100 && diffRaw < diffCap ? rawBe : cappedBe;
      pushCheck(
        "CMBS_TRANCHE_WATERFALL",
        "Credit Enhancement & Breakeven",
        "Tranche Breakeven Cumulative Default Proof (CE % / Loss Severity %)",
        "PCT",
        ok ? "PASS" : "FAIL",
        `Expected Breakeven Cumulative Default ${shownExp.toFixed(2)}%${rawBe > 100 ? " (exceeds 100% — loss-free even at 100% default)" : ""} (CE ${resolvedTotalCe.toFixed(2)}% / Severity ${lossSeverityPct.toFixed(2)}%) vs Reported ${breakevenDefaultPct.toFixed(2)}%.`,
        [...getRef("totalCreditEnhancementPct"), ...getRef("subordinationPct"), ...getRef("lossSeverityPct"), ...getRef("breakevenDefaultPct")],
        shownExp,
        breakevenDefaultPct,
        !ok && Math.min(diffRaw, diffCap) > 1.0,
      );
    } else {
      resolvedBreakeven = cappedBe;
    }
  }

  // ── 4. Multi-Tranche CMBS / RMBS Capital Stack Verification (P&I vs IO Isolation!) ──
  const piTranches = tranches.filter((t) => !t.isIoClass);
  const ioTranches = tranches.filter((t) => t.isIoClass);
  let trancheTotalOrigBal: number | undefined;
  let trancheTotalCurrBal: number | undefined;
  let trancheWaCouponPct: number | undefined;
  let trancheWaWalYrs: number | undefined;

  if (tranches.length > 0) {
    // RT140-07: Complete per-tranche non-negative, factor, balance, WAL, coupon, subordination & loss bounds guard!
    const badTr: string[] = [];
    for (const t of tranches) {
      if (t.originalBalance !== undefined && t.originalBalance < 0) badTr.push(`${t.trancheName} OrigBal < 0`);
      if (t.currentBalance !== undefined && t.currentBalance < 0) badTr.push(`${t.trancheName} CurrBal < 0`);
      if (t.originalBalance !== undefined && t.currentBalance !== undefined && t.currentBalance > t.originalBalance + moneyTol) {
        badTr.push(`${t.trancheName} CurrBal (${formatCmbsMoney(t.currentBalance, currency)}) > OrigBal (${formatCmbsMoney(t.originalBalance, currency)})`);
      }
      if (t.couponPct !== undefined && (t.couponPct < 0 || t.couponPct > 100)) badTr.push(`${t.trancheName} Coupon ${t.couponPct.toFixed(2)}% outside [0,100%]`);
      if (t.walYrs !== undefined && t.walYrs < 0) badTr.push(`${t.trancheName} WAL < 0`);
      if (t.subordinationPct !== undefined && (t.subordinationPct < 0 || t.subordinationPct > 100)) {
        badTr.push(`${t.trancheName} Subord ${t.subordinationPct.toFixed(2)}% outside [0,100%]`);
      }
      if (t.realizedLoss !== undefined && t.realizedLoss < 0) badTr.push(`${t.trancheName} Realized Loss < 0`);
      if (t.realizedLoss !== undefined && t.originalBalance !== undefined && t.realizedLoss > t.originalBalance + moneyTol) {
        badTr.push(`${t.trancheName} Realized Loss (${formatCmbsMoney(t.realizedLoss, currency)}) > OrigBal`);
      }
      if (t.poolFactor !== undefined && (t.poolFactor < 0 || t.poolFactor > 1.005)) badTr.push(`${t.trancheName} Factor ${t.poolFactor.toFixed(4)} outside [0,1]`);
    }
    if (badTr.length > 0) {
      pushCheck(
        "CMBS_TRANCHE_WATERFALL",
        "Tranche Capital Stack",
        "Per-Tranche Non-Negative Balance, Factor & Loss Bounds Guard",
        "MULT",
        "FAIL",
        `Invalid tranche values on ${badTr.length} item(s): ${badTr.join("; ")}.`,
        tranches.flatMap((t) => Object.values(t.refs ?? {}).filter((x): x is CmbsCellRef => Boolean(x))).slice(0, 6),
        0,
        badTr.length,
        true,
      );
    }

    // Duplicate tranche guard
    const seenTr = new Map<string, number>();
    const dupes: string[] = [];
    for (const t of tranches) {
      const k = t.trancheName.toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
      const prev = seenTr.get(k) ?? 0;
      seenTr.set(k, prev + 1);
      if (prev === 1) dupes.push(t.trancheName);
    }
    if (dupes.length > 0) {
      pushCheck(
        "CMBS_TRANCHE_WATERFALL",
        "Tranche Capital Stack",
        "Duplicate Tranche Class Integrity Guard",
        "MULT",
        "FAIL",
        `Detected duplicate tranche class(es) in waterfall: ${dupes.join(", ")}.`,
        tranches.flatMap((t) => Object.values(t.refs ?? {}).filter((x): x is CmbsCellRef => Boolean(x))).slice(0, 6),
        0,
        dupes.length,
        true,
      );
    }

    // Per-tranche Factor Proof: Factor = Current / Original
    const badFac: string[] = [];
    let facChecked = 0;
    for (const t of tranches) {
      if (t.originalBalance !== undefined && t.originalBalance > 0 && t.currentBalance !== undefined && t.poolFactor !== undefined) {
        facChecked++;
        const expF = t.currentBalance / t.originalBalance;
        if (Math.abs(t.poolFactor - expF) > 0.003) {
          badFac.push(`${t.trancheName} (exp ${expF.toFixed(4)} vs ${t.poolFactor.toFixed(4)})`);
        }
      }
    }
    if (facChecked >= 1) {
      pushCheck(
        "CMBS_TRANCHE_WATERFALL",
        "Tranche Capital Stack",
        "Per-Tranche Pool Factor Proof (Current Balance / Original Balance)",
        "FACTOR",
        badFac.length === 0 ? "PASS" : "FAIL",
        badFac.length === 0
          ? `All ${facChecked} tranche(s) reconcile exactly on Current/Original Pool Factor.`
          : `Tranche pool factor break on ${badFac.length} class(es): ${badFac.join("; ")}.`,
        tranches.map((t) => t.refs?.poolFactor).filter((x): x is CmbsCellRef => Boolean(x)),
        0,
        badFac.length,
        badFac.length > 0,
      );
    }

    if (piTranches.length > 0) {
      if (piTranches.some((t) => t.originalBalance !== undefined)) {
        trancheTotalOrigBal = piTranches.reduce((s, t) => s + (t.originalBalance ?? 0), 0);
        if (originalPoolBalance !== undefined) {
          const diff = Math.abs(trancheTotalOrigBal - originalPoolBalance);
          pushCheck(
            "CMBS_TRANCHE_WATERFALL",
            "Tranche Capital Stack",
            "P&I Tranche Original Balances Foot to Original Pool (Excl. IO Notional)",
            "MONEY",
            diff <= moneyTol ? "PASS" : "FAIL",
            `Sum of ${piTranches.length} P&I tranche original balances (${formatCmbsMoney(trancheTotalOrigBal, currency)}) vs Original Pool (${formatCmbsMoney(originalPoolBalance, currency)}).`,
            [...getRef("originalPoolBalance"), ...piTranches.map((t) => t.refs?.originalBalance).filter((x): x is CmbsCellRef => Boolean(x))],
            originalPoolBalance,
            trancheTotalOrigBal,
            diff > moneyTol * 5,
          );
        }
      }
      if (piTranches.some((t) => t.currentBalance !== undefined)) {
        trancheTotalCurrBal = piTranches.reduce((s, t) => s + (t.currentBalance ?? 0), 0);
        if (resolvedEndingPool !== undefined) {
          const diff = Math.abs(trancheTotalCurrBal - resolvedEndingPool);
          pushCheck(
            "CMBS_TRANCHE_WATERFALL",
            "Tranche Capital Stack",
            "P&I Tranche Current Balances Foot to Current Pool (Excl. IO Notional)",
            "MONEY",
            diff <= moneyTol ? "PASS" : "FAIL",
            `Sum of ${piTranches.length} P&I tranche current balances (${formatCmbsMoney(trancheTotalCurrBal, currency)}) vs Ending Pool (${formatCmbsMoney(resolvedEndingPool, currency)}).`,
            [...getRef("endingPoolBalance"), ...piTranches.map((t) => t.refs?.currentBalance).filter((x): x is CmbsCellRef => Boolean(x))],
            resolvedEndingPool,
            trancheTotalCurrBal,
            diff > moneyTol * 5,
          );
        }
      }

      // RT140-01 & RT140-02: Pari-passu-aware & seniority-ranked Subordination Waterfall Proof (never accepts stale original subord on current column!)
      if (piTranches.length >= 2 && trancheTotalCurrBal && trancheTotalCurrBal > 0) {
        const rankedPi = piTranches.map((t, idx) => ({ t, idx, rank: trancheSeniorityRank(t) }));
        const hasDistinctRanks = new Set(rankedPi.map((x) => x.rank)).size >= 2;
        const badSub: string[] = [];
        let subChecked = 0;
        for (let i = 0; i < rankedPi.length; i++) {
          const item = rankedPi[i]!;
          const t = item.t;
          if (t.subordinationPct === undefined) continue;
          subChecked++;
          const strictlyJunior = hasDistinctRanks
            ? rankedPi.filter((j) => j.rank > item.rank).map((j) => j.t)
            : piTranches.slice(i + 1);
          const juniorCurr = strictlyJunior.reduce((s, j) => s + (j.currentBalance ?? 0), 0);
          const expSubCurr = (juniorCurr / trancheTotalCurrBal) * 100;
          const juniorOrig =
            trancheTotalOrigBal && trancheTotalOrigBal > 0
              ? strictlyJunior.reduce((s, j) => s + (j.originalBalance ?? 0), 0)
              : undefined;
          const expSubOrig =
            juniorOrig !== undefined && trancheTotalOrigBal && trancheTotalOrigBal > 0
              ? (juniorOrig / trancheTotalOrigBal) * 100
              : undefined;
          const expectedSub = isOrigSubordHeader && expSubOrig !== undefined ? expSubOrig : expSubCurr;
          if (Math.abs(t.subordinationPct - expectedSub) > 0.25) {
            badSub.push(`${t.trancheName} (exp ${expectedSub.toFixed(2)}% vs ${t.subordinationPct.toFixed(2)}%)`);
          }
        }
        if (subChecked >= 1) {
          pushCheck(
            "CMBS_TRANCHE_WATERFALL",
            "Tranche Capital Stack",
            `Reverse-Sequential Subordination Waterfall Proof (${isOrigSubordHeader ? "Original" : "Current"} Junior Balances / Pool)`,
            "PCT",
            badSub.length === 0 ? "PASS" : "FAIL",
            badSub.length === 0
              ? `All ${subChecked} P&I tranche(s) reconcile exactly on ${isOrigSubordHeader ? "original" : "current"} structural subordination.`
              : `Subordination credit enhancement break on ${badSub.length} tranche(s): ${badSub.join("; ")}.`,
            piTranches.map((t) => t.refs?.subordinationPct).filter((x): x is CmbsCellRef => Boolean(x)),
            0,
            badSub.length,
            badSub.length > 0,
          );
        }

        // RT140-01: CRITICAL Reverse-Sequential Loss Allocation Guard (pari-passu & reverse-order safe!)
        // No senior tranche may take a Principal Write-Down while a STRICTLY MORE JUNIOR tranche still has positive balance!
        const priorityViolations: string[] = [];
        for (let i = 0; i < rankedPi.length; i++) {
          const item = rankedPi[i]!;
          const sen = item.t;
          if ((sen.realizedLoss ?? 0) > moneyTol) {
            const strictlyJunior = hasDistinctRanks
              ? rankedPi.filter((j) => j.rank > item.rank).map((j) => j.t)
              : piTranches.slice(i + 1);
            const survivingJuniors = strictlyJunior.filter((j) => (j.currentBalance ?? 0) > moneyTol);
            if (survivingJuniors.length > 0) {
              priorityViolations.push(
                `${sen.trancheName} wrote down ${formatCmbsMoney(sen.realizedLoss!, currency)} while junior ${survivingJuniors.map((j) => `${j.trancheName} (${formatCmbsMoney(j.currentBalance!, currency)})`).join(", ")} remains un-wiped`,
              );
            }
          }
        }
        if (piTranches.some((t) => t.realizedLoss !== undefined)) {
          pushCheck(
            "CMBS_TRANCHE_WATERFALL",
            "Tranche Capital Stack",
            "Reverse-Sequential Principal Loss Priority Guard (Zero Senior Write-Down Over Live Junior)",
            "MULT",
            priorityViolations.length === 0 ? "PASS" : "FAIL",
            priorityViolations.length === 0
              ? `Realized principal write-downs strictly respect reverse-sequential subordination priority.`
              : `CRITICAL WATERFALL PRIORITY VIOLATION: ${priorityViolations.join("; ")}.`,
            piTranches.flatMap((t) => [t.refs?.realizedLoss, t.refs?.currentBalance].filter((x): x is CmbsCellRef => Boolean(x))).slice(0, 6),
            0,
            priorityViolations.length,
            priorityViolations.length > 0,
          );
        }
      }

      // Weighted-Average P&I Tranche Coupon & WAL
      const cpnWeight = piTranches.reduce((s, t) => s + (t.couponPct !== undefined ? Math.max(0, t.currentBalance ?? t.originalBalance ?? 0) : 0), 0);
      if (cpnWeight > 0) {
        trancheWaCouponPct =
          piTranches.reduce(
            (s, t) => s + (t.couponPct !== undefined ? Math.max(0, t.currentBalance ?? t.originalBalance ?? 0) * t.couponPct : 0),
            0,
          ) / cpnWeight;
        if (waBondCouponPct !== undefined) {
          const diff = Math.abs(trancheWaCouponPct - waBondCouponPct);
          pushCheck(
            "CMBS_TRANCHE_WATERFALL",
            "Tranche Capital Stack",
            "P&I Tranche Weighted-Average Coupon Foots to Summary WA Bond Coupon",
            "PCT",
            diff <= 0.08 ? "PASS" : "FAIL",
            `Computed P&I WA Coupon ${trancheWaCouponPct.toFixed(3)}% vs Summary WA Bond Coupon ${waBondCouponPct.toFixed(3)}%.`,
            [...getRef("waBondCouponPct"), ...piTranches.map((t) => t.refs?.couponPct).filter((x): x is CmbsCellRef => Boolean(x))],
            waBondCouponPct,
            trancheWaCouponPct,
            diff > 0.3,
          );
        }
      }
      const walWeight = piTranches.reduce((s, t) => s + (t.walYrs !== undefined ? Math.max(0, t.currentBalance ?? t.originalBalance ?? 0) : 0), 0);
      if (walWeight > 0) {
        trancheWaWalYrs =
          piTranches.reduce(
            (s, t) => s + (t.walYrs !== undefined ? Math.max(0, t.currentBalance ?? t.originalBalance ?? 0) * t.walYrs : 0),
            0,
          ) / walWeight;
      }
    }
  }

  if (checks.length === 0) {
    warnings.push("Insufficient paired CMBS/RMBS Prepayment, Loss Waterfall, or Tranche Capital Stack fields to run cross-checking proofs.");
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        currency,
        trancheCount: tranches.length,
        piTrancheCount: piTranches.length,
        ioTrancheCount: ioTranches.length,
        cmbsScore: 0,
        cmbsGrade: "F",
      },
      checks: [],
      tranches,
      warnings,
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CmbsRmbsAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let rawScore = Math.round(((passCount + warningCount * 0.5) / checks.length) * 100);
  if (criticalBreach) rawScore = Math.min(rawScore, 40);
  else if (failCount > 0) rawScore = Math.min(rawScore, 69);
  const cmbsScore = Math.max(0, Math.min(100, rawScore));
  const cmbsGrade: CmbsRmbsMetrics["cmbsGrade"] =
    cmbsScore >= 97 ? "A+" : cmbsScore >= 90 ? "A" : cmbsScore >= 85 ? "B+" : cmbsScore >= 80 ? "B" : cmbsScore >= 70 ? "C" : cmbsScore >= 55 ? "D" : "F";

  return {
    version: CROSSFOOT_VERSION,
    sourceName,
    sourceKind,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency,
      originalPoolBalance,
      beginningPoolBalance,
      scheduledPrincipal,
      unscheduledPrepayments,
      liquidatedDefaults,
      endingPoolBalance: resolvedEndingPool,
      poolFactor: resolvedPoolFactor,
      cprPct,
      smmPct: resolvedSmm,
      psaSpeed,
      walaMonths,
      wamMonths,
      cdrPct,
      mdrPct: resolvedMdr,
      lossSeverityPct,
      recoveryRatePct,
      monthlyRealizedLoss,
      cumulativeRealizedLoss,
      cumulativeLossPct: resolvedCumLossPct,
      delinquency60PlusPct,
      grossWacPct,
      servicingFeePct,
      trusteeFeePct,
      netWacPct: resolvedNetWac,
      waBondCouponPct,
      excessSpreadPct: resolvedExcessSpread,
      poolNoi,
      debtYieldPct: resolvedDebtYield,
      waDscrX,
      waLtvPct,
      subordinationPct,
      ocPct,
      reserveAcctPct,
      totalCreditEnhancementPct: resolvedTotalCe,
      breakevenDefaultPct: resolvedBreakeven,
      trancheCount: tranches.length,
      piTrancheCount: piTranches.length,
      ioTrancheCount: ioTranches.length,
      trancheTotalOrigBal,
      trancheTotalCurrBal,
      trancheWaCouponPct,
      trancheWaWalYrs,
      cmbsScore,
      cmbsGrade,
    },
    checks,
    tranches,
    warnings,
  };
}

export function renderCmbsRmbsMarkdown(
  report: CmbsRmbsAuditReport,
  engagement?: EngagementMetadata,
): string {
  const cleanMd = (s: string) =>
    s
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
      .replace(/\|/g, "\\|")
      .replace(/\r?\n/g, " ")
      .trim();

  const m = report.metrics;
  const ccy = m.currency || "USD";
  const fm = (v?: number) => (v !== undefined && Number.isFinite(v) ? formatCmbsMoney(v, ccy) : "—");
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fx = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");
  const ff = (v?: number) => (v !== undefined && Number.isFinite(v) ? v.toFixed(4) : "—");

  const lines: string[] = [
    `# Crossfoot Institutional CMBS / RMBS Prepayment (CPR/PSA/SMM), Loss Waterfall & Subordination Audit`,
    ``,
    `- **Source:** ${cleanMd(report.sourceName)} (${report.sourceKind.toUpperCase()})`,
    `- **Engine:** Crossfoot v${report.version}`,
    ...(engagement?.clientName ? [`- **Deal / Trust:** ${cleanMd(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Remittance Period:** ${cleanMd(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy ? [`- **Prepared By:** ${cleanMd(engagement.preparedBy)}`] : []),
    ...(engagement?.reviewer ? [`- **Reviewer:** ${cleanMd(engagement.reviewer)}`] : []),
    `- **Verdict:** **${report.overallStatus}** · Score **${m.cmbsScore}/100 (${m.cmbsGrade})** · ${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail`,
    ``,
    `## Key Structured Credit, Prepayment & Credit Enhancement Metrics (${ccy})`,
    `- **Original Pool / Ending Pool / Pool Factor:** ${fm(m.originalPoolBalance)} / ${fm(m.endingPoolBalance)} / ${ff(m.poolFactor)}`,
    `- **Prepayment Speed (CPR / SMM / PSA / WALA):** ${fp(m.cprPct)} / ${m.smmPct !== undefined && Number.isFinite(m.smmPct) ? `${m.smmPct.toFixed(4)}%` : "—"} / ${m.psaSpeed !== undefined && Number.isFinite(m.psaSpeed) ? `${m.psaSpeed.toFixed(0)}% PSA` : "—"} / ${m.walaMonths !== undefined && Number.isFinite(m.walaMonths) ? `${m.walaMonths.toFixed(0)} mos` : "—"}`,
    `- **Defaults & Severity (CDR / MDR / Severity / Cum Loss / 60+ Delinq):** ${fp(m.cdrPct)} / ${m.mdrPct !== undefined && Number.isFinite(m.mdrPct) ? `${m.mdrPct.toFixed(4)}%` : "—"} / ${fp(m.lossSeverityPct)} / ${fp(m.cumulativeLossPct)} / ${fp(m.delinquency60PlusPct)}`,
    `- **Collateral & Spread (Gross WAC / Net WAC / WA Coupon / Excess Spread):** ${fp(m.grossWacPct)} / ${fp(m.netWacPct)} / ${fp(m.waBondCouponPct)} / ${fp(m.excessSpreadPct)}`,
    `- **CMBS Underwriting & Credit Enhancement (DSCR / LTV / Debt Yield / Senior CE / Breakeven Default):** ${fx(m.waDscrX)} / ${fp(m.waLtvPct)} / ${fp(m.debtYieldPct)} / ${fp(m.totalCreditEnhancementPct)} / ${fp(m.breakevenDefaultPct)}`,
    ``,
    `## Deterministic Audit Proofs`,
    `| ID | Category | Proof | Expected | Actual | Status | Cells | Detail |`,
    `| --- | --- | --- | ---: | ---: | :---: | --- | --- |`,
  ];

  for (const c of report.checks) {
    const refs = Array.from(
      new Set(c.refs.map((r) => (r.sourceKind === "pdf" ? `${r.sheet} (${r.address})` : `${r.sheet}!${r.address}`))),
    ).join(", ");
    lines.push(
      `| ${cleanMd(c.id)} | ${cleanMd(c.category)} | ${cleanMd(c.title)} | ${cleanMd(formatCmbsVal(c.expectedValue, c.unit, ccy))} | ${cleanMd(formatCmbsVal(c.actualValue, c.unit, ccy))} | ${c.status} | ${cleanMd(refs || "—")} | ${cleanMd(c.detail)} |`,
    );
  }

  if (report.tranches.length > 0) {
    lines.push(
      ``,
      `## Tranche Capital Stack (${m.piTrancheCount} P&I + ${m.ioTrancheCount} IO Classes)`,
      `| Tranche | Rating | Class | Orig Bal | Curr Bal | Factor | Coupon | Subord % | WAL | Realized Loss |`,
      `| --- | :---: | :---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |`,
    );
    for (const t of report.tranches) {
      lines.push(
        `| ${cleanMd(t.trancheName)} | ${cleanMd(t.rating ?? "—")} | ${t.isIoClass ? "IO (Notional)" : "P&I"} | ${fm(t.originalBalance)} | ${fm(t.currentBalance)} | ${ff(t.poolFactor)} | ${fp(t.couponPct)} | ${fp(t.subordinationPct)} | ${t.walYrs !== undefined && Number.isFinite(t.walYrs) ? `${t.walYrs.toFixed(2)}y` : "—"} | ${fm(t.realizedLoss)} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Scope Notes & Warnings`);
    for (const w of report.warnings) lines.push(`- ${cleanMd(w)}`);
  }

  return lines.join("\n");
}
