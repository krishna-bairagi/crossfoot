/**
 * Crossfoot v3.7.0 — Institutional ASC 740 / IAS 12 Income Tax Provision, Effective Tax Rate (ETR)
 * Reconciliation, Deferred Tax Asset/Liability (DTA/DTL) Valuation Allowance, NOL Carryforward &
 * FIN 48 Unrecognized Tax Benefits (UTB) Audit Engine!
 *
 * Deterministically audits Big 4 & Corporate Tax ASC 740 / IAS 12 workpapers across vertical,
 * horizontal, and multi-tab layouts:
 *  1. Current + Deferred Tax Provision Sum (`TOTAL_TAX_PROVISION_SUM`):
 *     - Current Tax Expense + Deferred Tax Expense === Total Income Tax Provision
 *     - Jurisdiction sub-sums: Federal + State + Foreign === Total Current / Total Deferred Tax
 *  2. Effective Tax Rate Proof (`EFFECTIVE_TAX_RATE_PROOF`):
 *     - Reported ETR (%) === Total Income Tax Provision / Pre-Tax Income (EBT) (signed loss-year aware!)
 *  3. ASC 740-10-50-12 Statutory-to-ETR Rate Reconciliation (`STATUTORY_TO_ETR_RATE_REC`):
 *     - Dollar bridge: Expected Tax at Statutory Rate (EBT * Statutory Rate) + Σ Dollar Rate-Rec Items === Total Tax Provision
 *     - Percentage bridge: Statutory Tax Rate (%) + Σ Rate-Rec (%) Items === Reported ETR (%)
 *  4. ASC 740-10-30-5 DTA / Valuation Allowance / DTL Net Proof (`DTA_VALUATION_ALLOWANCE_NET_PROOF`):
 *     - Net DTA === Gross DTA - |Valuation Allowance| (with Gross DTA >= 0, |VA| <= Gross DTA, Net DTA >= 0)
 *     - Net DTA / (DTL) === Net DTA - |Gross DTL|
 *  5. Balance Sheet ↔ P&L Deferred Tax Rollforward (`DEFERRED_TAX_ROLLFORWARD`):
 *     - Ending Net DTA/(DTL) === Beginning Net DTA/(DTL) - Deferred Tax Expense (+ OCI / Acq / FX Deferred Tax Adj)
 *     - Inter-period carryforward: Beg Net DTA/(DTL)(t) === End Net DTA/(DTL)(t-1)
 *  6. IRC §172 / §382 NOL Carryforward Rollforward (`NOL_CARRYFORWARD_ROLLFORWARD`):
 *     - Ending NOL === Beginning NOL + NOL Generated - |NOL Utilized| - |NOL Expired / §382| (+ NOL Adj)
 *     - Inter-period continuity, non-negativity & TCJA 80% taxable-income utilization guardrail
 *  7. ASC 740-10-50-15A FIN 48 Unrecognized Tax Benefits Rollforward (`FIN48_UTB_ROLLFORWARD`):
 *     - Ending UTB === Beginning UTB + Current Additions + Prior Increases - |Prior Decreases| - |Settlements| - |Lapses|
 *  8. Fail-closed `TAX_EVAL_ERROR` halting on Excel formula errors & strict non-tax 3-statement exclusion!
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export type TaxCheckKind =
  | "TOTAL_TAX_PROVISION_SUM"
  | "EFFECTIVE_TAX_RATE_PROOF"
  | "STATUTORY_TO_ETR_RATE_REC"
  | "DTA_VALUATION_ALLOWANCE_NET_PROOF"
  | "DEFERRED_TAX_ROLLFORWARD"
  | "NOL_CARRYFORWARD_ROLLFORWARD"
  | "FIN48_UTB_ROLLFORWARD"
  | "TAX_EVAL_ERROR";

export type TaxCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface TaxCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface TaxAuditCheck {
  id: string;
  kind: TaxCheckKind;
  sheet?: string;
  period?: string;
  title: string;
  status: TaxCheckStatus;
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: TaxCellRef[];
}

export interface TaxRateRecItem {
  label: string;
  value: number;
  isRatePct: boolean;
  ref: TaxCellRef;
}

export interface TaxPeriodSnapshot {
  period: string;
  periodIndex: number;
  preTaxIncome?: number;
  currentFederalTax?: number;
  currentStateTax?: number;
  currentForeignTax?: number;
  currentTaxTotal?: number;
  deferredFederalTax?: number;
  deferredStateTax?: number;
  deferredForeignTax?: number;
  deferredTaxTotal?: number;
  totalTaxProvision?: number;
  statutoryRatePct?: number;
  statutoryTaxDollars?: number;
  effectiveTaxRatePct?: number;
  rateRecDollarItems: TaxRateRecItem[];
  rateRecPctItems: TaxRateRecItem[];
  grossDta?: number;
  valuationAllowance?: number;
  netDta?: number;
  grossDtl?: number;
  begNetDtaDtl?: number;
  deferredTaxOciAdj?: number;
  endNetDtaDtl?: number;
  begNol?: number;
  nolGenerated?: number;
  nolUtilized?: number;
  nolExpired?: number;
  nolAdjustment?: number;
  endNol?: number;
  taxableIncomeBeforeNol?: number;
  begUtb?: number;
  utbCurrentAdditions?: number;
  utbPriorIncreases?: number;
  utbPriorDecreases?: number;
  utbSettlements?: number;
  utbLapses?: number;
  endUtb?: number;
  refs: TaxCellRef[];
}

export interface TaxProvisionSummaryMetrics {
  standardLabel: "ASC 740 / IAS 12";
  periodCount: number;
  latestPeriod?: string;
  latestPreTaxIncome?: number;
  latestTotalTaxProvision?: number;
  latestCurrentTax?: number;
  latestDeferredTax?: number;
  latestStatutoryRatePct?: number;
  latestEffectiveTaxRatePct?: number;
  latestGrossDta?: number;
  latestValuationAllowance?: number;
  latestNetDta?: number;
  latestGrossDtl?: number;
  latestNetDtaDtl?: number;
  latestEndingNol?: number;
  latestEndingUtb?: number;
}

export interface TaxProvisionAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  sheetEvaluated?: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: TaxProvisionSummaryMetrics;
  schedule: TaxPeriodSnapshot[];
  checks: TaxAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface TaxProvisionAuditOptions {
  materiality?: number;
}

type TaxSeriesKey =
  | "PRE_TAX_INCOME"
  | "CURRENT_FED"
  | "CURRENT_STATE"
  | "CURRENT_FOREIGN"
  | "CURRENT_OTHER"
  | "CURRENT_TOTAL"
  | "DEFERRED_FED"
  | "DEFERRED_STATE"
  | "DEFERRED_FOREIGN"
  | "DEFERRED_OTHER"
  | "DEFERRED_TOTAL"
  | "TOTAL_TAX_PROVISION"
  | "STATUTORY_RATE"
  | "STATUTORY_TAX_DOLLARS"
  | "EFFECTIVE_TAX_RATE"
  | "RATE_REC_ITEM"
  | "GROSS_DTA"
  | "VALUATION_ALLOWANCE"
  | "NET_DTA"
  | "GROSS_DTL"
  | "BEG_NET_DTA_DTL"
  | "DEFERRED_TAX_OCI_ADJ"
  | "END_NET_DTA_DTL"
  | "BEG_NOL"
  | "NOL_GENERATED"
  | "NOL_UTILIZED"
  | "NOL_EXPIRED"
  | "NOL_ADJ"
  | "END_NOL"
  | "TAXABLE_INCOME_PRE_NOL"
  | "BEG_UTB"
  | "UTB_CURR_ADD"
  | "UTB_PRIOR_INC"
  | "UTB_PRIOR_DEC"
  | "UTB_SETTLE"
  | "UTB_LAPSE"
  | "END_UTB";

type PeriodGranularity = "MONTH" | "QUARTER" | "HALF" | "YEAR" | "GENERIC";

interface ExtractedTaxCell {
  value: number;
  rawNumber: number;
  scale: number;
  isPercentFmt: boolean;
  label: string;
  ref: TaxCellRef;
  extraRefs?: TaxCellRef[];
}

const EXCEL_ERROR_LITERAL_RE =
  /^#(DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A!?|NULL!|CALC!|SPILL!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|GETTING_DATA)$/i;
const SHEET_STRONG_TAX_HINT_RE =
  /\b(asc\s*740|ias\s*12|tax\s+provision|income\s+tax(?:es)?|etr\s+rec|rate\s+rec|dta|dtl|deferred\s+tax|nol\s+(?:sched|roll|carry)|fin\s*48|utb|valuation\s+allowance)\b/i;

function normLabel(s: string): string {
  return s.replace(/\s+/g, " ").trim();
}

function currencySymbol(currency: string): string {
  if (currency === "EUR") return "€";
  if (currency === "GBP") return "£";
  return "$";
}

function formatMoney(val: number, currency = "USD"): string {
  const sym = currencySymbol(currency);
  const abs = Math.abs(val);
  const sign = val < 0 && abs >= 0.005 ? "-" : "";
  if (abs >= 1_000_000_000) return `${sign}${sym}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${sym}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${sym}${(abs / 1_000).toFixed(2)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function formatPct(val: number): string {
  return `${(val * 100).toFixed(2)}%`;
}

function mdEsc(s: string): string {
  return s.replace(/[\r\n]+/g, " ").replace(/\|/g, "\\|").trim();
}

function isErrorVal(v: unknown): string | null {
  if (typeof v === "string" && EXCEL_ERROR_LITERAL_RE.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return null;
}

/** RT27-17: Support `(in $M)` / `(in $K)` / `(in $B)` as well as `($ in millions)` / `($M)`. */
function detectSheetScaleMultiplier(bannerText: string): number {
  const lower = bannerText.toLowerCase();
  if (
    /\(\s*(?:(?:in\s+)?(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:billions?|bn|b)|in\s+billions?)\s*\)|\b(?:in\s+)?(?:usd|eur|gbp|\$|€|£)?\s*in\s+billions?\b/.test(
      lower,
    )
  ) {
    return 1_000_000_000;
  }
  if (
    /\(\s*(?:(?:in\s+)?(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:millions?|mm|m)|in\s+millions?)\s*\)|\b(?:in\s+)?(?:usd|eur|gbp|\$|€|£)?\s*in\s+millions?\b/.test(
      lower,
    )
  ) {
    return 1_000_000;
  }
  if (
    /\(\s*(?:(?:in\s+)?(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:thousands?|000'?s?|k)|in\s+thousands?)\s*\)|\b(?:in\s+)?(?:usd|eur|gbp|\$|€|£)?\s*in\s+thousands?\b/.test(
      lower,
    )
  ) {
    return 1_000;
  }
  return 1;
}

function detectSheetCurrency(bannerText: string): string {
  if (/\bEUR\b|€/.test(bannerText)) return "EUR";
  if (/\bGBP\b|£/.test(bannerText)) return "GBP";
  return "USD";
}

function getPeriodGranularity(raw: string): PeriodGranularity | null {
  const s = normLabel(raw);
  if (!s) return null;
  if (/^(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[\s-]+\d{2,4}$/i.test(s)) return "MONTH";
  if (/^(?:month|mo|m)\s*\d+(?:\s*[-/]\s*\d{2,4})?$/i.test(s)) return "MONTH";
  if (/^q[1-4](?:\s*['’]?\d{2,4}|\s+fy\d{2,4})?$/i.test(s) || /^(?:q|qtr|quarter)\s*\d+(?:\s*[-/]\s*\d{2,4})?$/i.test(s)) return "QUARTER";
  if (/^(?:h[12]|ytd)(?:\s*['’]?\d{2,4})?$/i.test(s)) return "HALF";
  if (/^(?:fy\s*)?20\d{2}[ae]?$/i.test(s) || /^(?:year|yr|fy)\s*\d+(?:\s*[-/]\s*\d{2,4})?$/i.test(s)) return "YEAR";
  if (/^(?:period|per)\s*\d+$/i.test(s)) return "GENERIC";
  return null;
}

function isPeriodLabel(raw: string): boolean {
  return getPeriodGranularity(raw) !== null;
}

function normalizePeriodKeySimple(raw: string): string {
  return normLabel(raw).toUpperCase().replace(/\s+/g, " ");
}

function getNumericFromCell(cell: XlsxCellModel): number | null {
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return v;
  return null;
}

function getErrorFromCell(cell: XlsxCellModel): string | null {
  const lit = isErrorVal(cell.evaluatedValue) ?? isErrorVal(cell.cachedValue);
  if (lit) return lit;
  if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
  return null;
}

function getStringFromCell(cell: XlsxCellModel): string | null {
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "string" && v.trim()) return v.trim();
  return null;
}

function labelIndicatesRatePct(rawLabel: string): boolean {
  if (labelIndicatesDollar(rawLabel)) return false;
  const s = rawLabel.toLowerCase().replace(/\brate\s+reconciliation\b/g, "");
  return /\(\s*%\s*\)|\b(?:rate|pct|percent(?:age)?|bps|etr)\b|%$/.test(s);
}

function labelIndicatesDollar(rawLabel: string): boolean {
  const s = rawLabel.toLowerCase();
  return /\(\s*(?:\$|€|£|usd|eur|gbp)\s*\)|\b(?:dollars?|amount|provision\s+impact)\b|\$/.test(s);
}

const RATE_ONLY_KEYS = new Set<TaxSeriesKey>(["STATUTORY_RATE", "EFFECTIVE_TAX_RATE"]);

function classifyTaxSeriesLabel(rawLabel: string, sectionHint: "DEFAULT" | "CURRENT" | "DEFERRED" | "RATE_REC_PCT" | "RATE_REC_DOLLAR" | "DTA" | "NOL" | "UTB"): TaxSeriesKey | null {
  const s = normLabel(rawLabel).toLowerCase();
  if (!s) return null;

  // Exclude obvious non-tax P&L / BS lines that could collide
  if (/\b(revenue|gross\s+profit|ebitda|ebit\b|operating\s+income|net\s+income|eps|cash\s+flow|total\s+assets|total\s+liabilities)\b/.test(s) && !/\b(pre[\s-]?tax|before\s+(?:income\s+)?tax|taxable)\b/.test(s)) {
    return null;
  }

  // Taxable Income before NOL (IRC §172 80% cap check)
  if (/\b(taxable\s+income\s+(?:before|pre)[\s-]?nol|pre[\s-]?nol\s+taxable\s+income|federal\s+taxable\s+income\s+pre[\s-]?nol)\b/.test(s)) {
    return "TAXABLE_INCOME_PRE_NOL";
  }

  // Pre-Tax Income (EBT)
  if (/\b(pre[\s-]?tax\s+(?:income|earnings|profit|loss)|income\s+(?:\(loss\)\s+)?before\s+(?:income\s+)?tax(?:es)?|earnings\s+before\s+(?:income\s+)?tax(?:es)?|^ebt$)\b/.test(s)) {
    return "PRE_TAX_INCOME";
  }

  // Effective Tax Rate (ETR %)
  if (/\b(effective\s+(?:income\s+)?tax\s+rate|^etr(?:\s*\(%\))?$|reported\s+etr)\b/.test(s)) {
    return "EFFECTIVE_TAX_RATE";
  }

  // RT27-11: Check STATUTORY_TAX_DOLLARS (`tax at ... statutory`, `expected tax ...`) BEFORE STATUTORY_RATE!
  if (/\b(statutory|federal\s+statutory|u\.?s\.?\s+federal\s+statutory)\b/.test(s)) {
    if (
      /\b(expected\s+(?:income\s+)?tax|tax\s+(?:computed\s+)?at\s+(?:u\.?s\.?\s+)?(?:federal\s+)?statutory|provision\s+at\s+(?:u\.?s\.?\s+)?(?:federal\s+)?statutory|statutory\s+(?:income\s+)?tax\s+(?:expense|provision|amount|\$))\b/.test(
        s,
      ) &&
      !labelIndicatesRatePct(rawLabel.replace(/\bstatutory\s+rate\b/gi, ""))
    ) {
      return "STATUTORY_TAX_DOLLARS";
    }
    if (/\b(rate|pct|percent)\b|%/.test(s) && !labelIndicatesDollar(rawLabel)) {
      return "STATUTORY_RATE";
    }
    if (sectionHint === "RATE_REC_PCT") return "STATUTORY_RATE";
    if (sectionHint === "RATE_REC_DOLLAR") return "STATUTORY_TAX_DOLLARS";
    return "STATUTORY_RATE";
  }
  if (/\b(expected\s+(?:income\s+)?tax\s+(?:expense|provision|benefit)?|tax\s+computed\s+at\s+statutory)\b/.test(s)) {
    return "STATUTORY_TAX_DOLLARS";
  }

  // FIN 48 / Unrecognized Tax Benefits (UTB) Rollforward
  if (/\b(utb|unrecognized\s+tax\s+benefits?|uncertain\s+tax\s+positions?|fin\s*48)\b/.test(s) || sectionHint === "UTB") {
    if (/\b(beg(?:inning)?|opening|start(?:ing)?)\b/.test(s)) return "BEG_UTB";
    if (/\b(end(?:ing)?|closing)\b/.test(s)) return "END_UTB";
    if (/\b(current\s+(?:year|period)\s+(?:additions?|positions?|increases?)|additions?\s+for\s+current)\b/.test(s)) return "UTB_CURR_ADD";
    if (/\b(prior\s+(?:year|period)\s+(?:increases?|additions?)|increases?\s+for\s+prior)\b/.test(s)) return "UTB_PRIOR_INC";
    if (/\b(prior\s+(?:year|period)\s+(?:decreases?|reductions?)|decreases?\s+for\s+prior)\b/.test(s)) return "UTB_PRIOR_DEC";
    if (/\b(settlements?|settled\s+with\s+tax)\b/.test(s)) return "UTB_SETTLE";
    if (/\b(lapses?|statute\s+of\s+limitations?|expir(?:ation|ed))\b/.test(s)) return "UTB_LAPSE";
    if (/\b(utb|unrecognized\s+tax\s+benefits?|fin\s*48)\b/.test(s) && (sectionHint === "RATE_REC_DOLLAR" || sectionHint === "RATE_REC_PCT")) {
      return "RATE_REC_ITEM";
    }
  }

  // NOL Carryforward Rollforward (check before DTA since "NOL" is unambiguous)
  if (/\b(nol|net\s+operating\s+loss(?:es)?)\b/.test(s) || sectionHint === "NOL") {
    if (/\b(beg(?:inning)?|opening|start(?:ing)?)\b/.test(s)) return "BEG_NOL";
    if (/\b(end(?:ing)?|closing)\b/.test(s)) return "END_NOL";
    if (/\b(generat(?:ed|ion)|additions?|arising|new\s+nol|current\s+(?:year\s+)?loss)\b/.test(s)) return "NOL_GENERATED";
    if (/\b(utiliz(?:ed|ation)|used|applied|deducted)\b/.test(s)) return "NOL_UTILIZED";
    if (/\b(expir(?:ed|ation)|forfeit(?:ed)?|§?\s*382|sec(?:tion)?\s*382|write[\s-]?off)\b/.test(s)) return "NOL_EXPIRED";
    if (/\b(acq(?:uired|uisition)|fx|adj(?:ustment)?|true[\s-]?up|other)\b/.test(s)) return "NOL_ADJ";
  }

  // DTA / Valuation Allowance / DTL (RT27-11: Match NET_DTA "net of valuation allowance" BEFORE generic VALUATION_ALLOWANCE!)
  if (/\b(beg(?:inning)?|opening)\s+(?:net\s+)?(?:dta\s*\/\s*\(?dtl\)?|net\s+deferred\s+tax(?:\s+asset|\s+liabilit)?)/.test(s)) {
    return "BEG_NET_DTA_DTL";
  }
  if (/\b(end(?:ing)?|closing)\s+(?:net\s+)?(?:dta\s*\/\s*\(?dtl\)?|net\s+deferred\s+tax(?:\s+asset|\s+liabilit)?)/.test(s)) {
    return "END_NET_DTA_DTL";
  }
  if (/\b(deferred\s+tax\s+(?:oci|acq(?:uisition)?|fx|other|reclass|purchase\s+accounting|equity)\s*(?:adj(?:ustment)?)?|(?:oci|acq(?:uisition)?|fx)\s+deferred\s+tax)\b/.test(s)) {
    return "DEFERRED_TAX_OCI_ADJ";
  }
  if (/\b(gross\s+(?:dta|deferred\s+tax\s+assets?)|total\s+gross\s+(?:dta|deferred\s+tax\s+assets?)|deferred\s+tax\s+assets?,?\s+gross)\b/.test(s)) {
    return "GROSS_DTA";
  }
  if (/\b(net\s+(?:dta|deferred\s+tax\s+assets?)\s*\/\s*\(?dtl\)?|net\s+deferred\s+tax\s+asset\s*\/\s*\(?liabilit|total\s+net\s+deferred\s+tax)\b/.test(s)) {
    return "END_NET_DTA_DTL";
  }
  if (/\b(net\s+(?:dta|deferred\s+tax\s+assets?)|deferred\s+tax\s+assets?,?\s+net(?:\s+of\s+(?:va|valuation\s+allowance))?)\b/.test(s)) {
    return "NET_DTA";
  }
  if (/\bvaluation\s+allowance\b/.test(s)) {
    if (/\b(change|impact|rate\s+rec|movement|release|increase|provision)\b/.test(s) || sectionHint === "RATE_REC_DOLLAR" || sectionHint === "RATE_REC_PCT") {
      return "RATE_REC_ITEM";
    }
    return "VALUATION_ALLOWANCE";
  }
  if (/\b((?:gross\s+|total\s+)?(?:dtl|deferred\s+tax\s+liabilit(?:y|ies)))\b/.test(s)) {
    return "GROSS_DTL";
  }

  // RT27-12: Check CURRENT/DEFERRED section hints BEFORE global RATE_REC_ITEM so "State and Local Income Taxes" inside Current section maps to CURRENT_STATE!
  if (sectionHint === "CURRENT") {
    if (/^(?:federal|u\.?s\.?\s+federal)(?:\s+(?:income\s+)?tax(?:es)?)?$/.test(s)) return "CURRENT_FED";
    if (/^(?:state|state\s*(?:&|and)\s*local)(?:\s+(?:income\s+)?tax(?:es)?)?$/.test(s)) return "CURRENT_STATE";
    if (/^(?:foreign|international|non[\s-]?u\.?s\.?)(?:\s+(?:income\s+)?tax(?:es)?)?$/.test(s)) return "CURRENT_FOREIGN";
    if (/^(?:other|local)(?:\s+(?:current\s+)?(?:income\s+)?tax(?:es)?)?$/.test(s)) return "CURRENT_OTHER";
    if (/^(?:total\s+current|subtotal\s+current)/.test(s)) return "CURRENT_TOTAL";
  }
  if (sectionHint === "DEFERRED") {
    if (/^(?:federal|u\.?s\.?\s+federal)(?:\s+(?:income\s+)?tax(?:es)?)?$/.test(s)) return "DEFERRED_FED";
    if (/^(?:state|state\s*(?:&|and)\s*local)(?:\s+(?:income\s+)?tax(?:es)?)?$/.test(s)) return "DEFERRED_STATE";
    if (/^(?:foreign|international|non[\s-]?u\.?s\.?)(?:\s+(?:income\s+)?tax(?:es)?)?$/.test(s)) return "DEFERRED_FOREIGN";
    if (/^(?:other|local)(?:\s+(?:deferred\s+)?(?:income\s+)?tax(?:es)?)?$/.test(s)) return "DEFERRED_OTHER";
    if (/^(?:total\s+deferred|subtotal\s+deferred)/.test(s)) return "DEFERRED_TOTAL";
  }

  // RT27-10 & RT27-13: Current & Deferred Tax Expense Jurisdiction Splits (including OTHER/named sub-lines) & Strict Totals (no sub-line hijack!)
  if (/\bcurrent\b/.test(s) && /\b(federal|u\.?s\.?\s+fed)\b/.test(s)) return "CURRENT_FED";
  if (/\bcurrent\b/.test(s) && /\b(state|local)\b/.test(s)) return "CURRENT_STATE";
  if (/\bcurrent\b/.test(s) && /\b(foreign|international|non[\s-]?u\.?s\.?)\b/.test(s)) return "CURRENT_FOREIGN";
  if (/\bcurrent\b/.test(s) && (/\bother\b/.test(s) || /\s[-–—:]\s*\S/.test(s)) && !/\btotal\b/.test(s)) {
    return "CURRENT_OTHER";
  }
  if (/^(?:total\s+current\s+(?:income\s+)?tax(?:\s+(?:expense|provision|benefit))?(?:es)?|current\s+(?:income\s+)?tax(?:\s+(?:expense|provision|benefit))?(?:es)?(?:\s*\(benefit\))?)$/.test(s)) {
    return "CURRENT_TOTAL";
  }

  if (/\bdeferred\b/.test(s) && /\b(federal|u\.?s\.?\s+fed)\b/.test(s)) return "DEFERRED_FED";
  if (/\bdeferred\b/.test(s) && /\b(state|local)\b/.test(s)) return "DEFERRED_STATE";
  if (/\bdeferred\b/.test(s) && /\b(foreign|international|non[\s-]?u\.?s\.?)\b/.test(s)) return "DEFERRED_FOREIGN";
  if (/\bdeferred\b/.test(s) && (/\bother\b/.test(s) || /\s[-–—:]\s*\S/.test(s)) && !/\btotal\b/.test(s)) {
    return "DEFERRED_OTHER";
  }
  if (/^(?:total\s+deferred\s+(?:income\s+)?tax(?:\s+(?:expense|provision|benefit))?(?:es)?|deferred\s+(?:income\s+)?tax(?:\s+(?:expense|provision|benefit))?(?:es)?(?:\s*\(benefit\))?)$/.test(s)) {
    return "DEFERRED_TOTAL";
  }

  // Total Income Tax Provision / Expense / (Benefit)
  if (
    /\b(total\s+(?:income\s+)?tax\s+(?:provision|expense|benefit)|(?:income\s+)?tax\s+(?:provision|expense)\s*(?:\(benefit\))?|provision\s+for\s+income\s+tax(?:es)?)\b/.test(
      s,
    ) &&
    !/\b(current|deferred|statutory|expected)\b/.test(s)
  ) {
    return "TOTAL_TAX_PROVISION";
  }

  // ASC 740-10-50-12 Rate Reconciliation Line Items
  if (
    /\b(state\s+(?:and\s+local\s+)?(?:income\s+)?tax(?:es)?|foreign\s+(?:rate\s+diff|tax\s+rate\s+diff|income\s+tax\s+diff)|r\s*&\s*d\s+(?:tax\s+)?credits?|research\s+(?:&|and)\s+development\s+credits?|tax\s+credits?|sbc\s+(?:excess|windfall|shortfall)|stock[\s-]?based\s+comp(?:ensation)?\s+(?:excess|windfall|tax|shortfall)|excess\s+tax\s+benefit|non[\s-]?deductible|permanent\s+(?:items?|diff|differences?)|return[\s-]?to[\s-]?provision|prior\s+year\s+true[\s-]?up|gilti|fdii|beat\b|officer\s+comp(?:ensation)?|162\s*\(\s*m\s*\)|other\s+(?:permanent|rate\s+rec|tax\s+items?))\b/.test(
      s,
    )
  ) {
    return "RATE_REC_ITEM";
  }
  if ((sectionHint === "RATE_REC_DOLLAR" || sectionHint === "RATE_REC_PCT") && !/^(?:total|effective|statutory|pre[\s-]?tax)/.test(s)) {
    return "RATE_REC_ITEM";
  }

  return null;
}

function detectSectionHint(rawLabel: string): "DEFAULT" | "CURRENT" | "DEFERRED" | "RATE_REC_PCT" | "RATE_REC_DOLLAR" | "DTA" | "NOL" | "UTB" | null {
  const s = normLabel(rawLabel).toLowerCase();
  if (!s) return null;
  if (/\b(rate\s+reconciliation|etr\s+reconciliation|statutory\s+to\s+effective)\b/.test(s)) {
    if (labelIndicatesDollar(rawLabel)) return "RATE_REC_DOLLAR";
    if (labelIndicatesRatePct(rawLabel)) return "RATE_REC_PCT";
    return "RATE_REC_DOLLAR";
  }
  if (/\b(current\s+(?:income\s+)?tax(?:es)?\s+(?:component|breakdown|detail|section)?)\b/.test(s) && !/\btotal\b/.test(s)) {
    return "CURRENT";
  }
  if (/\b(deferred\s+(?:income\s+)?tax(?:es)?\s+(?:component|breakdown|detail|section)?)\b/.test(s) && !/\btotal\b/.test(s)) {
    return "DEFERRED";
  }
  if (/\b(deferred\s+tax\s+assets?\s*(?:&|and)\s*liabilit|dta\s*\/\s*dtl|valuation\s+allowance\s+sched)\b/.test(s)) {
    return "DTA";
  }
  if (/\b(nol\s+(?:carryforward|rollforward|schedule)|net\s+operating\s+loss\s+(?:carryforward|rollforward|schedule))\b/.test(s)) {
    return "NOL";
  }
  if (/\b(fin\s*48|unrecognized\s+tax\s+benefits?\s+(?:rollforward|schedule|reconciliation)|utb\s+rollforward)\b/.test(s)) {
    return "UTB";
  }
  return null;
}

interface ParsedPeriodData {
  period: string;
  granularity: PeriodGranularity;
  scalars: Map<TaxSeriesKey, ExtractedTaxCell>;
  rateRecItems: Array<{ label: string; value: number; rawNumber: number; isPercentFmt: boolean; isRatePct: boolean; ref: TaxCellRef }>;
}

interface SheetExtractionResult {
  sheetName: string;
  currency: string;
  scale: number;
  periods: ParsedPeriodData[];
  evalErrors: Array<{ ref: TaxCellRef; code: string; period?: string }>;
  duplicateWarnings: string[];
  strongTaxEvidence: boolean;
}

/** RT27-14: Normalize unformatted rate cells using sheet-wide whole-percentage detection (so `21`, `1`, `22` -> `0.21`, `0.01`, `0.22`). */
function normalizeRateValue(raw: number, isPercentFmt: boolean, sheetWholePctMode: boolean): number {
  if (isPercentFmt) return raw;
  if (sheetWholePctMode && Math.abs(raw) <= 100) return raw / 100;
  if (Math.abs(raw) > 1.5 && Math.abs(raw) <= 100) return raw / 100;
  return raw;
}

const ACCUMULATED_TAX_KEYS = new Set<TaxSeriesKey>([
  "CURRENT_OTHER",
  "DEFERRED_OTHER",
  "DEFERRED_TAX_OCI_ADJ",
  "NOL_ADJ",
]);

function setOrAccumulateTaxCell(
  map: Map<TaxSeriesKey, ExtractedTaxCell>,
  key: TaxSeriesKey,
  cell: ExtractedTaxCell,
  period: string,
  duplicateWarnings: string[],
): void {
  const prev = map.get(key);
  if (!prev) {
    map.set(key, cell);
    return;
  }
  if (ACCUMULATED_TAX_KEYS.has(key)) {
    prev.value += cell.value;
    prev.rawNumber += cell.rawNumber;
    prev.scale = Math.max(prev.scale, cell.scale);
    prev.extraRefs = [...(prev.extraRefs ?? []), cell.ref];
    return;
  }
  // RT27-10: Explicit "Total ..." row takes precedence over non-total label for CURRENT_TOTAL / DEFERRED_TOTAL!
  if (
    (key === "CURRENT_TOTAL" || key === "DEFERRED_TOTAL") &&
    /^total\b/i.test(cell.label) &&
    !/^total\b/i.test(prev.label)
  ) {
    map.set(key, cell);
    return;
  }
  // RT27-16: Surface contradictory duplicate scalar rows instead of silently ignoring!
  const tol = RATE_ONLY_KEYS.has(key) ? 0.0005 : Math.max(1, Math.max(prev.scale, cell.scale) * 0.005);
  if (Math.abs(prev.value - cell.value) > tol) {
    duplicateWarnings.push(
      `Duplicate contradictory ${key} row in ${period}: ${prev.ref.sheet}!${prev.ref.address} ("${prev.label}") vs ${cell.ref.sheet}!${cell.ref.address} ("${cell.label}").`,
    );
  }
}

function extractTaxFromSheet(sheet: XlsxSheetModel): SheetExtractionResult {
  const byRow = new Map<number, XlsxCellModel[]>();
  const bannerChunks: string[] = [];
  for (const cell of sheet.cells.values()) {
    const arr = byRow.get(cell.row) ?? [];
    arr.push(cell);
    byRow.set(cell.row, arr);
    if (cell.row <= 5) {
      const str = getStringFromCell(cell);
      if (str) bannerChunks.push(str);
    }
  }
  for (const arr of byRow.values()) arr.sort((a, b) => a.col - b.col);

  const bannerText = `${sheet.name} ${bannerChunks.join(" ")}`;
  const scale = detectSheetScaleMultiplier(bannerText);
  const currency = detectSheetCurrency(bannerText);

  const evalErrors: Array<{ ref: TaxCellRef; code: string; period?: string }> = [];
  const errSeen = new Set<string>();
  const pushErr = (cell: XlsxCellModel, code: string, period?: string) => {
    const k = `${sheet.name}!${cell.address}`;
    if (errSeen.has(k)) return;
    errSeen.add(k);
    evalErrors.push({ ref: { sheet: sheet.name, address: cell.address }, code, period });
  };

  // Detect horizontal layout: a header row with >= 1 period columns (FY2024, FY2025, Q1 2025, etc.)
  let bestHorizRow = -1;
  let bestHorizCols: Array<{ col: number; period: string; granularity: PeriodGranularity }> = [];

  const rowNums = [...byRow.keys()].sort((a, b) => a - b);
  for (const r of rowNums) {
    const cells = byRow.get(r)!;
    const found: Array<{ col: number; period: string; granularity: PeriodGranularity }> = [];
    for (const c of cells) {
      const s = getStringFromCell(c);
      if (!s) continue;
      const g = getPeriodGranularity(s);
      if (g) found.push({ col: c.col, period: normLabel(s), granularity: g });
    }
    if (found.length > bestHorizCols.length && (found.length >= 2 || (found.length === 1 && cells.length <= 5))) {
      bestHorizCols = found;
      bestHorizRow = r;
    }
  }

  // Also check vertical layout: a header row with >= 2 classified tax series column headers
  let bestVertRow = -1;
  let bestVertCols: Array<{ col: number; key: TaxSeriesKey; label: string }> = [];
  let bestVertPeriodCol = 1;
  for (const r of rowNums) {
    const cells = byRow.get(r)!;
    const found: Array<{ col: number; key: TaxSeriesKey; label: string }> = [];
    let pCol = 1;
    for (const c of cells) {
      const s = getStringFromCell(c);
      if (!s) continue;
      if (/^(?:period|year|fiscal\s+year|quarter|fy|date)$/i.test(normLabel(s))) {
        pCol = c.col;
        continue;
      }
      const k = classifyTaxSeriesLabel(s, "DEFAULT");
      if (k) found.push({ col: c.col, key: k, label: normLabel(s) });
    }
    if (found.length > bestVertCols.length) {
      bestVertCols = found;
      bestVertRow = r;
      bestVertPeriodCol = pCol;
    }
  }

  const periods: ParsedPeriodData[] = [];
  const duplicateWarnings: string[] = [];
  // RT27-17: Require either a non-trivial tax schedule key (not sole GROSS_DTL on a plain Balance Sheet!) OR >=2 distinct tax keys!
  const hasStrongKey = (keys: Set<TaxSeriesKey>): boolean => {
    const nonPlain = [...keys].filter((k) => k !== "PRE_TAX_INCOME" && k !== "TOTAL_TAX_PROVISION");
    if (nonPlain.length === 0) return false;
    if (nonPlain.length === 1 && nonPlain[0] === "GROSS_DTL" && !SHEET_STRONG_TAX_HINT_RE.test(bannerText)) {
      return false;
    }
    return true;
  };
  const allFoundKeys = new Set<TaxSeriesKey>();

  const useVertical = bestVertCols.length >= 3 && bestVertCols.length >= bestHorizCols.length;

  if (useVertical) {
    for (const r of rowNums) {
      if (r <= bestVertRow) continue;
      const cells = byRow.get(r)!;
      const cellByCol = new Map(cells.map((c) => [c.col, c]));
      const pCell = cellByCol.get(bestVertPeriodCol);
      const rawP = pCell ? getStringFromCell(pCell) ?? (getNumericFromCell(pCell) !== null ? `Period ${getNumericFromCell(pCell)}` : null) : null;
      if (!rawP) continue;
      if (/^(?:total|sum|average|avg|check|notes?)\b/i.test(rawP)) continue;
      const gran = getPeriodGranularity(rawP) ?? "GENERIC";
      const scalars = new Map<TaxSeriesKey, ExtractedTaxCell>();
      const rateRecItems: ParsedPeriodData["rateRecItems"] = [];
      let anyData = false;

      for (const colDef of bestVertCols) {
        const c = cellByCol.get(colDef.col);
        if (!c) continue;
        const err = getErrorFromCell(c);
        if (err) {
          pushErr(c, err, normLabel(rawP));
          anyData = true;
          continue;
        }
        const rawNum = getNumericFromCell(c);
        if (rawNum === null) continue;
        anyData = true;
        allFoundKeys.add(colDef.key);
        const isPct = Boolean(c.isPercentFmt) || labelIndicatesRatePct(colDef.label);
        if (colDef.key === "RATE_REC_ITEM") {
          rateRecItems.push({
            label: colDef.label,
            value: isPct ? rawNum : rawNum * scale,
            rawNumber: rawNum,
            isPercentFmt: Boolean(c.isPercentFmt),
            isRatePct: isPct,
            ref: { sheet: sheet.name, address: c.address, label: colDef.label },
          });
        } else if (RATE_ONLY_KEYS.has(colDef.key)) {
          setOrAccumulateTaxCell(
            scalars,
            colDef.key,
            {
              value: rawNum,
              rawNumber: rawNum,
              scale: 1,
              isPercentFmt: Boolean(c.isPercentFmt),
              label: colDef.label,
              ref: { sheet: sheet.name, address: c.address, label: colDef.label },
            },
            normLabel(rawP),
            duplicateWarnings,
          );
        } else {
          // RT27-15: Accumulate multi-column adjustments (`NOL_ADJ`, `DEFERRED_TAX_OCI_ADJ`, `CURRENT_OTHER`, `DEFERRED_OTHER`) in vertical mode too!
          setOrAccumulateTaxCell(
            scalars,
            colDef.key,
            {
              value: rawNum * scale,
              rawNumber: rawNum,
              scale,
              isPercentFmt: Boolean(c.isPercentFmt),
              label: colDef.label,
              ref: { sheet: sheet.name, address: c.address, label: colDef.label },
            },
            normLabel(rawP),
            duplicateWarnings,
          );
        }
      }
      if (anyData) {
        periods.push({ period: normLabel(rawP), granularity: gran, scalars, rateRecItems });
      }
    }
  } else if (bestHorizCols.length >= 1) {
    // Horizontal layout: rows are line items, columns are periods
    const pDataByCol = new Map<number, ParsedPeriodData>();
    for (const hc of bestHorizCols) {
      const pd: ParsedPeriodData = {
        period: hc.period,
        granularity: hc.granularity,
        scalars: new Map(),
        rateRecItems: [],
      };
      pDataByCol.set(hc.col, pd);
      periods.push(pd);
    }

    const firstDataCol = Math.min(...bestHorizCols.map((c) => c.col));
    // RT27-12: Initialize sectionHint from banner text when banner explicitly declares Rate Reconciliation (%) or ($)!
    const bannerHint = detectSectionHint(bannerText);
    let sectionHint: "DEFAULT" | "CURRENT" | "DEFERRED" | "RATE_REC_PCT" | "RATE_REC_DOLLAR" | "DTA" | "NOL" | "UTB" =
      bannerHint === "RATE_REC_PCT" || bannerHint === "RATE_REC_DOLLAR" ? bannerHint : "DEFAULT";

    for (const r of rowNums) {
      if (r <= bestHorizRow) continue;
      const cells = byRow.get(r)!;
      const cellByCol = new Map(cells.map((c) => [c.col, c]));

      // Label is leftmost text cell strictly left of firstDataCol
      let label = "";
      for (const c of cells) {
        if (c.col >= firstDataCol) break;
        const s = getStringFromCell(c);
        if (s) {
          label = normLabel(s);
          break;
        }
      }
      if (!label) continue;

      // Check if this row has numeric/error values under period columns
      let hasPeriodValues = false;
      for (const hc of bestHorizCols) {
        const c = cellByCol.get(hc.col);
        if (c && (getNumericFromCell(c) !== null || getErrorFromCell(c) !== null)) {
          hasPeriodValues = true;
          break;
        }
      }

      if (!hasPeriodValues) {
        // RT27-12: Reset sectionHint to DEFAULT on unrecognized non-numeric section headers so RATE_REC_DOLLAR never leaks into DTA/Other sections!
        const nextHint = detectSectionHint(label);
        sectionHint = nextHint ?? "DEFAULT";
        continue;
      }

      let key = classifyTaxSeriesLabel(label, sectionHint);
      // RT27-12: Implicitly exit RATE_REC / CURRENT / DEFERRED section when encountering a DTA/NOL/UTB header-less line
      if (key === "GROSS_DTA" || key === "BEG_NET_DTA_DTL" || key === "END_NET_DTA_DTL") sectionHint = "DTA";
      else if (key === "BEG_NOL" || key === "END_NOL") sectionHint = "NOL";
      else if (key === "BEG_UTB" || key === "END_UTB") sectionHint = "UTB";
      if (!key) {
        // Still check for formula errors in period columns on strong tax sheets!
        if (SHEET_STRONG_TAX_HINT_RE.test(bannerText)) {
          for (const hc of bestHorizCols) {
            const c = cellByCol.get(hc.col);
            if (!c) continue;
            const err = getErrorFromCell(c);
            if (err) pushErr(c, err, hc.period);
          }
        }
        continue;
      }

      allFoundKeys.add(key);

      for (const hc of bestHorizCols) {
        const c = cellByCol.get(hc.col);
        if (!c) continue;
        const pd = pDataByCol.get(hc.col)!;
        const err = getErrorFromCell(c);
        if (err) {
          pushErr(c, err, hc.period);
          continue;
        }
        const rawNum = getNumericFromCell(c);
        if (rawNum === null) continue;

        if (key === "RATE_REC_ITEM") {
          const isPct =
            sectionHint === "RATE_REC_PCT" ||
            (sectionHint !== "RATE_REC_DOLLAR" && (Boolean(c.isPercentFmt) || labelIndicatesRatePct(label))) ||
            (Boolean(c.isPercentFmt) && !labelIndicatesDollar(label));
          pd.rateRecItems.push({
            label,
            value: isPct ? rawNum : rawNum * scale,
            rawNumber: rawNum,
            isPercentFmt: Boolean(c.isPercentFmt),
            isRatePct: isPct,
            ref: { sheet: sheet.name, address: c.address, label },
          });
        } else if (RATE_ONLY_KEYS.has(key)) {
          setOrAccumulateTaxCell(
            pd.scalars,
            key,
            {
              value: rawNum,
              rawNumber: rawNum,
              scale: 1,
              isPercentFmt: Boolean(c.isPercentFmt),
              label,
              ref: { sheet: sheet.name, address: c.address, label },
            },
            hc.period,
            duplicateWarnings,
          );
        } else {
          setOrAccumulateTaxCell(
            pd.scalars,
            key,
            {
              value: rawNum * scale,
              rawNumber: rawNum,
              scale,
              isPercentFmt: Boolean(c.isPercentFmt),
              label,
              ref: { sheet: sheet.name, address: c.address, label },
            },
            hc.period,
            duplicateWarnings,
          );
        }
      }
    }
  }

  // RT27-14: Post-pass whole-percentage detection across all unformatted rate & rate-rec-% cells in this sheet!
  let sheetWholePctMode = false;
  for (const pd of periods) {
    for (const k of RATE_ONLY_KEYS) {
      const c = pd.scalars.get(k);
      if (c && !c.isPercentFmt && Math.abs(c.rawNumber) > 1.5 && Math.abs(c.rawNumber) <= 100) {
        sheetWholePctMode = true;
      }
    }
    for (const it of pd.rateRecItems) {
      if (it.isRatePct && !it.isPercentFmt && Math.abs(it.rawNumber) > 1.5 && Math.abs(it.rawNumber) <= 100) {
        sheetWholePctMode = true;
      }
    }
  }
  for (const pd of periods) {
    for (const k of RATE_ONLY_KEYS) {
      const c = pd.scalars.get(k);
      if (c) c.value = normalizeRateValue(c.rawNumber, c.isPercentFmt, sheetWholePctMode);
    }
    for (const it of pd.rateRecItems) {
      if (it.isRatePct) it.value = normalizeRateValue(it.rawNumber, it.isPercentFmt, sheetWholePctMode);
    }
  }

  const strongTaxEvidence = hasStrongKey(allFoundKeys) || (SHEET_STRONG_TAX_HINT_RE.test(bannerText) && evalErrors.length > 0);
  return {
    sheetName: sheet.name,
    currency,
    scale,
    periods,
    evalErrors,
    duplicateWarnings,
    strongTaxEvidence,
  };
}

function collectRefs(...cells: Array<ExtractedTaxCell | undefined>): TaxCellRef[] {
  const out: TaxCellRef[] = [];
  const seen = new Set<string>();
  for (const c of cells) {
    if (!c) continue;
    const list = [c.ref, ...(c.extraRefs ?? [])];
    for (const r of list) {
      const k = `${r.sheet}!${r.address}`;
      if (!seen.has(k)) {
        seen.add(k);
        out.push(r);
      }
    }
  }
  return out;
}

/**
 * Run Crossfoot's Institutional ASC 740 / IAS 12 Income Tax Provision, ETR Reconciliation,
 * DTA/DTL Valuation Allowance, Deferred Tax Rollforward, NOL Carryforward & FIN 48 UTB Audit!
 */
export function runTaxProvisionAudit(
  input: {
    xlsxModel?: XlsxWorkbookModel;
    pdfModel?: PdfExtractionResult;
  },
  opts?: TaxProvisionAuditOptions,
): TaxProvisionAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "tax_provision_model";
  const warnings: string[] = [];
  const checks: TaxAuditCheck[] = [];

  const emptyMetrics: TaxProvisionSummaryMetrics = {
    standardLabel: "ASC 740 / IAS 12",
    periodCount: 0,
  };

  if (!input.xlsxModel || input.xlsxModel.sheets.length === 0) {
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      currency: "USD",
      overallStatus: "INCOMPLETE",
      metrics: emptyMetrics,
      schedule: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No Excel/CSV workbook provided for ASC 740 / IAS 12 tax provision audit."],
    };
  }

  let safeMat = 0;
  if (opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0) {
    safeMat = opts.materiality;
  }

  const sheetResults = input.xlsxModel.sheets
    .map((sh) => extractTaxFromSheet(sh))
    .filter((sr) => sr.strongTaxEvidence);

  if (sheetResults.length === 0) {
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      currency: "USD",
      overallStatus: "INCOMPLETE",
      metrics: emptyMetrics,
      schedule: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: [
        "No ASC 740 / IAS 12 tax provision, ETR rate reconciliation, DTA/DTL valuation allowance, NOL carryforward, or FIN 48 UTB schedule detected.",
      ],
    };
  }

  const primaryCurrency = sheetResults[0]!.currency;
  // RT27-09: NEVER silently merge foreign-currency tax tabs into the primary-currency tab!
  const compatibleSheets = sheetResults.filter((sr) => {
    if (sr.currency !== primaryCurrency) {
      warnings.push(
        `Skipped cross-currency merge of sheet "${sr.sheetName}" (${sr.currency}) into primary ${primaryCurrency} tax audit — reconcile each reporting currency separately.`,
      );
      return false;
    }
    return true;
  });
  const evaluatedSheetNames = compatibleSheets.map((s) => s.sheetName);

  // Merge periods across same-currency tax-bearing sheets (preserving per-cell display scale for exact tolerances!)
  const mergedOrder: string[] = [];
  const mergedByKey = new Map<string, ParsedPeriodData>();
  const allEvalErrors: Array<{ ref: TaxCellRef; code: string; period?: string }> = [];

  for (const sr of compatibleSheets) {
    allEvalErrors.push(...sr.evalErrors);
    for (const dw of sr.duplicateWarnings) warnings.push(dw);
    for (const p of sr.periods) {
      const pk = normalizePeriodKeySimple(p.period);
      let dst = mergedByKey.get(pk);
      if (!dst) {
        dst = {
          period: p.period,
          granularity: p.granularity,
          scalars: new Map(),
          rateRecItems: [],
        };
        mergedByKey.set(pk, dst);
        mergedOrder.push(pk);
      }
      for (const [k, cell] of p.scalars.entries()) {
        setOrAccumulateTaxCell(dst.scalars, k, cell, p.period, warnings);
      }
      dst.rateRecItems.push(...p.rateRecItems);
    }
  }

  // RT27-09: Per-check tolerance computed strictly from participating cells' scales (never inflated by another tab's $M scale!)
  const dollarTol = (refMag = 1, cells?: Array<ExtractedTaxCell | undefined>): number => {
    const cellScale =
      cells && cells.length > 0
        ? Math.max(1, ...cells.map((c) => c?.scale ?? 1))
        : Math.max(1, ...compatibleSheets.map((s) => s.scale));
    const baseTol = Math.max(1, cellScale * 0.005, Math.abs(refMag) * 1e-6);
    return Math.max(safeMat, baseTol);
  };
  const rateTol = 0.0005; // 5 bps (0.05%) standard ASC 740 ETR rounding tolerance

  let checkIdx = 0;
  const pushCheck = (c: Omit<TaxAuditCheck, "id">) => {
    checkIdx++;
    checks.push({ id: `TAX-${checkIdx}`, ...c });
  };

  // 0. Fail-closed formula errors
  for (const ee of allEvalErrors) {
    pushCheck({
      kind: "TAX_EVAL_ERROR",
      sheet: ee.ref.sheet,
      period: ee.period,
      title: `Formula Error (${ee.code}) at ${ee.ref.sheet}!${ee.ref.address}`,
      status: "FAIL",
      severity: "RED",
      formattedExpected: "Valid numeric value",
      formattedActual: ee.code,
      detail: `Tax provision schedule cell ${ee.ref.sheet}!${ee.ref.address} evaluated to ${ee.code}; audit sign-off halted.`,
      refs: [ee.ref],
    });
  }

  // Determine dominant granularity so rollup summary columns (e.g. FY 2025 after Q1..Q4) are excluded from carryforward chains!
  const granCounts = new Map<PeriodGranularity, number>();
  for (const pk of mergedOrder) {
    const g = mergedByKey.get(pk)!.granularity;
    granCounts.set(g, (granCounts.get(g) ?? 0) + 1);
  }
  const hasSubAnnual = (granCounts.get("MONTH") ?? 0) >= 2 || (granCounts.get("QUARTER") ?? 0) >= 2;
  const isSummaryRollup = (g: PeriodGranularity): boolean => hasSubAnnual && g === "YEAR";

  const schedule: TaxPeriodSnapshot[] = [];
  let prevNonSummary: ParsedPeriodData | null = null;

  for (let idx = 0; idx < mergedOrder.length; idx++) {
    const pk = mergedOrder[idx]!;
    const pd = mergedByKey.get(pk)!;
    const sc = pd.scalars;
    const get = (k: TaxSeriesKey) => sc.get(k);
    const val = (k: TaxSeriesKey) => sc.get(k)?.value;

    const ebtCell = get("PRE_TAX_INCOME");
    const curFedCell = get("CURRENT_FED");
    const curStateCell = get("CURRENT_STATE");
    const curForCell = get("CURRENT_FOREIGN");
    const curOtherCell = get("CURRENT_OTHER");
    const curTotCell = get("CURRENT_TOTAL");
    const defFedCell = get("DEFERRED_FED");
    const defStateCell = get("DEFERRED_STATE");
    const defForCell = get("DEFERRED_FOREIGN");
    const defOtherCell = get("DEFERRED_OTHER");
    const defTotCell = get("DEFERRED_TOTAL");
    const totProvCell = get("TOTAL_TAX_PROVISION");
    const statRateCell = get("STATUTORY_RATE");
    const statTaxCell = get("STATUTORY_TAX_DOLLARS");
    const etrCell = get("EFFECTIVE_TAX_RATE");
    const grossDtaCell = get("GROSS_DTA");
    const vaCell = get("VALUATION_ALLOWANCE");
    const netDtaCell = get("NET_DTA");
    const grossDtlCell = get("GROSS_DTL");
    const begNetDtaDtlCell = get("BEG_NET_DTA_DTL");
    const defOciAdjCell = get("DEFERRED_TAX_OCI_ADJ");
    const endNetDtaDtlCell = get("END_NET_DTA_DTL");
    const begNolCell = get("BEG_NOL");
    const nolGenCell = get("NOL_GENERATED");
    const nolUtilCell = get("NOL_UTILIZED");
    const nolExpCell = get("NOL_EXPIRED");
    const nolAdjCell = get("NOL_ADJ");
    const endNolCell = get("END_NOL");
    const preNolTaxableCell = get("TAXABLE_INCOME_PRE_NOL");
    const begUtbCell = get("BEG_UTB");
    const utbCurrCell = get("UTB_CURR_ADD");
    const utbPriorIncCell = get("UTB_PRIOR_INC");
    const utbPriorDecCell = get("UTB_PRIOR_DEC");
    const utbSettleCell = get("UTB_SETTLE");
    const utbLapseCell = get("UTB_LAPSE");
    const endUtbCell = get("END_UTB");

    const dollarRateItems = pd.rateRecItems.filter((it) => !it.isRatePct);
    const pctRateItems = pd.rateRecItems.filter((it) => it.isRatePct);

    const periodRefs = collectRefs(
      ebtCell,
      curTotCell,
      defTotCell,
      totProvCell,
      statRateCell,
      statTaxCell,
      etrCell,
      grossDtaCell,
      vaCell,
      netDtaCell,
      grossDtlCell,
      begNetDtaDtlCell,
      endNetDtaDtlCell,
      begNolCell,
      endNolCell,
      begUtbCell,
      endUtbCell,
    );

    schedule.push({
      period: pd.period,
      periodIndex: idx + 1,
      preTaxIncome: ebtCell?.value,
      currentFederalTax: curFedCell?.value,
      currentStateTax: curStateCell?.value,
      currentForeignTax: curForCell?.value,
      currentTaxTotal: curTotCell?.value,
      deferredFederalTax: defFedCell?.value,
      deferredStateTax: defStateCell?.value,
      deferredForeignTax: defForCell?.value,
      deferredTaxTotal: defTotCell?.value,
      totalTaxProvision: totProvCell?.value,
      statutoryRatePct: statRateCell?.value,
      statutoryTaxDollars: statTaxCell?.value,
      effectiveTaxRatePct: etrCell?.value,
      rateRecDollarItems: dollarRateItems,
      rateRecPctItems: pctRateItems,
      grossDta: grossDtaCell?.value,
      valuationAllowance: vaCell?.value,
      netDta: netDtaCell?.value,
      grossDtl: grossDtlCell?.value,
      begNetDtaDtl: begNetDtaDtlCell?.value,
      deferredTaxOciAdj: defOciAdjCell?.value,
      endNetDtaDtl: endNetDtaDtlCell?.value,
      begNol: begNolCell?.value,
      nolGenerated: nolGenCell?.value,
      nolUtilized: nolUtilCell?.value,
      nolExpired: nolExpCell?.value,
      nolAdjustment: nolAdjCell?.value,
      endNol: endNolCell?.value,
      taxableIncomeBeforeNol: preNolTaxableCell?.value,
      begUtb: begUtbCell?.value,
      utbCurrentAdditions: utbCurrCell?.value,
      utbPriorIncreases: utbPriorIncCell?.value,
      utbPriorDecreases: utbPriorDecCell?.value,
      utbSettlements: utbSettleCell?.value,
      utbLapses: utbLapseCell?.value,
      endUtb: endUtbCell?.value,
      refs: periodRefs,
    });

    // ── Check 1: Current + Deferred Jurisdiction Sub-Sums & Total Tax Provision Sum ──
    const curParts = [curFedCell, curStateCell, curForCell, curOtherCell].filter((c): c is ExtractedTaxCell => c !== undefined);
    if (curParts.length >= 2 && curTotCell) {
      const expCur = curParts.reduce((a, c) => a + c.value, 0);
      const diff = curTotCell.value - expCur;
      const ok = Math.abs(diff) <= dollarTol(Math.max(Math.abs(expCur), Math.abs(curTotCell.value)), [...curParts, curTotCell]);
      pushCheck({
        kind: "TOTAL_TAX_PROVISION_SUM",
        sheet: curTotCell.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Current Tax Jurisdiction Sub-Sum`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expCur,
        actualValue: curTotCell.value,
        formattedExpected: formatMoney(expCur, primaryCurrency),
        formattedActual: formatMoney(curTotCell.value, primaryCurrency),
        detail: ok
          ? `Current tax components (${curParts.map((p) => p.label).join(" + ")}) tie to Total Current Tax (${formatMoney(curTotCell.value, primaryCurrency)}).`
          : `Current tax components sum to ${formatMoney(expCur, primaryCurrency)} vs reported Total Current Tax ${formatMoney(curTotCell.value, primaryCurrency)} (variance ${formatMoney(diff, primaryCurrency)}).`,
        refs: collectRefs(...curParts, curTotCell),
      });
    }

    const defParts = [defFedCell, defStateCell, defForCell, defOtherCell].filter((c): c is ExtractedTaxCell => c !== undefined);
    if (defParts.length >= 2 && defTotCell) {
      const expDef = defParts.reduce((a, c) => a + c.value, 0);
      const diff = defTotCell.value - expDef;
      const ok = Math.abs(diff) <= dollarTol(Math.max(Math.abs(expDef), Math.abs(defTotCell.value)), [...defParts, defTotCell]);
      pushCheck({
        kind: "TOTAL_TAX_PROVISION_SUM",
        sheet: defTotCell.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Deferred Tax Jurisdiction Sub-Sum`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expDef,
        actualValue: defTotCell.value,
        formattedExpected: formatMoney(expDef, primaryCurrency),
        formattedActual: formatMoney(defTotCell.value, primaryCurrency),
        detail: ok
          ? `Deferred tax components (${defParts.map((p) => p.label).join(" + ")}) tie to Total Deferred Tax (${formatMoney(defTotCell.value, primaryCurrency)}).`
          : `Deferred tax components sum to ${formatMoney(expDef, primaryCurrency)} vs reported Total Deferred Tax ${formatMoney(defTotCell.value, primaryCurrency)} (variance ${formatMoney(diff, primaryCurrency)}).`,
        refs: collectRefs(...defParts, defTotCell),
      });
    }

    if (curTotCell && defTotCell && totProvCell) {
      const expTot = curTotCell.value + defTotCell.value;
      const diff = totProvCell.value - expTot;
      const ok = Math.abs(diff) <= dollarTol(Math.max(Math.abs(expTot), Math.abs(totProvCell.value)), [curTotCell, defTotCell, totProvCell]);
      pushCheck({
        kind: "TOTAL_TAX_PROVISION_SUM",
        sheet: totProvCell.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Total Tax Provision = Current + Deferred`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expTot,
        actualValue: totProvCell.value,
        formattedExpected: formatMoney(expTot, primaryCurrency),
        formattedActual: formatMoney(totProvCell.value, primaryCurrency),
        detail: ok
          ? `Current Tax (${formatMoney(curTotCell.value, primaryCurrency)}) + Deferred Tax (${formatMoney(defTotCell.value, primaryCurrency)}) ties to Total Income Tax Provision (${formatMoney(totProvCell.value, primaryCurrency)}).`
          : `Current (${formatMoney(curTotCell.value, primaryCurrency)}) + Deferred (${formatMoney(defTotCell.value, primaryCurrency)}) = ${formatMoney(expTot, primaryCurrency)}, but reported Total Tax Provision is ${formatMoney(totProvCell.value, primaryCurrency)} (variance ${formatMoney(diff, primaryCurrency)}).`,
        refs: collectRefs(curTotCell, defTotCell, totProvCell),
      });
    }

    // ── Check 2: Effective Tax Rate (ETR) = Total Tax Provision / Pre-Tax Income (EBT) ──
    if (etrCell && totProvCell && ebtCell) {
      if (Math.abs(ebtCell.value) < 1e-6) {
        pushCheck({
          kind: "EFFECTIVE_TAX_RATE_PROOF",
          sheet: etrCell.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Effective Tax Rate (Near-Zero EBT)`,
          status: "WARNING",
          severity: "AMBER",
          actualValue: etrCell.value,
          formattedExpected: "Undefined (EBT ≈ 0)",
          formattedActual: formatPct(etrCell.value),
          detail: `Pre-Tax Income (EBT) is near zero (${formatMoney(ebtCell.value, primaryCurrency)}); ETR (${formatPct(etrCell.value)}) is not meaningful.`,
          refs: collectRefs(ebtCell, totProvCell, etrCell),
        });
      } else {
        const expEtr = totProvCell.value / ebtCell.value;
        const diff = etrCell.value - expEtr;
        const ok = Math.abs(diff) <= rateTol;
        pushCheck({
          kind: "EFFECTIVE_TAX_RATE_PROOF",
          sheet: etrCell.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Effective Tax Rate (ETR = Provision / EBT)`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEtr,
          actualValue: etrCell.value,
          formattedExpected: formatPct(expEtr),
          formattedActual: formatPct(etrCell.value),
          detail: ok
            ? `Reported ETR (${formatPct(etrCell.value)}) ties to Total Tax Provision (${formatMoney(totProvCell.value, primaryCurrency)}) / EBT (${formatMoney(ebtCell.value, primaryCurrency)}) = ${formatPct(expEtr)}.`
            : `Reported ETR is ${formatPct(etrCell.value)} vs computed Provision / EBT = ${formatPct(expEtr)} (variance ${((diff) * 10000).toFixed(1)} bps).`,
          refs: collectRefs(ebtCell, totProvCell, etrCell),
        });
      }
    }

    // ── Check 3: ASC 740-10-50-12 Statutory-to-ETR Rate Reconciliation (Dollar & Percentage Bridges!) ──
    if (ebtCell && statRateCell && statTaxCell) {
      const expStatTax = ebtCell.value * statRateCell.value;
      const diff = statTaxCell.value - expStatTax;
      const ok = Math.abs(diff) <= dollarTol(Math.max(Math.abs(expStatTax), Math.abs(statTaxCell.value)));
      pushCheck({
        kind: "STATUTORY_TO_ETR_RATE_REC",
        sheet: statTaxCell.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Expected Tax at Statutory Rate ($)`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expStatTax,
        actualValue: statTaxCell.value,
        formattedExpected: formatMoney(expStatTax, primaryCurrency),
        formattedActual: formatMoney(statTaxCell.value, primaryCurrency),
        detail: ok
          ? `EBT (${formatMoney(ebtCell.value, primaryCurrency)}) × Statutory Rate (${formatPct(statRateCell.value)}) ties to Expected Statutory Tax (${formatMoney(statTaxCell.value, primaryCurrency)}).`
          : `EBT × Statutory Rate = ${formatMoney(expStatTax, primaryCurrency)}, but reported Expected Statutory Tax is ${formatMoney(statTaxCell.value, primaryCurrency)} (variance ${formatMoney(diff, primaryCurrency)}).`,
        refs: collectRefs(ebtCell, statRateCell, statTaxCell),
      });
    }

    if (dollarRateItems.length > 0 && totProvCell && (statTaxCell || (ebtCell && statRateCell))) {
      const baseStatDollar = statTaxCell ? statTaxCell.value : ebtCell!.value * statRateCell!.value;
      const sumItems = dollarRateItems.reduce((a, it) => a + it.value, 0);
      const expProv = baseStatDollar + sumItems;
      const diff = totProvCell.value - expProv;
      const ok = Math.abs(diff) <= dollarTol(Math.max(Math.abs(expProv), Math.abs(totProvCell.value)));
      const itemRefs = dollarRateItems.map((it) => it.ref);
      const baseRefs = statTaxCell ? collectRefs(statTaxCell, totProvCell) : collectRefs(ebtCell, statRateCell, totProvCell);
      pushCheck({
        kind: "STATUTORY_TO_ETR_RATE_REC",
        sheet: totProvCell.ref.sheet,
        period: pd.period,
        title: `${pd.period}: ASC 740 Statutory-to-Provision Dollar Bridge`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expProv,
        actualValue: totProvCell.value,
        formattedExpected: formatMoney(expProv, primaryCurrency),
        formattedActual: formatMoney(totProvCell.value, primaryCurrency),
        detail: ok
          ? `Statutory Tax (${formatMoney(baseStatDollar, primaryCurrency)}) + ${dollarRateItems.length} rate-rec items (${formatMoney(sumItems, primaryCurrency)}) ties to Total Tax Provision (${formatMoney(totProvCell.value, primaryCurrency)}).`
          : `Statutory Tax (${formatMoney(baseStatDollar, primaryCurrency)}) + ${dollarRateItems.length} rate-rec items (${formatMoney(sumItems, primaryCurrency)}) = ${formatMoney(expProv, primaryCurrency)} vs reported Total Tax Provision ${formatMoney(totProvCell.value, primaryCurrency)} (unexplained plug ${formatMoney(diff, primaryCurrency)}).`,
        refs: [...baseRefs, ...itemRefs].slice(0, 12),
      });
    }

    // RT27-16: Gate percentage bridge when EBT ≈ 0 (do NOT report PASS on meaningless 0-EBT ETR bridge!)
    if (
      pctRateItems.length > 0 &&
      statRateCell &&
      (!ebtCell || Math.abs(ebtCell.value) >= 1e-6) &&
      (etrCell || (totProvCell && ebtCell))
    ) {
      const targetEtr = etrCell ? etrCell.value : totProvCell!.value / ebtCell!.value;
      const sumPct = pctRateItems.reduce((a, it) => a + it.value, 0);
      const expEtr = statRateCell.value + sumPct;
      const diff = targetEtr - expEtr;
      const ok = Math.abs(diff) <= rateTol;
      const baseRefs = etrCell ? collectRefs(statRateCell, etrCell) : collectRefs(statRateCell, totProvCell, ebtCell);
      pushCheck({
        kind: "STATUTORY_TO_ETR_RATE_REC",
        sheet: (etrCell ?? statRateCell).ref.sheet,
        period: pd.period,
        title: `${pd.period}: ASC 740 Statutory-to-ETR Percentage Bridge`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expEtr,
        actualValue: targetEtr,
        formattedExpected: formatPct(expEtr),
        formattedActual: formatPct(targetEtr),
        detail: ok
          ? `Statutory Rate (${formatPct(statRateCell.value)}) + ${pctRateItems.length} rate-rec % items (${formatPct(sumPct)}) ties to Effective Tax Rate (${formatPct(targetEtr)}).`
          : `Statutory Rate (${formatPct(statRateCell.value)}) + ${pctRateItems.length} rate-rec % items (${formatPct(sumPct)}) = ${formatPct(expEtr)} vs Effective Tax Rate ${formatPct(targetEtr)} (unexplained variance ${(diff * 10000).toFixed(1)} bps).`,
        refs: [...baseRefs, ...pctRateItems.map((it) => it.ref)].slice(0, 12),
      });
    }

    // ── Check 4: ASC 740-10-30-5 DTA / Valuation Allowance / DTL Net Proof ──
    if (grossDtaCell && vaCell && netDtaCell) {
      const absVa = Math.abs(vaCell.value);
      const expNetDta = grossDtaCell.value - absVa;
      const diff = netDtaCell.value - expNetDta;
      const tol = dollarTol(Math.max(Math.abs(grossDtaCell.value), Math.abs(netDtaCell.value)));
      const invalidDomain = grossDtaCell.value < -tol || absVa > grossDtaCell.value + tol || netDtaCell.value < -tol;
      const ok = !invalidDomain && Math.abs(diff) <= tol;
      pushCheck({
        kind: "DTA_VALUATION_ALLOWANCE_NET_PROOF",
        sheet: netDtaCell.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Net DTA = Gross DTA - Valuation Allowance`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expNetDta,
        actualValue: netDtaCell.value,
        formattedExpected: formatMoney(expNetDta, primaryCurrency),
        formattedActual: formatMoney(netDtaCell.value, primaryCurrency),
        detail: invalidDomain
          ? `ASC 740 domain breach: Gross DTA (${formatMoney(grossDtaCell.value, primaryCurrency)}), |VA| (${formatMoney(absVa, primaryCurrency)}), Net DTA (${formatMoney(netDtaCell.value, primaryCurrency)}) — VA cannot exceed Gross DTA and balances must be non-negative.`
          : ok
            ? `Gross DTA (${formatMoney(grossDtaCell.value, primaryCurrency)}) - Valuation Allowance (${formatMoney(absVa, primaryCurrency)}) ties to Net DTA (${formatMoney(netDtaCell.value, primaryCurrency)}).`
            : `Gross DTA (${formatMoney(grossDtaCell.value, primaryCurrency)}) - VA (${formatMoney(absVa, primaryCurrency)}) = ${formatMoney(expNetDta, primaryCurrency)} vs reported Net DTA ${formatMoney(netDtaCell.value, primaryCurrency)} (variance ${formatMoney(diff, primaryCurrency)}).`,
        refs: collectRefs(grossDtaCell, vaCell, netDtaCell),
      });
    }

    if (grossDtlCell && endNetDtaDtlCell && (netDtaCell || grossDtaCell)) {
      const effectiveNetDta = netDtaCell
        ? netDtaCell.value
        : grossDtaCell!.value - (vaCell ? Math.abs(vaCell.value) : 0);
      const absDtl = Math.abs(grossDtlCell.value);
      const expNetPos = effectiveNetDta - absDtl;
      const diff = endNetDtaDtlCell.value - expNetPos;
      const ok = Math.abs(diff) <= dollarTol(Math.max(Math.abs(effectiveNetDta), absDtl, Math.abs(endNetDtaDtlCell.value)));
      pushCheck({
        kind: "DTA_VALUATION_ALLOWANCE_NET_PROOF",
        sheet: endNetDtaDtlCell.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Net DTA/(DTL) = Net DTA - Gross DTL`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expNetPos,
        actualValue: endNetDtaDtlCell.value,
        formattedExpected: formatMoney(expNetPos, primaryCurrency),
        formattedActual: formatMoney(endNetDtaDtlCell.value, primaryCurrency),
        detail: ok
          ? `Net DTA (${formatMoney(effectiveNetDta, primaryCurrency)}) - Gross DTL (${formatMoney(absDtl, primaryCurrency)}) ties to Net DTA/(DTL) (${formatMoney(endNetDtaDtlCell.value, primaryCurrency)}).`
          : `Net DTA (${formatMoney(effectiveNetDta, primaryCurrency)}) - Gross DTL (${formatMoney(absDtl, primaryCurrency)}) = ${formatMoney(expNetPos, primaryCurrency)} vs reported Net DTA/(DTL) ${formatMoney(endNetDtaDtlCell.value, primaryCurrency)} (variance ${formatMoney(diff, primaryCurrency)}).`,
        refs: collectRefs(netDtaCell ?? grossDtaCell, vaCell, grossDtlCell, endNetDtaDtlCell),
      });
    }

    // ── Check 5: Balance Sheet ↔ P&L Deferred Tax Rollforward ──
    if (begNetDtaDtlCell && defTotCell && endNetDtaDtlCell) {
      const adj = defOciAdjCell?.value ?? 0;
      // ASC 740 identity: Positive Deferred Tax Expense DECREASES Net DTA (or increases Net DTL)!
      const expEnd = begNetDtaDtlCell.value - defTotCell.value + adj;
      const diff = endNetDtaDtlCell.value - expEnd;
      const ok = Math.abs(diff) <= dollarTol(Math.max(Math.abs(begNetDtaDtlCell.value), Math.abs(endNetDtaDtlCell.value), Math.abs(defTotCell.value)));
      pushCheck({
        kind: "DEFERRED_TAX_ROLLFORWARD",
        sheet: endNetDtaDtlCell.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Deferred Tax BS ↔ P&L Rollforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expEnd,
        actualValue: endNetDtaDtlCell.value,
        formattedExpected: formatMoney(expEnd, primaryCurrency),
        formattedActual: formatMoney(endNetDtaDtlCell.value, primaryCurrency),
        detail: ok
          ? `Beg Net DTA/(DTL) (${formatMoney(begNetDtaDtlCell.value, primaryCurrency)}) - Deferred Tax Expense (${formatMoney(defTotCell.value, primaryCurrency)})${adj !== 0 ? ` + OCI/Acq/FX Adj (${formatMoney(adj, primaryCurrency)})` : ""} ties to Ending Net DTA/(DTL) (${formatMoney(endNetDtaDtlCell.value, primaryCurrency)}).`
          : `Beg Net DTA/(DTL) - Deferred Tax Expense${adj !== 0 ? " + Adj" : ""} = ${formatMoney(expEnd, primaryCurrency)}, but reported Ending Net DTA/(DTL) is ${formatMoney(endNetDtaDtlCell.value, primaryCurrency)} (unreconciled variance ${formatMoney(diff, primaryCurrency)}).`,
        refs: collectRefs(begNetDtaDtlCell, defTotCell, defOciAdjCell, endNetDtaDtlCell),
      });
    }

    // Inter-period Net DTA/(DTL) carryforward continuity
    if (!isSummaryRollup(pd.granularity) && prevNonSummary && begNetDtaDtlCell) {
      const prevEnd = prevNonSummary.scalars.get("END_NET_DTA_DTL");
      if (prevEnd && prevNonSummary.granularity === pd.granularity) {
        const diff = begNetDtaDtlCell.value - prevEnd.value;
        const ok = Math.abs(diff) <= dollarTol(Math.max(Math.abs(prevEnd.value), Math.abs(begNetDtaDtlCell.value)));
        if (!ok) {
          pushCheck({
            kind: "DEFERRED_TAX_ROLLFORWARD",
            sheet: begNetDtaDtlCell.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Net DTA/(DTL) Carryforward Break`,
            status: "FAIL",
            severity: "RED",
            expectedValue: prevEnd.value,
            actualValue: begNetDtaDtlCell.value,
            formattedExpected: formatMoney(prevEnd.value, primaryCurrency),
            formattedActual: formatMoney(begNetDtaDtlCell.value, primaryCurrency),
            detail: `Beginning Net DTA/(DTL) (${formatMoney(begNetDtaDtlCell.value, primaryCurrency)}) does not match ${prevNonSummary.period} Ending Net DTA/(DTL) (${formatMoney(prevEnd.value, primaryCurrency)}).`,
            refs: collectRefs(prevEnd, begNetDtaDtlCell),
          });
        }
      }
    }

    // ── Check 6: IRC §172 / §382 NOL Carryforward Rollforward ──
    if (begNolCell && endNolCell) {
      const gen = nolGenCell?.value ?? 0;
      const utilAbs = nolUtilCell ? Math.abs(nolUtilCell.value) : 0;
      const expAbs = nolExpCell ? Math.abs(nolExpCell.value) : 0;
      const adj = nolAdjCell?.value ?? 0;
      const expEndNol = begNolCell.value + gen - utilAbs - expAbs + adj;
      const diff = endNolCell.value - expEndNol;
      const tol = dollarTol(Math.max(Math.abs(begNolCell.value), Math.abs(endNolCell.value), Math.abs(gen)));
      const domainBreach =
        begNolCell.value < -tol ||
        endNolCell.value < -tol ||
        gen < -tol ||
        utilAbs > begNolCell.value + gen + Math.max(0, adj) + tol;
      const ok = !domainBreach && Math.abs(diff) <= tol;
      pushCheck({
        kind: "NOL_CARRYFORWARD_ROLLFORWARD",
        sheet: endNolCell.ref.sheet,
        period: pd.period,
        title: `${pd.period}: NOL Carryforward Rollforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expEndNol,
        actualValue: endNolCell.value,
        formattedExpected: formatMoney(expEndNol, primaryCurrency),
        formattedActual: formatMoney(endNolCell.value, primaryCurrency),
        detail: domainBreach
          ? `NOL carryforward domain violation: Beg (${formatMoney(begNolCell.value, primaryCurrency)}), Generated (${formatMoney(gen, primaryCurrency)}), Utilized (${formatMoney(utilAbs, primaryCurrency)}), End (${formatMoney(endNolCell.value, primaryCurrency)}) — balances must be >= 0 and utilization cannot exceed available NOL.`
          : ok
            ? `Beg NOL (${formatMoney(begNolCell.value, primaryCurrency)}) + Generated (${formatMoney(gen, primaryCurrency)}) - Utilized (${formatMoney(utilAbs, primaryCurrency)})${expAbs > 0 ? ` - Expired/§382 (${formatMoney(expAbs, primaryCurrency)})` : ""} ties to Ending NOL (${formatMoney(endNolCell.value, primaryCurrency)}).`
            : `Expected Ending NOL ${formatMoney(expEndNol, primaryCurrency)} vs reported ${formatMoney(endNolCell.value, primaryCurrency)} (variance ${formatMoney(diff, primaryCurrency)}).`,
        refs: collectRefs(begNolCell, nolGenCell, nolUtilCell, nolExpCell, nolAdjCell, endNolCell),
      });

      // TCJA 80% Taxable Income Utilization Cap Check (IRC §172(a)(2))
      if (preNolTaxableCell && nolUtilCell && utilAbs > 0) {
        const ti = preNolTaxableCell.value;
        const cap80 = Math.max(0, ti * 0.8);
        if (ti <= 0 || utilAbs > ti + tol) {
          pushCheck({
            kind: "NOL_CARRYFORWARD_ROLLFORWARD",
            sheet: nolUtilCell.ref.sheet,
            period: pd.period,
            title: `${pd.period}: NOL Utilization Exceeds Taxable Income`,
            status: "FAIL",
            severity: "RED",
            expectedValue: Math.max(0, ti),
            actualValue: utilAbs,
            formattedExpected: `<= ${formatMoney(Math.max(0, ti), primaryCurrency)}`,
            formattedActual: formatMoney(utilAbs, primaryCurrency),
            detail: `NOL Utilized (${formatMoney(utilAbs, primaryCurrency)}) exceeds Pre-NOL Taxable Income (${formatMoney(ti, primaryCurrency)}).`,
            refs: collectRefs(preNolTaxableCell, nolUtilCell),
          });
        } else if (utilAbs > cap80 + tol) {
          pushCheck({
            kind: "NOL_CARRYFORWARD_ROLLFORWARD",
            sheet: nolUtilCell.ref.sheet,
            period: pd.period,
            title: `${pd.period}: IRC §172 TCJA 80% NOL Utilization Cap Review`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: cap80,
            actualValue: utilAbs,
            formattedExpected: `<= ${formatMoney(cap80, primaryCurrency)} (80%)`,
            formattedActual: formatMoney(utilAbs, primaryCurrency),
            detail: `NOL Utilized (${formatMoney(utilAbs, primaryCurrency)}) exceeds 80% TCJA limit (${formatMoney(cap80, primaryCurrency)}) on Pre-NOL Taxable Income (${formatMoney(ti, primaryCurrency)}) — verify pre-2018 grandfathered NOL vintage.`,
            refs: collectRefs(preNolTaxableCell, nolUtilCell),
          });
        }
      }
    }

    // Inter-period NOL carryforward continuity
    if (!isSummaryRollup(pd.granularity) && prevNonSummary && begNolCell) {
      const prevEndNol = prevNonSummary.scalars.get("END_NOL");
      if (prevEndNol && prevNonSummary.granularity === pd.granularity) {
        const diff = begNolCell.value - prevEndNol.value;
        const ok = Math.abs(diff) <= dollarTol(Math.max(Math.abs(prevEndNol.value), Math.abs(begNolCell.value)));
        if (!ok) {
          pushCheck({
            kind: "NOL_CARRYFORWARD_ROLLFORWARD",
            sheet: begNolCell.ref.sheet,
            period: pd.period,
            title: `${pd.period}: NOL Inter-Period Carryforward Break`,
            status: "FAIL",
            severity: "RED",
            expectedValue: prevEndNol.value,
            actualValue: begNolCell.value,
            formattedExpected: formatMoney(prevEndNol.value, primaryCurrency),
            formattedActual: formatMoney(begNolCell.value, primaryCurrency),
            detail: `Beginning NOL (${formatMoney(begNolCell.value, primaryCurrency)}) does not match ${prevNonSummary.period} Ending NOL (${formatMoney(prevEndNol.value, primaryCurrency)}).`,
            refs: collectRefs(prevEndNol, begNolCell),
          });
        }
      }
    }

    // ── Check 7: ASC 740-10-50-15A FIN 48 Unrecognized Tax Benefits (UTB) Rollforward ──
    if (begUtbCell && endUtbCell) {
      const currAdd = utbCurrCell?.value ?? 0;
      const priorInc = utbPriorIncCell?.value ?? 0;
      const priorDec = utbPriorDecCell ? Math.abs(utbPriorDecCell.value) : 0;
      const settle = utbSettleCell ? Math.abs(utbSettleCell.value) : 0;
      const lapse = utbLapseCell ? Math.abs(utbLapseCell.value) : 0;
      const expEndUtb = begUtbCell.value + currAdd + priorInc - priorDec - settle - lapse;
      const diff = endUtbCell.value - expEndUtb;
      const tol = dollarTol(Math.max(Math.abs(begUtbCell.value), Math.abs(endUtbCell.value)), [begUtbCell, endUtbCell]);
      // RT27-15: Current-year additions and prior-year increases MUST be non-negative!
      const domainBreach = begUtbCell.value < -tol || endUtbCell.value < -tol || currAdd < -tol || priorInc < -tol;
      const ok = !domainBreach && Math.abs(diff) <= tol;
      pushCheck({
        kind: "FIN48_UTB_ROLLFORWARD",
        sheet: endUtbCell.ref.sheet,
        period: pd.period,
        title: `${pd.period}: FIN 48 Unrecognized Tax Benefits Rollforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expEndUtb,
        actualValue: endUtbCell.value,
        formattedExpected: formatMoney(expEndUtb, primaryCurrency),
        formattedActual: formatMoney(endUtbCell.value, primaryCurrency),
        detail: domainBreach
          ? `FIN 48 UTB balance cannot be negative (Beg ${formatMoney(begUtbCell.value, primaryCurrency)}, End ${formatMoney(endUtbCell.value, primaryCurrency)}).`
          : ok
            ? `UTB rollforward ties cleanly to Ending UTB (${formatMoney(endUtbCell.value, primaryCurrency)}).`
            : `Expected Ending UTB ${formatMoney(expEndUtb, primaryCurrency)} vs reported ${formatMoney(endUtbCell.value, primaryCurrency)} (variance ${formatMoney(diff, primaryCurrency)}).`,
        refs: collectRefs(begUtbCell, utbCurrCell, utbPriorIncCell, utbPriorDecCell, utbSettleCell, utbLapseCell, endUtbCell),
      });

      if (!isSummaryRollup(pd.granularity) && prevNonSummary) {
        const prevEndUtb = prevNonSummary.scalars.get("END_UTB");
        if (prevEndUtb && prevNonSummary.granularity === pd.granularity) {
          const carryDiff = begUtbCell.value - prevEndUtb.value;
          if (Math.abs(carryDiff) > dollarTol(Math.max(Math.abs(prevEndUtb.value), Math.abs(begUtbCell.value)))) {
            pushCheck({
              kind: "FIN48_UTB_ROLLFORWARD",
              sheet: begUtbCell.ref.sheet,
              period: pd.period,
              title: `${pd.period}: FIN 48 UTB Inter-Period Carryforward Break`,
              status: "FAIL",
              severity: "RED",
              expectedValue: prevEndUtb.value,
              actualValue: begUtbCell.value,
              formattedExpected: formatMoney(prevEndUtb.value, primaryCurrency),
              formattedActual: formatMoney(begUtbCell.value, primaryCurrency),
              detail: `Beginning UTB (${formatMoney(begUtbCell.value, primaryCurrency)}) does not match ${prevNonSummary.period} Ending UTB (${formatMoney(prevEndUtb.value, primaryCurrency)}).`,
              refs: collectRefs(prevEndUtb, begUtbCell),
            });
          }
        }
      }
    }

    if (!isSummaryRollup(pd.granularity)) {
      prevNonSummary = pd;
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: TaxProvisionAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const latest = schedule[schedule.length - 1];
  const metrics: TaxProvisionSummaryMetrics = {
    standardLabel: "ASC 740 / IAS 12",
    periodCount: schedule.length,
    latestPeriod: latest?.period,
    latestPreTaxIncome: latest?.preTaxIncome,
    latestTotalTaxProvision: latest?.totalTaxProvision,
    latestCurrentTax: latest?.currentTaxTotal,
    latestDeferredTax: latest?.deferredTaxTotal,
    latestStatutoryRatePct: latest?.statutoryRatePct,
    latestEffectiveTaxRatePct:
      latest?.effectiveTaxRatePct ??
      (latest?.totalTaxProvision !== undefined && latest?.preTaxIncome !== undefined && Math.abs(latest.preTaxIncome) >= 1e-6
        ? latest.totalTaxProvision / latest.preTaxIncome
        : undefined),
    latestGrossDta: latest?.grossDta,
    latestValuationAllowance: latest?.valuationAllowance,
    latestNetDta: latest?.netDta,
    latestGrossDtl: latest?.grossDtl,
    latestNetDtaDtl: latest?.endNetDtaDtl,
    latestEndingNol: latest?.endNol,
    latestEndingUtb: latest?.endUtb,
  };

  if (checks.length === 0) {
    warnings.push("Tax schedule labels detected, but insufficient paired components to execute ASC 740 reconciliation checks.");
  }

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    sheetEvaluated: evaluatedSheetNames.join(", "),
    currency: primaryCurrency,
    overallStatus,
    metrics,
    schedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

/** Build Big 4 / Corporate Tax ASC 740 / IAS 12 Audit Memo Markdown! */
export function buildTaxProvisionMemoMarkdown(
  report: TaxProvisionAuditReport,
  engagement?: EngagementMetadata,
): string {
  const cur = report.currency;
  const m = report.metrics;
  const lines: string[] = [
    `# Crossfoot Institutional ASC 740 / IAS 12 Income Tax Provision & ETR Audit Memo`,
    ``,
    `- **Engine:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Source:** ${mdEsc(report.sourceName)}${report.sheetEvaluated ? ` (${mdEsc(report.sheetEvaluated)})` : ""}`,
    `- **Accounting Standard:** ${m.standardLabel}`,
    `- **Currency:** ${cur}`,
    `- **Overall Verdict:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
  ];
  if (engagement?.clientName) lines.push(`- **Client / Entity:** ${mdEsc(engagement.clientName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdEsc(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${mdEsc(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdEsc(engagement.reviewer)}`);
  lines.push(``);

  if (m.periodCount > 0) {
    lines.push(`## Executive Tax Provision Summary (${mdEsc(m.latestPeriod ?? "Latest Period")})`, ``);
    if (m.latestPreTaxIncome !== undefined) lines.push(`- **Pre-Tax Income (EBT):** ${formatMoney(m.latestPreTaxIncome, cur)}`);
    if (m.latestTotalTaxProvision !== undefined) {
      lines.push(
        `- **Total Income Tax Provision:** ${formatMoney(m.latestTotalTaxProvision, cur)}${
          m.latestCurrentTax !== undefined && m.latestDeferredTax !== undefined
            ? ` (Current: ${formatMoney(m.latestCurrentTax, cur)} · Deferred: ${formatMoney(m.latestDeferredTax, cur)})`
            : ""
        }`,
      );
    }
    if (m.latestEffectiveTaxRatePct !== undefined) {
      lines.push(
        `- **Effective Tax Rate (ETR):** ${formatPct(m.latestEffectiveTaxRatePct)}${
          m.latestStatutoryRatePct !== undefined ? ` (vs Statutory ${formatPct(m.latestStatutoryRatePct)})` : ""
        }`,
      );
    }
    if (m.latestNetDtaDtl !== undefined || m.latestNetDta !== undefined) {
      lines.push(
        `- **Deferred Tax Position:** Net DTA ${m.latestNetDta !== undefined ? formatMoney(m.latestNetDta, cur) : "—"} · Gross DTL ${m.latestGrossDtl !== undefined ? formatMoney(Math.abs(m.latestGrossDtl), cur) : "—"} · Net DTA/(DTL) ${m.latestNetDtaDtl !== undefined ? formatMoney(m.latestNetDtaDtl, cur) : "—"}`,
      );
    }
    if (m.latestEndingNol !== undefined) lines.push(`- **Ending NOL Carryforward:** ${formatMoney(m.latestEndingNol, cur)}`);
    if (m.latestEndingUtb !== undefined) lines.push(`- **Ending FIN 48 UTB:** ${formatMoney(m.latestEndingUtb, cur)}`);
    lines.push(``);
  }

  if (report.checks.length > 0) {
    lines.push(
      `## ASC 740 / IAS 12 Mathematical Verification Schedule`,
      ``,
      `| ID | Period | Check | Expected | Actual | Status | Cells | Detail |`,
      `| --- | --- | --- | ---: | ---: | :---: | --- | --- |`,
    );
    for (const c of report.checks) {
      const refsStr = c.refs.length > 0 ? c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") : "—";
      lines.push(
        `| ${c.id} | ${mdEsc(c.period ?? "—")} | ${mdEsc(c.title)} | ${mdEsc(c.formattedExpected ?? "—")} | ${mdEsc(c.formattedActual ?? "—")} | **${c.status}** | ${mdEsc(refsStr)} | ${mdEsc(c.detail)} |`,
      );
    }
    lines.push(``);
  }

  if (report.warnings.length > 0) {
    lines.push(`## Warnings`, ``);
    for (const w of report.warnings) lines.push(`- ${mdEsc(w)}`);
    lines.push(``);
  }
  return lines.join("\n");
}
