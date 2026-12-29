/**
 * Crossfoot v4.8.0 — Institutional ASC 230 / IAS 7 Statement of Cash Flows Reconciliation,
 * Indirect & Direct Operating Cash Flow Bridge, Working Capital Sign-Flip Cross-Check,
 * Investing/Financing Subtotal Proofs, ASU 2016-18 Restricted Cash Rollforward & Free Cash Flow Audit Engine!
 *
 * Audits:
 *  1. Operating Cash Flow (CFO) Reconciliation Proof (`CF_OPERATING_PROOF`):
 *     - Indirect Method: Net Income + Non-Cash Adjustments (D&A, SBC, Deferred Taxes, Amortization, Impairment, Loss/(Gain) on Disposals, Other Non-Cash)
 *       + Changes in Operating Assets & Liabilities (ΔAR, ΔInventory, ΔPrepaid, ΔAP, ΔAccrued Liabilities, ΔDeferred Revenue, Other WC) === Operating Cash Flow
 *     - Direct Method (ASC 230-10-45-25): Cash Received from Customers + Cash Paid to Suppliers/Employees + Interest/Taxes Paid === Operating Cash Flow
 *     - Balance-Sheet Working Capital Sign-Flip Cross-Check (when Balance Sheet Beg/End AR, Inventory, AP, Deferred Revenue appear in the workbook!):
 *       CF ΔAR === -(End AR - Beg AR), CF ΔInventory === -(End Inv - Beg Inv), CF ΔAP === +(End AP - Beg AP), CF ΔDeferred Revenue === +(End DefRev - Beg DefRev)
 *  2. Investing (CFI) & Financing (CFF) Subtotal Proofs (`CF_INVESTING_FINANCING_PROOF`):
 *     - Sum(Investing Activities: CapEx, Acquisitions, Investment Purchases/Proceeds, Asset Sales, Other Investing) === Cash Flow from Investing (CFI)
 *     - Sum(Financing Activities: Debt Issuance/Repayments, Equity Issuance, Buybacks, Dividends Paid, Lease Principal, Other Financing) === Cash Flow from Financing (CFF)
 *  3. Cash, FX Effect & ASU 2016-18 Restricted Cash Rollforward Proof (`CF_CASH_BRIDGE_PROOF`):
 *     - CFO + CFI + CFF + Effect of FX on Cash === Net Change in Cash & Cash Equivalents
 *     - Beginning Cash (& Restricted Cash) + Net Change in Cash === Ending Cash (& Restricted Cash)
 *     - ASU 2016-18 Restricted Cash Tie-Out: Ending Unrestricted Cash + Ending Restricted Cash === Ending Cash & Restricted Cash
 *     - Non-Negative Ending Cash Floor & Chronological Multi-Period Carryforward (End Cash(t) === Beg Cash(t+1))
 *  4. Free Cash Flow (FCF) & Quality-of-Earnings Cash Conversion Proof (`CF_FCF_QUALITY_PROOF`):
 *     - Free Cash Flow === Operating Cash Flow - |CapEx| (catches CapEx sign-flip adding CapEx to OCF!)
 *     - Earnings Cash-Conversion Quality Watch (WARNING when Net Income > 0 and OCF < 0 or OCF/NI < 50%)
 *  5. Formula Evaluation Error Audit (`CF_EVAL_ERROR`) on any cash flow / working capital / restricted cash cell.
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parsePureTemporalPeriod } from "./hedgeAudit.ts";

export type CashFlowCheckKind =
  | "CF_OPERATING_PROOF"
  | "CF_INVESTING_FINANCING_PROOF"
  | "CF_CASH_BRIDGE_PROOF"
  | "CF_FCF_QUALITY_PROOF"
  | "CF_EVAL_ERROR";

export interface CashFlowCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface CashFlowAuditCheck {
  id: string;
  kind: CashFlowCheckKind;
  sheet: string;
  period?: string;
  title: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: CashFlowCellRef[];
}

export interface CashFlowPeriodSnapshot {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  // Operating Activities
  netIncome?: number;
  nonCashAdjustmentsTotal?: number;
  workingCapitalChangesTotal?: number;
  cfDeltaAr?: number;
  cfDeltaInventory?: number;
  cfDeltaAp?: number;
  cfDeltaDeferredRev?: number;
  directOperatingTotal?: number;
  operatingCashFlow?: number;
  // Investing Activities
  capex?: number;
  investingComponentsTotal?: number;
  investingCashFlow?: number;
  // Financing Activities
  financingComponentsTotal?: number;
  financingCashFlow?: number;
  // Cash & Restricted Cash Bridge (ASU 2016-18)
  fxEffectOnCash?: number;
  netChangeInCash?: number;
  begCash?: number;
  endCash?: number;
  endUnrestrictedCash?: number;
  endRestrictedCash?: number;
  // Free Cash Flow & Quality
  reportedFcf?: number;
  computedFcf?: number;
  cashConversionRatio?: number;
  refs: CashFlowCellRef[];
}

export interface CashFlowAuditMetrics {
  standardLabel: string;
  methodLabel: "Indirect" | "Direct" | "Mixed";
  periodCount: number;
  latestOperatingCashFlow?: number;
  latestInvestingCashFlow?: number;
  latestFinancingCashFlow?: number;
  latestFreeCashFlow?: number;
  latestEndingCash?: number;
  latestCashConversionRatio?: number;
}

export interface CashFlowAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: CashFlowAuditMetrics;
  schedule: CashFlowPeriodSnapshot[];
  checks: CashFlowAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface CashFlowAuditOptions {
  materiality?: number;
}

type CfSection = "DEFAULT" | "OPERATING" | "INVESTING" | "FINANCING" | "SUMMARY" | "SUPPLEMENTAL";

type CfSeriesKey =
  | "NET_INCOME"
  | "NON_CASH_ITEM"
  | "WC_DELTA_AR"
  | "WC_DELTA_INV"
  | "WC_DELTA_AP"
  | "WC_DELTA_DEFREV"
  | "WC_OTHER"
  | "DIRECT_OP_ITEM"
  | "TOTAL_CFO"
  | "CAPEX"
  | "INVESTING_OTHER"
  | "TOTAL_CFI"
  | "FINANCING_ITEM"
  | "TOTAL_CFF"
  | "FX_ON_CASH"
  | "NET_CHANGE_CASH"
  | "BEG_CASH"
  | "BEG_UNRESTRICTED_CASH"
  | "BEG_RESTRICTED_CASH"
  | "END_CASH"
  | "END_UNRESTRICTED_CASH"
  | "END_RESTRICTED_CASH"
  | "REPORTED_FCF";

const ADDITIVE_KEYS = new Set<CfSeriesKey>([
  "NON_CASH_ITEM",
  "WC_DELTA_AR",
  "WC_DELTA_INV",
  "WC_DELTA_AP",
  "WC_DELTA_DEFREV",
  "WC_OTHER",
  "DIRECT_OP_ITEM",
  "CAPEX",
  "INVESTING_OTHER",
  "FINANCING_ITEM",
]);

const CONFLICT_TOTAL_KEYS = new Set<CfSeriesKey>(["TOTAL_CFO", "TOTAL_CFI", "TOTAL_CFF", "NET_CHANGE_CASH", "BEG_CASH", "END_CASH"]);

interface ExtractedCfCell {
  value: number;
  rawNumber: number;
  scale: number;
  label: string;
  ref: CashFlowCellRef;
  extraRefs?: CashFlowCellRef[];
}

function allRefs(c?: ExtractedCfCell): CashFlowCellRef[] {
  if (!c) return [];
  return [c.ref, ...(c.extraRefs ?? [])];
}

function detectCurrency(text: string): string | null {
  if (/\b(?:EUR|€)\b|€/.test(text)) return "EUR";
  if (/\b(?:GBP|£)\b|£/.test(text)) return "GBP";
  if (/\b(?:JPY|¥)\b|¥/.test(text)) return "JPY";
  if (/\bCHF\b/.test(text)) return "CHF";
  if (/\bCAD\b|C\$/.test(text)) return "CAD";
  if (/\bAUD\b|A\$/.test(text)) return "AUD";
  if (/\b(?:USD|\$)\b|\$/.test(text)) return "USD";
  return null;
}

function currencySymbol(ccy: string): string {
  switch (ccy) {
    case "EUR":
      return "€";
    case "GBP":
      return "£";
    case "JPY":
      return "¥";
    case "CHF":
      return "CHF ";
    case "CAD":
      return "C$";
    case "AUD":
      return "A$";
    default:
      return "$";
  }
}

function fmtCurrency(val: number, ccy: string): string {
  const sym = currencySymbol(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(2)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function fmtPct(ratio: number): string {
  return `${(ratio * 100).toFixed(1)}%`;
}

function detectUnitScaleFromText(text: string): number {
  const lower = text.toLowerCase();
  if (/(?:\bin\s+billions\b|\$b\b|\(\s*\$?\s*in\s+billions?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|\$|€|£)?\s*b(?:n|illions?)?\s*\))/i.test(lower)) {
    return 1_000_000_000;
  }
  if (/(?:\bin\s+millions\b|\$m\b|\(\s*\$?\s*in\s+millions?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|\$|€|£)?\s*m(?:n|illions?)?\s*\))/i.test(lower)) {
    return 1_000_000;
  }
  if (/(?:\bin\s+thousands\b|\$k\b|\(\s*\$?\s*in\s+thousands?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|\$|€|£)?\s*(?:k|000s?|thousands?)\s*\))/i.test(lower)) {
    return 1_000;
  }
  return 1;
}

function isPercentFormatCode(numFmt?: string): boolean {
  if (!numFmt) return false;
  const cleaned = numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return cleaned.includes("%");
}

function getNumericFromCell(cell: XlsxCellModel): number | null {
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return v;
  return null;
}

function getStringFromCell(cell: XlsxCellModel): string {
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "string") return v.trim();
  return "";
}

function getCellErrorString(cell: XlsxCellModel): string | null {
  const errRe = /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|ERROR!)$/i;
  if (typeof cell.evaluatedValue === "string" && errRe.test(cell.evaluatedValue.trim())) {
    return cell.evaluatedValue.trim().toUpperCase();
  }
  if (typeof cell.cachedValue === "string" && errRe.test(cell.cachedValue.trim())) {
    return cell.cachedValue.trim().toUpperCase();
  }
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
  return null;
}

function isLikelyPeriodHeader(s: string): boolean {
  const t = s.trim();
  if (!t || t.length > 48) return false;
  if (parsePureTemporalPeriod(t) !== null) return true;
  if (/^(?:fy\s*\d{2,4}|20\d{2}|19\d{2}|q[1-4]\s*['’-]?\d{2,4}|[1-4]q\s*\d{2,4}|ytd|ltm|current\s+period|prior\s+period)$/i.test(t)) {
    return true;
  }
  return false;
}

function detectLabelColumn(grid: Map<string, XlsxCellModel>, maxRow: number): number {
  let col1Strings = 0;
  let col2Strings = 0;
  for (let r = 1; r <= Math.min(maxRow, 40); r++) {
    const c1 = grid.get(`${r}:1`);
    const c2 = grid.get(`${r}:2`);
    if (c1 && getStringFromCell(c1)) col1Strings += 1;
    if (c2 && getStringFromCell(c2)) col2Strings += 1;
  }
  return col1Strings === 0 && col2Strings >= 2 ? 2 : 1;
}

function detectCfSectionHeader(label: string): CfSection | null {
  const l = label.toLowerCase().trim();
  if (/\b(?:cash\s+flows?\s+from\s+operating|operating\s+activities)\b/i.test(l) && !/\b(?:net\s+cash|total\s+operating|provided\s+by|used\s+in)\b/i.test(l)) {
    return "OPERATING";
  }
  if (/\b(?:cash\s+flows?\s+from\s+investing|investing\s+activities)\b/i.test(l) && !/\b(?:net\s+cash|total\s+investing|provided\s+by|used\s+in)\b/i.test(l)) {
    return "INVESTING";
  }
  if (/\b(?:cash\s+flows?\s+from\s+financing|financing\s+activities)\b/i.test(l) && !/\b(?:net\s+cash|total\s+financing|provided\s+by|used\s+in)\b/i.test(l)) {
    return "FINANCING";
  }
  if (/\b(?:supplemental\s+(?:cash\s+flow|non[\s-]*cash)|non[\s-]*cash\s+investing\s+and\s+financing|memo\s+items?)\b/i.test(l)) {
    return "SUPPLEMENTAL";
  }
  // RT38-07: Recognize "Reconciliation of cash, cash equivalents..." & FCF Reconciliation as SUMMARY!
  if (/\b(?:cash\s+reconciliation|restricted\s+cash\s+reconciliation|reconciliation\s+of\s+cash|free\s+cash\s+flow\s+reconciliation)\b/i.test(l)) {
    return "SUMMARY";
  }
  return null;
}

function classifyCfRow(
  label: string,
  section: CfSection,
  seenTotals: { cfo: boolean; cfi: boolean; cff: boolean },
): CfSeriesKey | null {
  const l = label.toLowerCase().trim();
  if (!l) return null;
  // RT38-09: Fix `%` matching (never `\b%\b`) & exclude yield/conversion/margin/per-share ratios!
  if (/%|\b(?:margin|conversion|yield|pct|percent|per\s+share|eps|ratio)\b/i.test(l)) return null;

  // RT38-09: Free Cash Flow (exclude Unlevered FCF, support Non-GAAP / Adjusted / Levered / Reported FCF with proper grouping!)
  if (
    !/\bunlevered\b/i.test(l) &&
    /^(?:(?:reported|levered|non[\s-]*gaap|adjusted)\s+)?(?:free\s+cash\s+flow(?:\s*\(fcf\))?|fcf)$/i.test(l)
  ) {
    return "REPORTED_FCF";
  }

  // RT38-07: ASU 2016-18 Beginning & Ending Cash + Restricted Cash Reconciliation (Oxford comma & "at beginning/end of year/period"!)
  const hasCashAndRestr = /\bcash(?:,|\s+and)\s+cash\s+equivalents,?\s+(?:and|&)\s+restricted\s+cash\b|\bcash\s+(?:and|&)\s+restricted\s+cash\b/i.test(l);
  const isEndCue = /\b(?:ending|closing)\b|\bat\s+end(?:\s+of\s+(?:year|period))?\b/i.test(l);
  const isBegCue = /\b(?:beginning|opening)\b|\bat\s+beginning(?:\s+of\s+(?:year|period))?\b/i.test(l);

  if (hasCashAndRestr && isEndCue) return "END_CASH";
  if (hasCashAndRestr && isBegCue) return "BEG_CASH";
  if (/\brestricted\s+cash\b/i.test(l) && isBegCue) return "BEG_RESTRICTED_CASH";
  if (/\brestricted\s+cash\b/i.test(l) && (isEndCue || /^restricted\s+cash$/i.test(l))) return "END_RESTRICTED_CASH";
  if (/\bcash\s+and\s+cash\s+equivalents\b/i.test(l) && !/\brestricted\b/i.test(l) && isBegCue) return "BEG_UNRESTRICTED_CASH";
  if (/\bcash\s+and\s+cash\s+equivalents\b/i.test(l) && !/\brestricted\b/i.test(l) && isEndCue) return "END_UNRESTRICTED_CASH";
  if (isBegCue && /\bcash\b/i.test(l) && !/\b(?:change|flow|paid|received|provided|used)\b/i.test(l)) return "BEG_CASH";
  if (isEndCue && /\bcash\b/i.test(l) && !/\b(?:change|flow|paid|received|provided|used)\b/i.test(l)) return "END_CASH";

  // Skip Supplemental non-cash disclosures
  if (section === "SUPPLEMENTAL") return null;

  // RT38-06 & RT38-08: Section Subtotals (accept "Net cash provided by (used in) ...", exclude "Operating cash flow before working capital changes"!)
  const dirClause = "(?:provided\\s+by\\s*\\(?\\s*used\\s+in\\s*\\)?|used\\s+in\\s*\\(?\\s*provided\\s+by\\s*\\)?|provided\\s+by|generated\\s+by|used\\s+in|from)";
  if (
    !/\bbefore\s+(?:working\s+capital|changes\s+in)\b/i.test(l) &&
    (new RegExp(`\\b(?:(?:net|total)\\s+)?cash(?:\\s+flows?)?\\s+${dirClause}\\s+operating\\b`, "i").test(l) ||
      /\b(?:total\s+operating\s+cash\s+flow|operating\s+cash\s+flow(?:\s*\(cfo\))?|cash\s+flow\s+from\s+operations|\bcfo\b|\bocf\b)\b/i.test(l))
  ) {
    return "TOTAL_CFO";
  }
  if (
    new RegExp(`\\b(?:(?:net|total)\\s+)?cash(?:\\s+flows?)?\\s+${dirClause}\\s+investing\\b`, "i").test(l) ||
    /\b(?:total\s+investing\s+cash\s+flow|investing\s+cash\s+flow(?:\s*\(cfi\))?|\bcfi\b)\b/i.test(l)
  ) {
    return "TOTAL_CFI";
  }
  if (
    new RegExp(`\\b(?:(?:net|total)\\s+)?cash(?:\\s+flows?)?\\s+${dirClause}\\s+financing\\b`, "i").test(l) ||
    /\b(?:total\s+financing\s+cash\s+flow|financing\s+cash\s+flow(?:\s*\(cff\))?|\bcff\b)\b/i.test(l)
  ) {
    return "TOTAL_CFF";
  }
  if (/\b(?:effect\s+of\s+(?:exchange\s+rate|fx|foreign\s+currency)|fx\s+impact\s+on\s+cash|foreign\s+exchange\s+effect\s+on\s+cash)\b/i.test(l)) {
    return "FX_ON_CASH";
  }
  if (/\b(?:net\s+(?:increase|decrease|change)\s*(?:\/\s*\(?decrease\)?)?\s+in\s+cash|change\s+in\s+cash(?:\s+and\s+(?:cash\s+equivalents|restricted\s+cash))?)\b/i.test(l)) {
    return "NET_CHANGE_CASH";
  }

  // RT38-01 & RT38-08: Never double-count CapEx from SUMMARY / FCF Reconciliation tables OR "Total Capital Expenditures" subtotals!
  if (section === "SUMMARY") return null;
  if (section === "INVESTING") {
    if (seenTotals.cfi || /\b(?:total|subtotal)\b/i.test(l)) return null;
    if (
      /\b(?:capital\s+expenditures?|capex|purchases?\s+of\s+(?:property|pp&e|ppe|equipment|fixed\s+assets)|additions?\s+to\s+(?:property|pp&e|ppe|fixed\s+assets))\b/i.test(
        l,
      )
    ) {
      return "CAPEX";
    }
    return "INVESTING_OTHER";
  }
  if (section === "FINANCING") {
    // RT38-07 & RT38-09: Stop sweeping rows into FINANCING_ITEM once CFF subtotal has been seen, and never sweep cash balance rows!
    if (seenTotals.cff || /\b(?:total|subtotal)\b/i.test(l)) return null;
    return "FINANCING_ITEM";
  }
  if (
    section === "DEFAULT" &&
    !seenTotals.cfi &&
    !/\b(?:total|subtotal)\b/i.test(l) &&
    /\b(?:capital\s+expenditures?|capex|purchases?\s+of\s+(?:property|pp&e|ppe|equipment|fixed\s+assets)|additions?\s+to\s+(?:property|pp&e|ppe|fixed\s+assets))\b/i.test(
      l,
    )
  ) {
    return "CAPEX";
  }

  // Operating Activities
  if (section === "OPERATING" || section === "DEFAULT") {
    if (seenTotals.cfo && section === "OPERATING") return null;
    if (/\bbefore\s+(?:working\s+capital|changes\s+in)\b/i.test(l)) return null;
    if (/^(?:consolidated\s+)?net\s+(?:income|earnings|loss)\b/i.test(l)) return "NET_INCOME";

    // Direct Method & IAS 7 Indirect Operating Interest/Tax Paid items
    if (
      /\b(?:cash\s+(?:received|collected)\s+from\s+customers|cash\s+paid\s+to\s+(?:suppliers|vendors|employees)|cash\s+paid\s+for\s+(?:interest|income\s+taxes|operating\s+expenses)|interest\s+paid|income\s+taxes?\s+paid)\b/i.test(
        l,
      )
    ) {
      return "DIRECT_OP_ITEM";
    }

    // RT38-03 & RT38-05: Working Capital Changes (route compound "and accrued / and other / and contract" rows to WC_OTHER so they never falsely fail standalone BS tie-outs!)
    const hasWcCue = /\b(?:changes?\s+in|increase\s*\/?\s*\(?decrease\)?\s+in|decrease\s*\/?\s*\(?increase\)?\s+in|Δ|delta)\b/i.test(l) || section === "OPERATING";
    const isCompoundWc = /\band\s+(?:accrued|other|unbilled|contract|customer\s+deposits|prepaid|payable|receivable|liabilities|assets)\b/i.test(l);
    if (hasWcCue) {
      if (!isCompoundWc && /\b(?:accounts?\s+receivable|trade\s+receivables?|\bar\b)\b/i.test(l) && !/\b(?:bad\s+debt|provision|allowance)\b/i.test(l)) {
        return "WC_DELTA_AR";
      }
      if (!isCompoundWc && /\b(?:inventories|inventory)\b/i.test(l) && !/\b(?:write[\s-]*(?:down|off)|impairment|obsolescence|provision)\b/i.test(l)) {
        return "WC_DELTA_INV";
      }
      if (!isCompoundWc && /\b(?:accounts?\s+payable|trade\s+payables?|\bap\b)\b/i.test(l)) {
        return "WC_DELTA_AP";
      }
      if (!isCompoundWc && /\b(?:deferred\s+revenue|unearned\s+revenue|contract\s+liabilities?)\b/i.test(l)) {
        return "WC_DELTA_DEFREV";
      }
      if (
        isCompoundWc ||
        /\b(?:prepaid|accrued\s+(?:expenses?|liabilities?)|other\s+(?:operating\s+|current\s+|non[\s-]*current\s+|long[\s-]*term\s+|accrued\s+)*(?:assets?|liabilities?|operating\s+activities|items?)|working\s+capital|(?:income\s+)?taxes?\s+payable|operating\s+lease\s+(?:assets?|liabilities?|assets?\s+and\s+liabilities?))\b/i.test(
          l,
        )
      ) {
        return "WC_OTHER";
      }
    }

    // RT38-03: Broadened Non-Cash Adjustments (SEC 10-K / IAS 7: Restructuring, Provision for credit/doubtful/inventory losses, Write-offs, Allowance, plural Losses/Gains on!)
    if (
      /\b(?:depreciation|amortization|d&a|stock[\s-]*based\s+compensation|share[\s-]*based\s+compensation|\bsbc\b|deferred\s+(?:income\s+)?tax(?:es)?|impairment|write[\s-]*(?:down|off)|bad\s+debt|credit\s+loss\s+provision|restructuring\s+(?:charges?|costs?|expense)|provision\s+for\s+(?:credit|loan|doubtful|bad\s+debt|inventory|obsolescence|losses?)|allowance\s+for\s+(?:doubtful|credit)|(?:loss(?:es)?|gain(?:s)?)\s*(?:\/?\s*\(?(?:gains?|losses?)\)?)?\s+on|non[\s-]*cash|pik\s+interest|accretion|unrealized\s+(?:loss|gain)|equity\s+in\s+(?:loss|earnings))\b/i.test(
        l,
      )
    ) {
      return "NON_CASH_ITEM";
    }
  }

  return null;
}

interface BsWcEntry {
  val: number;
  currency: string;
  ref: CashFlowCellRef;
}

interface BsWorkingCapitalMap {
  // key: `${currency}\0${periodKey}` -> balances (RT38-04: currency-isolated BS lookups!)
  ar: Map<string, BsWcEntry>;
  inv: Map<string, BsWcEntry>;
  ap: Map<string, BsWcEntry>;
  defRev: Map<string, BsWcEntry>;
  currenciesFound: Set<string>;
}

function extractWorkbookBalanceSheetWc(wb: XlsxWorkbookModel, wbCurrency: string, wbScale: number): BsWorkingCapitalMap {
  const out: BsWorkingCapitalMap = {
    ar: new Map(),
    inv: new Map(),
    ap: new Map(),
    defRev: new Map(),
    currenciesFound: new Set(),
  };
  for (const sheet of wb.sheets) {
    if (/^_Crossfoot_/i.test(sheet.name)) continue;
    let maxRow = 0;
    let maxCol = 0;
    const grid = new Map<string, XlsxCellModel>();
    let banner = sheet.name + " ";
    for (const c of sheet.cells.values()) {
      if (c.row > maxRow) maxRow = c.row;
      if (c.col > maxCol) maxCol = c.col;
      grid.set(`${c.row}:${c.col}`, c);
      if (c.row <= 4) {
        const s = getStringFromCell(c);
        if (s) banner += s + " ";
      }
    }
    if (!/\b(?:balance\s+sheet|\bbs\b|financial\s+position|working\s+capital\s+balances?)\b/i.test(banner)) continue;
    if (/\b(?:cash\s+flow|\bcf\b)\b/i.test(banner) && !/\bbalance\s+sheet\b/i.test(banner)) continue;

    const bsCcy = detectCurrency(banner) ?? wbCurrency;
    out.currenciesFound.add(bsCcy);
    const detSc = detectUnitScaleFromText(banner);
    const sheetSc = detSc !== 1 ? detSc : wbScale;
    const labelCol = detectLabelColumn(grid, maxRow);
    let periods: Array<{ col: number; key: string }> = [];
    let hdrRow = -1;
    for (let r = 1; r <= Math.min(maxRow, 12); r++) {
      const rp: Array<{ col: number; key: string }> = [];
      for (let c = labelCol + 1; c <= Math.min(maxCol, 30); c++) {
        const cell = grid.get(`${r}:${c}`);
        if (!cell) continue;
        const num = getNumericFromCell(cell);
        const str = getStringFromCell(cell);
        const lbl = num !== null && Number.isInteger(num) && num >= 1990 && num <= 2099 && !str ? `FY ${num}` : str;
        const parsed = lbl ? parsePureTemporalPeriod(lbl) : null;
        if (parsed) rp.push({ col: c, key: `${parsed.granularity}:${parsed.seq}` });
      }
      if (rp.length > periods.length) {
        periods = rp;
        hdrRow = r;
      }
    }
    if (periods.length < 2) continue;

    for (let r = hdrRow + 1; r <= Math.min(maxRow, 200); r++) {
      const lblCell = grid.get(`${r}:${labelCol}`);
      const lbl = lblCell ? getStringFromCell(lblCell) : "";
      if (!lbl) continue;
      const low = lbl.toLowerCase();
      if (/%|\b(?:change|delta|Δ|days|dso|dio|dpo|turnover|ratio)\b/i.test(low)) continue;
      let target: Map<string, BsWcEntry> | null = null;
      // RT38-04: Match "Accounts receivable, net of allowance of $5M" cleanly!
      if (/^(?:accounts?\s+receivable|trade\s+receivables?)(?:,?\s*net(?:\s+of\s+.*)?|\s*\(net\))?$/i.test(low)) target = out.ar;
      else if (/^(?:inventories|inventory)(?:,?\s*net(?:\s+of\s+.*)?)?$/i.test(low)) target = out.inv;
      else if (/^(?:accounts?\s+payable|trade\s+payables?)$/i.test(low)) target = out.ap;
      else if (/^(?:deferred\s+revenue|unearned\s+revenue|contract\s+liabilities?)(?:\s*\(current\))?$/i.test(low)) target = out.defRev;
      if (!target) continue;

      const rowSc = detectUnitScaleFromText(lbl);
      const effSc = rowSc !== 1 ? rowSc : sheetSc;
      for (const p of periods) {
        const cell = grid.get(`${r}:${p.col}`);
        if (!cell) continue;
        const num = getNumericFromCell(cell);
        if (num === null) continue;
        const ck = `${bsCcy}\0${p.key}`;
        if (!target.has(ck)) {
          target.set(ck, { val: num * effSc, currency: bsCcy, ref: { sheet: sheet.name, address: cell.address, label: lbl } });
        }
      }
    }
  }
  return out;
}

export function runCashFlowAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: CashFlowAuditOptions = {},
): CashFlowAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "workbook";
  const evaluatedAtIso = new Date().toISOString();
  const hasExplicitMateriality =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0;
  const materiality = hasExplicitMateriality ? options.materiality! : 0;

  const emptyReport = (currency = "USD", warnings: string[] = []): CashFlowAuditReport => ({
    sourceName,
    evaluatedAtIso,
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 230 / IAS 7",
      methodLabel: "Indirect",
      periodCount: 0,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  });

  const wb = input.xlsxModel;
  if (!wb || wb.sheets.length === 0) return emptyReport();

  let wbCurrency = "USD";
  let wbCurrencyFound = false;
  let wbScale = 1;
  for (const s of wb.sheets) {
    if (/^_Crossfoot_/i.test(s.name)) continue;
    let txt = s.name + " ";
    for (const c of s.cells.values()) {
      if (c.row <= 4) {
        const st = getStringFromCell(c);
        if (st) txt += st + " ";
      }
    }
    if (!wbCurrencyFound) {
      const ccy = detectCurrency(txt);
      if (ccy) {
        wbCurrency = ccy;
        wbCurrencyFound = true;
      }
    }
    if (wbScale === 1) {
      const sc = detectUnitScaleFromText(txt);
      if (sc !== 1) wbScale = sc;
    }
    if (wbCurrencyFound && wbScale !== 1) break;
  }

  const bsWc = extractWorkbookBalanceSheetWc(wb, wbCurrency, wbScale);

  const checks: CashFlowAuditCheck[] = [];
  const warnings: string[] = [];
  const schedule: CashFlowPeriodSnapshot[] = [];
  let checkSeq = 0;
  const pushCheck = (c: Omit<CashFlowAuditCheck, "id">) => {
    checkSeq += 1;
    checks.push({ id: `CF-${checkSeq}`, ...c });
  };

  let primaryCurrency: string | null = null;
  const seenCurrencies = new Set<string>();
  let primaryStandard = "ASC 230 / IAS 7";
  let anySheetMatched = false;
  let sawIndirect = false;
  let sawDirect = false;

  for (const sheet of wb.sheets) {
    if (/^_Crossfoot_/i.test(sheet.name)) continue;
    let maxRow = 0;
    let maxCol = 0;
    const grid = new Map<string, XlsxCellModel>();
    let bannerText = sheet.name + " ";
    for (const cell of sheet.cells.values()) {
      if (cell.row > maxRow) maxRow = cell.row;
      if (cell.col > maxCol) maxCol = cell.col;
      grid.set(`${cell.row}:${cell.col}`, cell);
      if (cell.row <= 4) {
        const st = getStringFromCell(cell);
        if (st) bannerText += st + " ";
      }
    }

    const sheetCurrency = detectCurrency(bannerText) ?? wbCurrency;
    const detScale = detectUnitScaleFromText(bannerText);
    const sheetScale = detScale !== 1 ? detScale : wbScale;
    const mentionsIas7 = /\bias\s*7\b/i.test(bannerText);
    const mentionsAsc230 = /\b(?:asc\s*230|asu\s*2016-18)\b/i.test(bannerText);
    const sheetStd =
      mentionsIas7 && !mentionsAsc230 ? "IAS 7" : mentionsAsc230 && !mentionsIas7 ? "ASC 230 / ASU 2016-18" : "ASC 230 / IAS 7";

    const labelCol = detectLabelColumn(grid, maxRow);
    let headerRow = -1;
    let periods: Array<{ col: number; label: string }> = [];
    for (let r = 1; r <= Math.min(maxRow, 15); r++) {
      const rp: Array<{ col: number; label: string }> = [];
      for (let c = labelCol + 1; c <= Math.min(maxCol, 40); c++) {
        const cell = grid.get(`${r}:${c}`);
        if (!cell) continue;
        const num = getNumericFromCell(cell);
        const str = getStringFromCell(cell);
        if (num !== null && Number.isInteger(num) && num >= 1990 && num <= 2099 && !str) {
          rp.push({ col: c, label: `FY ${num}` });
        } else if (str && isLikelyPeriodHeader(str)) {
          rp.push({ col: c, label: str });
        }
      }
      if (rp.length > periods.length) {
        periods = rp;
        headerRow = r;
      }
    }
    if (periods.length === 0) {
      const colCounts = new Map<number, number>();
      for (let r = 1; r <= Math.min(maxRow, 200); r++) {
        const c1 = grid.get(`${r}:${labelCol}`);
        if (!c1 || !getStringFromCell(c1)) continue;
        for (let c = labelCol + 1; c <= Math.min(maxCol, 20); c++) {
          const cell = grid.get(`${r}:${c}`);
          if (cell && (getNumericFromCell(cell) !== null || getCellErrorString(cell) !== null)) {
            colCounts.set(c, (colCounts.get(c) ?? 0) + 1);
          }
        }
      }
      let bestCol = -1;
      let bestCnt = 0;
      for (const [c, cnt] of colCounts.entries()) {
        if (cnt > bestCnt) {
          bestCnt = cnt;
          bestCol = c;
        }
      }
      if (bestCol >= labelCol + 1 && bestCnt >= 2) {
        const hc = grid.get(`1:${bestCol}`) ?? grid.get(`2:${bestCol}`);
        periods = [{ col: bestCol, label: (hc ? getStringFromCell(hc) : "") || "Current Period" }];
        headerRow = 1;
      }
    }
    if (periods.length === 0) continue;

    const seriesByCol = new Map<number, Map<CfSeriesKey, ExtractedCfCell>>();
    const errorCellsByCol = new Map<number, Map<CfSeriesKey, { errCode: string; label: string; ref: CashFlowCellRef }>>();
    const conflicts: Array<{ period: string; labelA: string; valA: number; labelB: string; valB: number; refA: CashFlowCellRef; refB: CashFlowCellRef }> = [];
    const matchedKeys = new Set<CfSeriesKey>();
    let section: CfSection = "DEFAULT";
    const seenTotals = { cfo: false, cfi: false, cff: false };
    const sheetMoneyTol = hasExplicitMateriality
      ? Math.max(materiality, 1e-6 * sheetScale)
      : Math.max(1, sheetScale * 0.01);
    let hasCfAnchor = /\b(?:cash\s+flow|statement\s+of\s+cash\s+flows|asc\s*230|ias\s*7)\b/i.test(bannerText);

    for (let r = Math.max(1, headerRow + 1); r <= Math.min(maxRow, 400); r++) {
      const c1 = grid.get(`${r}:${labelCol}`);
      const label = c1 ? getStringFromCell(c1) : "";
      if (!label) continue;

      const hasNumeric = periods.some((p) => {
        const cell = grid.get(`${r}:${p.col}`);
        return cell && (getNumericFromCell(cell) !== null || getCellErrorString(cell) !== null);
      });
      const sec = detectCfSectionHeader(label);
      if (sec && !hasNumeric) {
        section = sec;
        if (sec === "OPERATING" || sec === "INVESTING" || sec === "FINANCING") hasCfAnchor = true;
        continue;
      }

      const key = classifyCfRow(label, section, seenTotals);
      if (!key) continue;

      if (key === "TOTAL_CFO") seenTotals.cfo = true;
      if (key === "TOTAL_CFI") seenTotals.cfi = true;
      if (key === "TOTAL_CFF") seenTotals.cff = true;
      if (key === "TOTAL_CFO" || key === "TOTAL_CFI" || key === "TOTAL_CFF" || key === "NET_CHANGE_CASH") {
        hasCfAnchor = true;
      }

      const rowSc = detectUnitScaleFromText(label);
      const effSc = rowSc !== 1 ? rowSc : sheetScale;

      for (const p of periods) {
        const cell = grid.get(`${r}:${p.col}`);
        if (!cell) continue;
        if (isPercentFormatCode(cell.numFmt)) continue;
        const errCode = getCellErrorString(cell);
        if (errCode) {
          let ce = errorCellsByCol.get(p.col);
          if (!ce) {
            ce = new Map();
            errorCellsByCol.set(p.col, ce);
          }
          ce.set(key, { errCode, label, ref: { sheet: sheet.name, address: cell.address, label } });
          matchedKeys.add(key);
          continue;
        }
        const num = getNumericFromCell(cell);
        if (num === null) continue;
        const val = num * effSc;

        let colMap = seriesByCol.get(p.col);
        if (!colMap) {
          colMap = new Map();
          seriesByCol.set(p.col, colMap);
        }
        const existing = colMap.get(key);
        if (!existing) {
          colMap.set(key, {
            value: val,
            rawNumber: num,
            scale: effSc,
            label,
            ref: { sheet: sheet.name, address: cell.address, label },
          });
          matchedKeys.add(key);
        } else if (ADDITIVE_KEYS.has(key)) {
          existing.value += val;
          existing.rawNumber += num;
          existing.extraRefs = [...(existing.extraRefs ?? []), { sheet: sheet.name, address: cell.address, label }];
        } else if (CONFLICT_TOTAL_KEYS.has(key) && Math.abs(existing.value - val) > sheetMoneyTol) {
          conflicts.push({
            period: p.label,
            labelA: existing.label,
            valA: existing.value,
            labelB: label,
            valB: val,
            refA: existing.ref,
            refB: { sheet: sheet.name, address: cell.address, label },
          });
        }
      }
    }

    // Require Cash Flow anchor AND at least 2 core Cash Flow signals (e.g. CFO/CFI/CFF/NetChange/BegCash/EndCash)
    const coreSignals = ["TOTAL_CFO", "TOTAL_CFI", "TOTAL_CFF", "NET_CHANGE_CASH", "BEG_CASH", "BEG_UNRESTRICTED_CASH", "END_CASH", "END_UNRESTRICTED_CASH"].filter((k) =>
      matchedKeys.has(k as CfSeriesKey),
    ).length;
    if (!hasCfAnchor || coreSignals < 2) continue;

    anySheetMatched = true;
    if (primaryCurrency === null) primaryCurrency = sheetCurrency;
    seenCurrencies.add(sheetCurrency);
    if (primaryStandard === "ASC 230 / IAS 7" && sheetStd !== "ASC 230 / IAS 7") {
      primaryStandard = sheetStd;
    }

    const moneyTol = hasExplicitMateriality
      ? Math.max(materiality, 1e-6 * sheetScale)
      : Math.max(1, sheetScale * 0.01);

    for (const conf of conflicts) {
      pushCheck({
        kind: "CF_CASH_BRIDGE_PROOF",
        sheet: sheet.name,
        period: conf.period,
        title: `Conflicting Cash Flow Total Rows "${conf.labelA}" vs "${conf.labelB}" (${conf.period})`,
        status: "WARNING",
        severity: "AMBER",
        expectedValue: conf.valA,
        actualValue: conf.valB,
        formattedExpected: fmtCurrency(conf.valA, sheetCurrency),
        formattedActual: fmtCurrency(conf.valB, sheetCurrency),
        detail: `"${conf.labelA}" (${fmtCurrency(conf.valA, sheetCurrency)}) conflicts with "${conf.labelB}" (${fmtCurrency(conf.valB, sheetCurrency)}) in ${conf.period}.`,
        refs: [conf.refA, conf.refB],
      });
    }

    const timeline: Array<{
      period: string;
      parsed: NonNullable<ReturnType<typeof parsePureTemporalPeriod>>;
      begCash?: ExtractedCfCell;
      endCash?: ExtractedCfCell;
    }> = [];
    const seenTemporalKeys = new Set<string>();

    for (const pInfo of periods) {
      const col = pInfo.col;
      const period = pInfo.label;
      const m = seriesByCol.get(col) ?? new Map<CfSeriesKey, ExtractedCfCell>();
      const errs = errorCellsByCol.get(col) ?? new Map<CfSeriesKey, { errCode: string; label: string; ref: CashFlowCellRef }>();
      if (m.size === 0 && errs.size === 0) continue;

      for (const [, eInfo] of errs.entries()) {
        pushCheck({
          kind: "CF_EVAL_ERROR",
          sheet: sheet.name,
          period,
          title: `Formula Error on ${eInfo.label} (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "Finite numeric value",
          formattedActual: eInfo.errCode,
          detail: `Cell ${sheet.name}!${eInfo.ref.address} ("${eInfo.label}") evaluated to Excel error ${eInfo.errCode}.`,
          refs: [eInfo.ref],
        });
      }

      const hasErr = (...keys: CfSeriesKey[]) => keys.some((k) => errs.has(k));

      // Disambiguate Beginning & Ending Cash (RT38-07: support separate Beginning Unrestricted + Beginning Restricted Cash!)
      const rawBegCash = m.get("BEG_CASH");
      const begUnrCash = m.get("BEG_UNRESTRICTED_CASH");
      const begRestrCash = m.get("BEG_RESTRICTED_CASH");
      const begCash = rawBegCash ?? (!begRestrCash ? begUnrCash : undefined);

      const rawEndCash = m.get("END_CASH");
      const endUnrCash = m.get("END_UNRESTRICTED_CASH");
      const endRestrCash = m.get("END_RESTRICTED_CASH");
      const effEndCash = rawEndCash ?? (!endRestrCash ? endUnrCash : undefined);

      const ni = m.get("NET_INCOME");
      const nonCash = m.get("NON_CASH_ITEM");
      const wcAr = m.get("WC_DELTA_AR");
      const wcInv = m.get("WC_DELTA_INV");
      const wcAp = m.get("WC_DELTA_AP");
      const wcDefRev = m.get("WC_DELTA_DEFREV");
      const wcOther = m.get("WC_OTHER");
      const directOp = m.get("DIRECT_OP_ITEM");
      const totalCfo = m.get("TOTAL_CFO");
      const capex = m.get("CAPEX");
      const invOther = m.get("INVESTING_OTHER");
      const totalCfi = m.get("TOTAL_CFI");
      const finItems = m.get("FINANCING_ITEM");
      const totalCff = m.get("TOTAL_CFF");
      const fxCash = m.get("FX_ON_CASH");
      const netChg = m.get("NET_CHANGE_CASH");
      const repFcf = m.get("REPORTED_FCF");

      const hasWcAny = Boolean(wcAr || wcInv || wcAp || wcDefRev || wcOther);
      const wcSum = (wcAr?.value ?? 0) + (wcInv?.value ?? 0) + (wcAp?.value ?? 0) + (wcDefRev?.value ?? 0) + (wcOther?.value ?? 0);
      const invSum = (capex?.value ?? 0) + (invOther?.value ?? 0);
      const compFcf = totalCfo && capex ? totalCfo.value - Math.abs(capex.value) : undefined;
      const convRatio = totalCfo && ni && ni.value > moneyTol ? totalCfo.value / ni.value : undefined;

      const snapRefs: CashFlowCellRef[] = [];
      for (const v of m.values()) snapRefs.push(...allRefs(v));

      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        period,
        periodIndex: schedule.length,
        netIncome: ni?.value,
        nonCashAdjustmentsTotal: nonCash?.value,
        workingCapitalChangesTotal: hasWcAny ? wcSum : undefined,
        cfDeltaAr: wcAr?.value,
        cfDeltaInventory: wcInv?.value,
        cfDeltaAp: wcAp?.value,
        cfDeltaDeferredRev: wcDefRev?.value,
        directOperatingTotal: directOp?.value,
        operatingCashFlow: totalCfo?.value,
        capex: capex?.value,
        investingComponentsTotal: capex || invOther ? invSum : undefined,
        investingCashFlow: totalCfi?.value,
        financingComponentsTotal: finItems?.value,
        financingCashFlow: totalCff?.value,
        fxEffectOnCash: fxCash?.value,
        netChangeInCash: netChg?.value,
        begCash: begCash?.value,
        endCash: effEndCash?.value,
        endUnrestrictedCash: endUnrCash?.value,
        endRestrictedCash: endRestrCash?.value,
        reportedFcf: repFcf?.value,
        computedFcf: compFcf,
        cashConversionRatio: convRatio,
        refs: snapRefs,
      });

      const parsedP = parsePureTemporalPeriod(period);
      if (parsedP) {
        const tk = `${parsedP.granularity}:${parsedP.seq}`;
        if (seenTemporalKeys.has(tk)) {
          warnings.push(`Duplicate temporal period header "${period}" detected on sheet "${sheet.name}"; carryforward verified on the first occurrence.`);
        } else {
          seenTemporalKeys.add(tk);
          timeline.push({ period, parsed: parsedP, begCash, endCash: effEndCash });
        }
      }

      const stdPrefix = sheetStd === "IAS 7" ? "IAS 7" : "ASC 230";

      // ── CHECK 1A: Indirect Operating Cash Flow Reconciliation (RT38-02: include IAS 7 Interest/Income Taxes Paid in Indirect OCF!) ──
      if (
        !hasErr("NET_INCOME", "NON_CASH_ITEM", "WC_DELTA_AR", "WC_DELTA_INV", "WC_DELTA_AP", "WC_DELTA_DEFREV", "WC_OTHER", "DIRECT_OP_ITEM", "TOTAL_CFO") &&
        ni &&
        totalCfo &&
        (nonCash || hasWcAny || directOp)
      ) {
        sawIndirect = true;
        const expCfo = ni.value + (nonCash?.value ?? 0) + wcSum + (directOp?.value ?? 0);
        const diff = Math.abs(totalCfo.value - expCfo);
        const ok = diff <= moneyTol;
        const refs = [
          ...allRefs(ni),
          ...allRefs(nonCash),
          ...allRefs(wcAr),
          ...allRefs(wcInv),
          ...allRefs(wcAp),
          ...allRefs(wcDefRev),
          ...allRefs(wcOther),
          ...allRefs(directOp),
          ...allRefs(totalCfo),
        ];
        pushCheck({
          kind: "CF_OPERATING_PROOF",
          sheet: sheet.name,
          period,
          title: ok
            ? `${stdPrefix} Indirect Operating Cash Flow Reconciliation (${period})`
            : `${stdPrefix} Operating Cash Flow Reconciliation Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expCfo,
          actualValue: totalCfo.value,
          formattedExpected: fmtCurrency(expCfo, sheetCurrency),
          formattedActual: fmtCurrency(totalCfo.value, sheetCurrency),
          detail: ok
            ? `Net Income (${fmtCurrency(ni.value, sheetCurrency)}) + Non-Cash (${fmtCurrency(nonCash?.value ?? 0, sheetCurrency)}) + Working Capital (${fmtCurrency(wcSum, sheetCurrency)})${directOp ? ` + Interest/Taxes Paid (${fmtCurrency(directOp.value, sheetCurrency)})` : ""} ties to CFO (${fmtCurrency(totalCfo.value, sheetCurrency)}).`
            : `Expected CFO ${fmtCurrency(expCfo, sheetCurrency)}, but statement reports ${fmtCurrency(totalCfo.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs,
        });
      } else if (!hasErr("DIRECT_OP_ITEM", "TOTAL_CFO") && directOp && totalCfo && !ni) {
        // ── CHECK 1B: Direct Method Operating Cash Flow Reconciliation (ASC 230-10-45-25) ──
        sawDirect = true;
        const expCfo = directOp.value;
        const diff = Math.abs(totalCfo.value - expCfo);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CF_OPERATING_PROOF",
          sheet: sheet.name,
          period,
          title: ok
            ? `${stdPrefix} Direct-Method Operating Cash Flow Proof (${period})`
            : `${stdPrefix} Direct-Method Operating Cash Flow Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expCfo,
          actualValue: totalCfo.value,
          formattedExpected: fmtCurrency(expCfo, sheetCurrency),
          formattedActual: fmtCurrency(totalCfo.value, sheetCurrency),
          detail: ok
            ? `Direct operating cash receipts & disbursements (${fmtCurrency(expCfo, sheetCurrency)}) tie to Operating Cash Flow (${fmtCurrency(totalCfo.value, sheetCurrency)}).`
            : `Direct operating components sum to ${fmtCurrency(expCfo, sheetCurrency)}, but CFO reports ${fmtCurrency(totalCfo.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [...allRefs(directOp), ...allRefs(totalCfo)],
        });
      }

      // ── CHECK 1C: Balance-Sheet Working Capital Sign-Flip Cross-Check (RT38-04: match ONLY same-currency BS!) ──
      if (parsedP) {
        const curKey = `${sheetCurrency}\0${parsedP.granularity}:${parsedP.seq}`;
        const prevKey = `${sheetCurrency}\0${parsedP.granularity}:${parsedP.seq - 1}`;
        const wcChecks: Array<{
          label: string;
          cfCell: ExtractedCfCell | undefined;
          bsMap: Map<string, BsWcEntry>;
          isAsset: boolean;
        }> = [
          { label: "Accounts Receivable", cfCell: wcAr, bsMap: bsWc.ar, isAsset: true },
          { label: "Inventory", cfCell: wcInv, bsMap: bsWc.inv, isAsset: true },
          { label: "Accounts Payable", cfCell: wcAp, bsMap: bsWc.ap, isAsset: false },
          { label: "Deferred Revenue", cfCell: wcDefRev, bsMap: bsWc.defRev, isAsset: false },
        ];
        let warnedCcyMismatch = false;
        for (const wc of wcChecks) {
          if (!wc.cfCell) continue;
          const prevBs = wc.bsMap.get(prevKey);
          const curBs = wc.bsMap.get(curKey);
          if (!prevBs || !curBs) {
            if (!warnedCcyMismatch && bsWc.currenciesFound.size > 0 && !bsWc.currenciesFound.has(sheetCurrency)) {
              warnedCcyMismatch = true;
              warnings.push(
                `Skipped Balance Sheet working capital sign-flip cross-check on "${sheet.name}" (${sheetCurrency}) because Balance Sheet is in ${Array.from(bsWc.currenciesFound).join("/")}.`,
              );
            }
            continue;
          }
          const bsDelta = curBs.val - prevBs.val;
          const expectedCf = wc.isAsset ? -bsDelta : bsDelta;
          const diff = Math.abs(wc.cfCell.value - expectedCf);
          const ok = diff <= moneyTol;
          const isExactSignFlip = !ok && Math.abs(wc.cfCell.value + expectedCf) <= moneyTol && Math.abs(expectedCf) > moneyTol;
          pushCheck({
            kind: "CF_OPERATING_PROOF",
            sheet: sheet.name,
            period,
            title: ok
              ? `Working Capital Cash Bridge: Δ${wc.label} (${period})`
              : isExactSignFlip
                ? `Working Capital Sign-Flip Break: Δ${wc.label} (${period})`
                : `Working Capital Cash Bridge Break: Δ${wc.label} (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expectedCf,
            actualValue: wc.cfCell.value,
            formattedExpected: fmtCurrency(expectedCf, sheetCurrency),
            formattedActual: fmtCurrency(wc.cfCell.value, sheetCurrency),
            detail: ok
              ? `Cash Flow Δ${wc.label} (${fmtCurrency(wc.cfCell.value, sheetCurrency)}) matches Balance Sheet change (${fmtCurrency(prevBs.val, sheetCurrency)} -> ${fmtCurrency(curBs.val, sheetCurrency)}).`
              : isExactSignFlip
                ? `SIGN-FLIP DETECTED: Cash Flow Δ${wc.label} reports ${fmtCurrency(wc.cfCell.value, sheetCurrency)}, exact opposite of Balance Sheet cash impact ${fmtCurrency(expectedCf, sheetCurrency)} (${wc.isAsset ? "asset increase is a cash OUTFLOW" : "liability increase is a cash INFLOW"}).`
                : `Cash Flow Δ${wc.label} (${fmtCurrency(wc.cfCell.value, sheetCurrency)}) diverges from Balance Sheet cash impact ${fmtCurrency(expectedCf, sheetCurrency)} by ${fmtCurrency(diff, sheetCurrency)}.`,
            refs: [...allRefs(wc.cfCell), prevBs.ref, curBs.ref],
          });
        }
      }

      // ── CHECK 2A: Cash Flow from Investing (CFI) Subtotal Proof ──
      if (!hasErr("CAPEX", "INVESTING_OTHER", "TOTAL_CFI") && totalCfi && (capex || invOther)) {
        const diff = Math.abs(totalCfi.value - invSum);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CF_INVESTING_FINANCING_PROOF",
          sheet: sheet.name,
          period,
          title: ok
            ? `${stdPrefix} Cash Flow from Investing (CFI) Subtotal (${period})`
            : `${stdPrefix} Investing Cash Flow (CFI) Subtotal Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: invSum,
          actualValue: totalCfi.value,
          formattedExpected: fmtCurrency(invSum, sheetCurrency),
          formattedActual: fmtCurrency(totalCfi.value, sheetCurrency),
          detail: ok
            ? `Investing components (${fmtCurrency(invSum, sheetCurrency)}) tie to Net Cash from Investing (${fmtCurrency(totalCfi.value, sheetCurrency)}).`
            : `Investing components sum to ${fmtCurrency(invSum, sheetCurrency)}, but CFI reports ${fmtCurrency(totalCfi.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [...allRefs(capex), ...allRefs(invOther), ...allRefs(totalCfi)],
        });
      }

      // ── CHECK 2B: Cash Flow from Financing (CFF) Subtotal Proof ──
      if (!hasErr("FINANCING_ITEM", "TOTAL_CFF") && totalCff && finItems) {
        const diff = Math.abs(totalCff.value - finItems.value);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CF_INVESTING_FINANCING_PROOF",
          sheet: sheet.name,
          period,
          title: ok
            ? `${stdPrefix} Cash Flow from Financing (CFF) Subtotal (${period})`
            : `${stdPrefix} Financing Cash Flow (CFF) Subtotal Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: finItems.value,
          actualValue: totalCff.value,
          formattedExpected: fmtCurrency(finItems.value, sheetCurrency),
          formattedActual: fmtCurrency(totalCff.value, sheetCurrency),
          detail: ok
            ? `Financing components (${fmtCurrency(finItems.value, sheetCurrency)}) tie to Net Cash from Financing (${fmtCurrency(totalCff.value, sheetCurrency)}).`
            : `Financing components sum to ${fmtCurrency(finItems.value, sheetCurrency)}, but CFF reports ${fmtCurrency(totalCff.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [...allRefs(finItems), ...allRefs(totalCff)],
        });
      }

      // ── CHECK 3A: Net Change in Cash Proof (CFO + CFI + CFF + FX === Net Change in Cash) ──
      if (!hasErr("TOTAL_CFO", "TOTAL_CFI", "TOTAL_CFF", "FX_ON_CASH", "NET_CHANGE_CASH") && totalCfo && netChg && (totalCfi || totalCff)) {
        const expNetChg = totalCfo.value + (totalCfi?.value ?? 0) + (totalCff?.value ?? 0) + (fxCash?.value ?? 0);
        const diff = Math.abs(netChg.value - expNetChg);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CF_CASH_BRIDGE_PROOF",
          sheet: sheet.name,
          period,
          title: ok
            ? `Net Change in Cash Reconciliation (CFO + CFI + CFF + FX) (${period})`
            : `Net Change in Cash Reconciliation Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNetChg,
          actualValue: netChg.value,
          formattedExpected: fmtCurrency(expNetChg, sheetCurrency),
          formattedActual: fmtCurrency(netChg.value, sheetCurrency),
          detail: ok
            ? `CFO (${fmtCurrency(totalCfo.value, sheetCurrency)}) + CFI (${fmtCurrency(totalCfi?.value ?? 0, sheetCurrency)}) + CFF (${fmtCurrency(totalCff?.value ?? 0, sheetCurrency)})${fxCash ? ` + FX (${fmtCurrency(fxCash.value, sheetCurrency)})` : ""} ties to Net Change in Cash (${fmtCurrency(netChg.value, sheetCurrency)}).`
            : `Expected Net Change in Cash ${fmtCurrency(expNetChg, sheetCurrency)}, but statement reports ${fmtCurrency(netChg.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [...allRefs(totalCfo), ...allRefs(totalCfi), ...allRefs(totalCff), ...allRefs(fxCash), ...allRefs(netChg)],
        });
      }

      // ── CHECK 3B: Cash & Restricted Cash Rollforward Proof (RT38-13: guard !netChg against CFO/CFI/CFF/FX formula errors; RT38-14: currency-aware >= 0!) ──
      if (!hasErr("BEG_CASH", "BEG_UNRESTRICTED_CASH", "NET_CHANGE_CASH", "END_CASH", "END_UNRESTRICTED_CASH") && begCash && effEndCash) {
        const canUseSubtotalFallback = !netChg && !hasErr("TOTAL_CFO", "TOTAL_CFI", "TOTAL_CFF", "FX_ON_CASH") && Boolean(totalCfo && (totalCfi || totalCff));
        const expectedDelta = netChg
          ? netChg.value
          : canUseSubtotalFallback
            ? totalCfo!.value + (totalCfi?.value ?? 0) + (totalCff?.value ?? 0) + (fxCash?.value ?? 0)
            : null;
        if (expectedDelta !== null) {
          const expEnd = begCash.value + expectedDelta;
          const diff = Math.abs(effEndCash.value - expEnd);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "CF_CASH_BRIDGE_PROOF",
            sheet: sheet.name,
            period,
            title: ok
              ? `Cash & Equivalents Ending Rollforward (${period})`
              : `Cash & Equivalents Rollforward Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expEnd,
            actualValue: effEndCash.value,
            formattedExpected: fmtCurrency(expEnd, sheetCurrency),
            formattedActual: fmtCurrency(effEndCash.value, sheetCurrency),
            detail: ok
              ? `Beginning Cash (${fmtCurrency(begCash.value, sheetCurrency)}) + Net Change (${fmtCurrency(expectedDelta, sheetCurrency)}) ties to Ending Cash (${fmtCurrency(effEndCash.value, sheetCurrency)}).`
              : `Expected Ending Cash ${fmtCurrency(expEnd, sheetCurrency)}, but statement reports ${fmtCurrency(effEndCash.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
            refs: [...allRefs(begCash), ...(netChg ? allRefs(netChg) : []), ...allRefs(effEndCash)],
          });
        }
        if (effEndCash.value < -moneyTol) {
          pushCheck({
            kind: "CF_CASH_BRIDGE_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative Ending Cash Balance (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: effEndCash.value,
            formattedExpected: `>= ${fmtCurrency(0, sheetCurrency)}`,
            formattedActual: fmtCurrency(effEndCash.value, sheetCurrency),
            detail: `Ending Cash balance (${fmtCurrency(effEndCash.value, sheetCurrency)}) is negative; cash overdrafts must be reclassified as short-term borrowings under ASC 230.`,
            refs: allRefs(effEndCash),
          });
        }
      }

      // ── CHECK 3C: ASU 2016-18 Beginning & Ending Cash + Restricted Cash Split Reconciliation ──
      if (!hasErr("BEG_UNRESTRICTED_CASH", "BEG_RESTRICTED_CASH", "BEG_CASH") && begUnrCash && begRestrCash && rawBegCash) {
        const sumBeg = begUnrCash.value + begRestrCash.value;
        const diff = Math.abs(rawBegCash.value - sumBeg);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CF_CASH_BRIDGE_PROOF",
          sheet: sheet.name,
          period,
          title: ok
            ? `ASU 2016-18 Beginning Cash & Restricted Cash Reconciliation (${period})`
            : `ASU 2016-18 Beginning Restricted Cash Reconciliation Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: sumBeg,
          actualValue: rawBegCash.value,
          formattedExpected: fmtCurrency(sumBeg, sheetCurrency),
          formattedActual: fmtCurrency(rawBegCash.value, sheetCurrency),
          detail: ok
            ? `Beginning Unrestricted Cash (${fmtCurrency(begUnrCash.value, sheetCurrency)}) + Beginning Restricted Cash (${fmtCurrency(begRestrCash.value, sheetCurrency)}) ties to Total Beginning Cash & Restricted Cash (${fmtCurrency(rawBegCash.value, sheetCurrency)}).`
            : `Beginning Unrestricted + Restricted Cash equals ${fmtCurrency(sumBeg, sheetCurrency)}, diverging from Total Beginning Cash & Restricted Cash (${fmtCurrency(rawBegCash.value, sheetCurrency)}) by ${fmtCurrency(diff, sheetCurrency)}.`,
          refs: [...allRefs(begUnrCash), ...allRefs(begRestrCash), ...allRefs(rawBegCash)],
        });
      }
      if (!hasErr("END_UNRESTRICTED_CASH", "END_RESTRICTED_CASH", "END_CASH") && endUnrCash && endRestrCash && rawEndCash) {
        if (endRestrCash.value < -moneyTol) {
          pushCheck({
            kind: "CF_CASH_BRIDGE_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative Ending Restricted Cash (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: endRestrCash.value,
            formattedExpected: `>= ${fmtCurrency(0, sheetCurrency)}`,
            formattedActual: fmtCurrency(endRestrCash.value, sheetCurrency),
            detail: `Ending Restricted Cash (${fmtCurrency(endRestrCash.value, sheetCurrency)}) cannot be negative.`,
            refs: allRefs(endRestrCash),
          });
        }
        const sumCash = endUnrCash.value + endRestrCash.value;
        const diff = Math.abs(rawEndCash.value - sumCash);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CF_CASH_BRIDGE_PROOF",
          sheet: sheet.name,
          period,
          title: ok
            ? `ASU 2016-18 Cash & Restricted Cash Reconciliation (${period})`
            : `ASU 2016-18 Restricted Cash Reconciliation Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: sumCash,
          actualValue: rawEndCash.value,
          formattedExpected: fmtCurrency(sumCash, sheetCurrency),
          formattedActual: fmtCurrency(rawEndCash.value, sheetCurrency),
          detail: ok
            ? `Unrestricted Cash (${fmtCurrency(endUnrCash.value, sheetCurrency)}) + Restricted Cash (${fmtCurrency(endRestrCash.value, sheetCurrency)}) ties to Total Cash & Restricted Cash (${fmtCurrency(rawEndCash.value, sheetCurrency)}).`
            : `Unrestricted + Restricted Cash equals ${fmtCurrency(sumCash, sheetCurrency)}, diverging from Total Ending Cash & Restricted Cash (${fmtCurrency(rawEndCash.value, sheetCurrency)}) by ${fmtCurrency(diff, sheetCurrency)}.`,
          refs: [...allRefs(endUnrCash), ...allRefs(endRestrCash), ...allRefs(rawEndCash)],
        });
      }

      // ── CHECK 4A: Free Cash Flow (FCF = CFO - |CapEx|) Proof ──
      if (!hasErr("TOTAL_CFO", "CAPEX", "REPORTED_FCF") && totalCfo && capex && repFcf) {
        const expFcf = totalCfo.value - Math.abs(capex.value);
        const diff = Math.abs(repFcf.value - expFcf);
        const ok = diff <= moneyTol;
        const addedCapex = !ok && Math.abs(repFcf.value - (totalCfo.value + Math.abs(capex.value))) <= moneyTol && Math.abs(capex.value) > moneyTol;
        pushCheck({
          kind: "CF_FCF_QUALITY_PROOF",
          sheet: sheet.name,
          period,
          title: ok
            ? `Free Cash Flow Proof (CFO − |CapEx|) (${period})`
            : addedCapex
              ? `Free Cash Flow CapEx Sign-Flip Break (${period})`
              : `Free Cash Flow Reconciliation Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expFcf,
          actualValue: repFcf.value,
          formattedExpected: fmtCurrency(expFcf, sheetCurrency),
          formattedActual: fmtCurrency(repFcf.value, sheetCurrency),
          detail: ok
            ? `Reported Free Cash Flow (${fmtCurrency(repFcf.value, sheetCurrency)}) ties to CFO (${fmtCurrency(totalCfo.value, sheetCurrency)}) − |CapEx| (${fmtCurrency(Math.abs(capex.value), sheetCurrency)}).`
            : addedCapex
              ? `CAPEX SIGN-FLIP: Reported FCF (${fmtCurrency(repFcf.value, sheetCurrency)}) ADDED CapEx (${fmtCurrency(Math.abs(capex.value), sheetCurrency)}) to CFO instead of subtracting it (true FCF: ${fmtCurrency(expFcf, sheetCurrency)}).`
              : `Expected Free Cash Flow ${fmtCurrency(expFcf, sheetCurrency)}, but schedule reports ${fmtCurrency(repFcf.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [...allRefs(totalCfo), ...allRefs(capex), ...allRefs(repFcf)],
        });
      }

      // ── CHECK 4B: Quality-of-Earnings Cash Conversion Watch (OCF / Net Income) ──
      if (!hasErr("NET_INCOME", "TOTAL_CFO") && ni && totalCfo && ni.value > moneyTol) {
        const ratio = totalCfo.value / ni.value;
        if (totalCfo.value < -moneyTol || ratio < 0.5 - 1e-6) {
          pushCheck({
            kind: "CF_FCF_QUALITY_PROOF",
            sheet: sheet.name,
            period,
            title: `Earnings Cash-Conversion Divergence Watch (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.5,
            actualValue: ratio,
            formattedExpected: ">= 50.0% OCF / Net Income",
            formattedActual: fmtPct(ratio),
            detail: `Operating Cash Flow (${fmtCurrency(totalCfo.value, sheetCurrency)}) is ${fmtPct(ratio)} of Net Income (${fmtCurrency(ni.value, sheetCurrency)}); inspect aggressive revenue accruals or working capital buildup.`,
            refs: [...allRefs(ni), ...allRefs(totalCfo)],
          });
        }
      }
    }

    // Chronological Multi-Period Cash Carryforward (End Cash(t) === Beg Cash(t+1))
    const byGran = new Map<string, typeof timeline>();
    for (const t of timeline) {
      const arr = byGran.get(t.parsed.granularity) ?? [];
      arr.push(t);
      byGran.set(t.parsed.granularity, arr);
    }
    for (const arr of byGran.values()) {
      arr.sort((a, b) => a.parsed.seq - b.parsed.seq);
      for (let i = 0; i < arr.length - 1; i++) {
        const prev = arr[i]!;
        const next = arr[i + 1]!;
        if (next.parsed.seq !== prev.parsed.seq + 1) continue;
        if (prev.endCash && next.begCash) {
          const diff = Math.abs(next.begCash.value - prev.endCash.value);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "CF_CASH_BRIDGE_PROOF",
            sheet: sheet.name,
            period: next.period,
            title: ok
              ? `Cash Opening Carryforward (${prev.period} -> ${next.period})`
              : `Cash Opening Carryforward Break (${prev.period} -> ${next.period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: prev.endCash.value,
            actualValue: next.begCash.value,
            formattedExpected: fmtCurrency(prev.endCash.value, sheetCurrency),
            formattedActual: fmtCurrency(next.begCash.value, sheetCurrency),
            detail: ok
              ? `Ending Cash (${prev.period}: ${fmtCurrency(prev.endCash.value, sheetCurrency)}) carries cleanly into Beginning Cash (${next.period}).`
              : `Prior Ending Cash (${prev.period}: ${fmtCurrency(prev.endCash.value, sheetCurrency)}) does not match Beginning Cash (${next.period}: ${fmtCurrency(next.begCash.value, sheetCurrency)}).`,
            refs: [...allRefs(prev.endCash), ...allRefs(next.begCash)],
          });
        }
      }
    }
  }

  if (!anySheetMatched || checks.length === 0) {
    return emptyReport(primaryCurrency ?? wbCurrency, warnings);
  }

  if (seenCurrencies.size > 1) {
    warnings.push(
      `Multiple currencies detected across cash flow statements (${Array.from(seenCurrencies).join(", ")}); each sheet was audited in its native reporting currency.`,
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CashFlowAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const sortedByTime = [...schedule].sort((a, b) => {
    const pa = parsePureTemporalPeriod(a.period);
    const pb = parsePureTemporalPeriod(b.period);
    if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
    if (pa && !pb) return 1;
    if (!pa && pb) return -1;
    return a.periodIndex - b.periodIndex;
  });
  const rev = [...sortedByTime].reverse();
  const latestCfo = rev.find((s) => s.operatingCashFlow !== undefined)?.operatingCashFlow;
  const latestCfi = rev.find((s) => s.investingCashFlow !== undefined)?.investingCashFlow;
  const latestCff = rev.find((s) => s.financingCashFlow !== undefined)?.financingCashFlow;
  const latestFcf = rev.find((s) => s.reportedFcf !== undefined || s.computedFcf !== undefined);
  const latestEndCash = rev.find((s) => s.endCash !== undefined)?.endCash;
  const latestConv = rev.find((s) => s.cashConversionRatio !== undefined)?.cashConversionRatio;

  const methodLabel: CashFlowAuditMetrics["methodLabel"] =
    sawIndirect && sawDirect ? "Mixed" : sawDirect && !sawIndirect ? "Direct" : "Indirect";

  return {
    sourceName,
    evaluatedAtIso,
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel: primaryStandard,
      methodLabel,
      periodCount: schedule.length,
      latestOperatingCashFlow: latestCfo,
      latestInvestingCashFlow: latestCfi,
      latestFinancingCashFlow: latestCff,
      latestFreeCashFlow: latestFcf?.reportedFcf ?? latestFcf?.computedFcf,
      latestEndingCash: latestEndCash,
      latestCashConversionRatio: latestConv,
    },
    schedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

function mdCell(s: string): string {
  return s.replace(/[\r\n\t]+/g, " ").replace(/\|/g, "\\|").trim();
}

export function buildCashFlowAuditMemoMarkdown(
  report: CashFlowAuditReport,
  engagement?: EngagementMetadata,
): string {
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot ASC 230 / IAS 7 Cash Flow Statement, Working Capital Bridge & FCF Audit Memo",
    "",
    `- **Client / Source:** ${mdCell(engagement?.clientName ?? report.sourceName)}`,
    `- **Standard / Method:** ${mdCell(report.metrics.standardLabel)} (${report.metrics.methodLabel} Method)`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${mdCell(ccy)} · **Periods:** ${report.metrics.periodCount}`,
  ];
  if (report.metrics.latestOperatingCashFlow !== undefined) {
    lines.push(`- **Latest Operating Cash Flow (CFO):** ${fmtCurrency(report.metrics.latestOperatingCashFlow, ccy)}`);
  }
  if (report.metrics.latestFreeCashFlow !== undefined) {
    lines.push(`- **Latest Free Cash Flow (FCF):** ${fmtCurrency(report.metrics.latestFreeCashFlow, ccy)}`);
  }
  if (report.metrics.latestEndingCash !== undefined) {
    lines.push(`- **Latest Ending Cash & Restricted Cash:** ${fmtCurrency(report.metrics.latestEndingCash, ccy)}`);
  }
  if (report.metrics.latestCashConversionRatio !== undefined) {
    lines.push(`- **Latest Cash Conversion (OCF / Net Income):** ${fmtPct(report.metrics.latestCashConversionRatio)}`);
  }
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push("", "## Audit Checks", "| ID | Period | Check | Expected | Actual | Status |", "| --- | --- | --- | --- | --- | --- |");
  for (const c of report.checks) {
    lines.push(
      `| ${mdCell(c.id)} | ${mdCell(c.period ?? "—")} | ${mdCell(c.title)} | ${mdCell(c.formattedExpected ?? "—")} | ${mdCell(c.formattedActual ?? "—")} | **${c.status}** |`,
    );
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Warnings");
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
  }
  lines.push("", `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload browser & CLI financial verification)._`);
  return lines.join("\n");
}
