/**
 * Crossfoot v4.6.0 — Institutional ASC 410-20 / ASC 420 / ASC 450 / ASC 460 / IAS 37
 * Asset Retirement Obligations (ARO), Restructuring Reserves, Product Warranties &
 * Legal/Loss Contingencies Rollforward, Accretion & Range-Bound Audit Engine!
 *
 * Hardened against Round 36 Staff Red-Team Audit (RT36-01 .. RT36-14):
 *  - RT36-01: Check `ARO_NONCURRENT` BEFORE `ARO_CURRENT` (hyphen word-boundary fix) + negative guards on both!
 *  - RT36-02: Non-negative guards on Legal Reserve/Loss Range/Unaccrued Exposure, ARO Incurred/Accretion/Current/Non-Current, Product Revenue, Warranty Rate `(0%, 100%]`, Unaccrued Exposure validated against `$0` when `endLeg > rangeHi`, and Cookie-Jar watch on negative `Restructuring Charges`!
 *  - RT36-03: Uniform row-level percent normalization (zero per-cell `0.5` cliff + trailing `%` label recognition)!
 *  - RT36-07: Include `ARO Revisions` in accretion mid-period timing band!
 *  - RT36-08: Preserve `sectionHint` across arbitrary descriptive sub-headers (only switch on explicit competing section headers)!
 *  - RT36-10: Recognize `Facility Closure` / `Lease Exit` / `Contract Termination` / `Employee Termination`, sum additive activity lines, and warn on conflicting balance rows!
 *  - RT36-11: Require at least one provision-specific row anchor (no false activation on generic Cash/Balance tables under a title mentioning ARO/Restructuring)!
 *  - RT36-12: Emit warning on duplicate temporal period headers!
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
import { parsePureTemporalPeriod } from "./hedgeAudit.ts";

export type ProvisionCheckKind =
  | "PROV_ARO_ROLLFORWARD_PROOF"
  | "PROV_RESTRUCTURING_ROLLFORWARD_PROOF"
  | "PROV_WARRANTY_ROLLFORWARD_PROOF"
  | "PROV_CONTINGENCY_RANGE_PROOF"
  | "PROV_EVAL_ERROR";

export interface ProvisionCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface ProvisionAuditCheck {
  id: string;
  kind: ProvisionCheckKind;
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
  refs: ProvisionCellRef[];
}

export interface ProvisionPeriodSnapshot {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  // ARO (ASC 410-20)
  begAro?: number;
  aroIncurred?: number;
  aroAccretion?: number;
  aroSettled?: number;
  aroRevisions?: number;
  aroFx?: number;
  endAro?: number;
  aroCurrent?: number;
  aroNonCurrent?: number;
  aroDiscountRatePct?: number;
  // Restructuring (ASC 420)
  begRestruct?: number;
  restructCharges?: number;
  restructPayments?: number;
  restructNonCash?: number;
  restructReversals?: number;
  restructFx?: number;
  endRestruct?: number;
  // Product Warranty (ASC 460-10)
  begWarranty?: number;
  warrantyIssued?: number;
  warrantyRevisions?: number;
  warrantyClaimsPaid?: number;
  warrantyFx?: number;
  endWarranty?: number;
  productRevenue?: number;
  warrantyAccrualRatePct?: number;
  // Legal / Loss Contingencies (ASC 450-20)
  begLegal?: number;
  legalProvision?: number;
  legalSettlements?: number;
  legalReleases?: number;
  legalFx?: number;
  endLegal?: number;
  lossRangeLow?: number;
  lossRangeHigh?: number;
  unaccruedExposure?: number;
  refs: ProvisionCellRef[];
}

export interface ProvisionAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestEndAro?: number;
  latestAroAccretion?: number;
  latestEndRestruct?: number;
  latestEndWarranty?: number;
  latestEndLegal?: number;
  latestLossRangeHigh?: number;
}

export interface ProvisionAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: ProvisionAuditMetrics;
  schedule: ProvisionPeriodSnapshot[];
  checks: ProvisionAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface ProvisionAuditOptions {
  materiality?: number;
}

type ProvSeriesKey =
  | "BEG_ARO"
  | "ARO_INCURRED"
  | "ARO_ACCRETION"
  | "ARO_SETTLED"
  | "ARO_REVISIONS"
  | "ARO_FX"
  | "END_ARO"
  | "ARO_CURRENT"
  | "ARO_NONCURRENT"
  | "ARO_DISCOUNT_RATE"
  | "BEG_RESTRUCT"
  | "RESTRUCT_CHARGES"
  | "RESTRUCT_PAYMENTS"
  | "RESTRUCT_NONCASH"
  | "RESTRUCT_REVERSALS"
  | "RESTRUCT_FX"
  | "END_RESTRUCT"
  | "BEG_WARRANTY"
  | "WARRANTY_ISSUED"
  | "WARRANTY_REVISIONS"
  | "WARRANTY_CLAIMS"
  | "WARRANTY_FX"
  | "END_WARRANTY"
  | "PRODUCT_REVENUE"
  | "WARRANTY_ACCRUAL_RATE"
  | "BEG_LEGAL"
  | "LEGAL_PROVISION"
  | "LEGAL_SETTLEMENTS"
  | "LEGAL_RELEASES"
  | "LEGAL_FX"
  | "END_LEGAL"
  | "LOSS_RANGE_LOW"
  | "LOSS_RANGE_HIGH"
  | "UNACCRUED_EXPOSURE";

type ProvSectionHint = "ARO" | "RESTRUCT" | "WARRANTY" | "LEGAL" | "DEFAULT";

const PCT_KEYS = new Set<ProvSeriesKey>(["ARO_DISCOUNT_RATE", "WARRANTY_ACCRUAL_RATE"]);

const ADDITIVE_ACTIVITY_KEYS = new Set<ProvSeriesKey>([
  "ARO_INCURRED",
  "ARO_SETTLED",
  "ARO_REVISIONS",
  "RESTRUCT_CHARGES",
  "RESTRUCT_PAYMENTS",
  "RESTRUCT_NONCASH",
  "RESTRUCT_REVERSALS",
  "WARRANTY_ISSUED",
  "WARRANTY_REVISIONS",
  "WARRANTY_CLAIMS",
  "LEGAL_PROVISION",
  "LEGAL_SETTLEMENTS",
  "LEGAL_RELEASES",
]);

const BALANCE_CONFLICT_KEYS = new Set<ProvSeriesKey>([
  "BEG_ARO",
  "END_ARO",
  "ARO_CURRENT",
  "ARO_NONCURRENT",
  "BEG_RESTRUCT",
  "END_RESTRUCT",
  "BEG_WARRANTY",
  "END_WARRANTY",
  "BEG_LEGAL",
  "END_LEGAL",
]);

interface ExtractedProvCell {
  value: number;
  rawNumber: number;
  scale: number;
  isPercentFmt: boolean;
  isBpsLabel: boolean;
  hasExplicitPctLabel: boolean;
  label: string;
  ref: ProvisionCellRef;
  extraRefs?: ProvisionCellRef[];
}

const EXCEL_ERROR_RE = /^(?:#[A-Z0-9/]+[!?]|#N\/A|#GETTING_DATA)$/i;

function getNumericFromCell(cell: XlsxCellModel): number | null {
  if (cell.staleCheckStatus === "EVAL_ERROR" || cell.rawType === "error") return null;
  if (cell.evaluatedValue !== undefined) {
    return typeof cell.evaluatedValue === "number" && Number.isFinite(cell.evaluatedValue) ? cell.evaluatedValue : null;
  }
  if (cell.cachedValue !== undefined) {
    return typeof cell.cachedValue === "number" && Number.isFinite(cell.cachedValue) ? cell.cachedValue : null;
  }
  return null;
}

function getStringFromCell(cell: XlsxCellModel): string {
  const v = cell.evaluatedValue ?? cell.cachedValue;
  return typeof v === "string" ? v.trim() : "";
}

function getCellErrorString(cell: XlsxCellModel): string | null {
  if (typeof cell.evaluatedValue === "string" && EXCEL_ERROR_RE.test(cell.evaluatedValue.trim())) {
    return cell.evaluatedValue.trim().toUpperCase();
  }
  if (typeof cell.cachedValue === "string" && EXCEL_ERROR_RE.test(cell.cachedValue.trim())) {
    return cell.cachedValue.trim().toUpperCase();
  }
  if (cell.staleCheckStatus === "EVAL_ERROR" || cell.rawType === "error") {
    if (cell.formula && /^\s*=?\s*NA\s*\(\s*\)\s*$/i.test(cell.formula)) return "#N/A";
    return "#EVAL!";
  }
  return null;
}

function isPercentFormatCode(fmt?: string): boolean {
  if (!fmt) return false;
  return fmt.replace(/"[^"]*"/g, "").replace(/\\./g, "").includes("%");
}

function detectCurrency(text: string): string | null {
  if (/\bEUR\b|€/i.test(text)) return "EUR";
  if (/\bGBP\b|£/i.test(text)) return "GBP";
  if (/\bJPY\b|¥/i.test(text)) return "JPY";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bCAD\b|C\$|CA\$/i.test(text)) return "CAD";
  if (/\bAUD\b|A\$|AU\$/i.test(text)) return "AUD";
  if (/\bUSD\b|\$/i.test(text)) return "USD";
  return null;
}

function detectUnitScaleFromText(text: string): number {
  const l = text.toLowerCase();
  if (/\b(?:in|expressed\s+in|\$|€|£|¥)?\s*billions?\b|\(\s*(?:in\s+)?(?:usd|eur|gbp|cad|aud|chf|jpy|\$|€|£|¥)?\s*(?:in\s+)?bn?\s*\)/i.test(l)) {
    return 1e9;
  }
  if (/\b(?:in|expressed\s+in|\$|€|£|¥)?\s*millions?\b|\(\s*(?:in\s+)?(?:usd|eur|gbp|cad|aud|chf|jpy|\$|€|£|¥)?\s*(?:in\s+)?m(?:m|n)?\s*\)/i.test(l)) {
    return 1e6;
  }
  if (
    /\b(?:in|expressed\s+in|\$|€|£|¥)?\s*thousands?\b|\(\s*(?:in\s+)?(?:usd|eur|gbp|cad|aud|chf|jpy|\$|€|£|¥)?\s*(?:in\s+)?k\s*\)|\(\s*(?:in\s+)?(?:usd|eur|gbp|cad|aud|chf|jpy|\$|€|£|¥)?\s*(?:in\s+)?000s?\s*\)|\bin\s+(?:usd|eur|gbp|cad|aud|chf|jpy|\$|€|£|¥)?\s*000s?\b/i.test(
      l,
    )
  ) {
    return 1e3;
  }
  return 1;
}

function fmtCurrency(val: number, currency: string): string {
  const sym =
    currency === "EUR"
      ? "€"
      : currency === "GBP"
        ? "£"
        : currency === "JPY"
          ? "¥"
          : currency === "CHF"
            ? "CHF "
            : currency === "CAD"
              ? "CA$"
              : currency === "AUD"
                ? "A$"
                : "$";
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}M`;
  if (abs >= 1e3) return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 0, maximumFractionDigits: 2 })}`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function fmtPct(val: number): string {
  return `${(val * 100).toFixed(2)}%`;
}

function escapeMd(s: string): string {
  return s.replace(/[\r\n]+/g, " ").replace(/\|/g, "\\|").replace(/`/g, "'");
}

function detectSectionHint(label: string): ProvSectionHint | null {
  const l = label.trim().toLowerCase();
  if (!l) return null;
  if (/\b(?:asset\s+retirement|decommissioning|reclamation|aro\b|asc\s*410)\b/i.test(l)) return "ARO";
  if (/\b(?:restructuring|severance|exit\s+(?:and|&)\s+disposal|asc\s*420)\b/i.test(l)) return "RESTRUCT";
  if (/\b(?:product\s+warrant(?:y|ies)|warrant(?:y|ies)\s+(?:reserve|liability|rollforward|obligation)|asc\s*460)\b/i.test(l)) {
    return "WARRANTY";
  }
  if (/\b(?:legal|litigation|loss\s+contingenc(?:y|ies)|contingent\s+liabilit(?:y|ies)|asc\s*450)\b/i.test(l)) return "LEGAL";
  return null;
}

function isLikelyPeriodOrEntityHeader(text: string): boolean {
  const t = text.trim();
  if (!t || t.length > 60) return false;
  if (/^(?:line\s*item|description|metric|account|schedule|notes?|ref|unit|basis|standard|category)$/i.test(t)) return false;
  if (parsePureTemporalPeriod(t) !== null) return true;
  if (/^(?:total|consolidated|combined|ytd|ltm|current|prior)$/i.test(t)) return true;
  if (/\b(?:20\d{2}|19\d{2}|fy\d{2,4}|q[1-4]|site|plant|facility|program|matter|case)\b/i.test(t)) return true;
  return false;
}

function isProvisionSpecificRowLabel(rawLabel: string): boolean {
  const l = rawLabel.trim().toLowerCase();
  return /\b(?:aro\b|asset\s+retirement|decommissioning|reclamation|accretion|unwinding\s+of\s+discount|restructuring|severance|facility\s+closure|lease\s+exit|contract\s+termination|employee\s+termination|unused\s+releases?|warrant(?:y|ies)|legal|litigation|loss\s+range|unaccrued\s+reasonably\s+possible|contingenc(?:y|ies)|contingent\s+liabilit)\b/i.test(
    l,
  );
}

function classifyProvLabel(rawLabel: string, sectionHint: ProvSectionHint, sheetContext: ProvSectionHint): ProvSeriesKey | null {
  const l = rawLabel.trim().toLowerCase().replace(/\s+/g, " ");
  if (!l || l.length > 140) return null;
  // RT36-11: Exclude unrelated engines & generic cash balances!
  if (
    /\b(?:goodwill|pbo|pension|opeb|rou\s+asset|lease\s+liability|cecl|allowance\s+for\s+credit|aoci|derivative|hedge|lifo|fifo|inventory|cash\s+balance)\b/i.test(
      l,
    )
  ) {
    return null;
  }

  const effSec = sectionHint !== "DEFAULT" ? sectionHint : sheetContext;

  // 1. Explicit ARO (ASC 410-20)
  const isAroLabel = /\b(?:aro\b|asset\s+retirement|decommissioning|reclamation)\b/i.test(l);
  if (isAroLabel || effSec === "ARO") {
    if (/\b(?:credit[\s-]*adjusted|risk[\s-]*free|discount\s+rate|accretion\s+rate)\b/i.test(l)) return "ARO_DISCOUNT_RATE";
    // RT36-01: Check ARO_NONCURRENT BEFORE ARO_CURRENT (hyphen is a \b word boundary in "non-current"!)
    if (/\b(?:non[\s-]*current\s+(?:portion\s+of\s+)?(?:aro|asset\s+retirement)|long[\s-]*term\s+(?:portion\s+of\s+)?(?:aro|asset\s+retirement))\b/i.test(l)) {
      return "ARO_NONCURRENT";
    }
    if (/(?<!non[\s-]?)\b(?:current\s+(?:portion\s+of\s+)?(?:aro|asset\s+retirement)|short[\s-]*term\s+(?:portion\s+of\s+)?(?:aro|asset\s+retirement))\b/i.test(l)) {
      return "ARO_CURRENT";
    }
    if (/\b(?:beginning|opening)\b/i.test(l) && (isAroLabel || /\b(?:balance|liability|obligation|provision)\b/i.test(l))) return "BEG_ARO";
    if (/\b(?:ending|closing)\b/i.test(l) && (isAroLabel || /\b(?:balance|liability|obligation|provision)\b/i.test(l))) return "END_ARO";
    if (/\b(?:accretion|unwinding\s+of\s+discount)\b/i.test(l)) return "ARO_ACCRETION";
    if (/\b(?:incurred|additions?|new\s+(?:obligations?|liabilities?))\b/i.test(l)) return "ARO_INCURRED";
    if (/\b(?:settled|settlements?|payments?|disposals?|derecognized)\b/i.test(l)) return "ARO_SETTLED";
    if (/\b(?:revisions?|changes?\s+in\s+estimates?|remeasurement)\b/i.test(l)) return "ARO_REVISIONS";
    if (/\b(?:fx|foreign\s+(?:currency|exchange)|translation)\b/i.test(l)) return "ARO_FX";
  }

  // 2. Explicit Restructuring (ASC 420) — RT36-10: recognize facility closure, lease exit, contract/employee termination!
  const isRestructLabel = /\b(?:restructuring|severance|exit\s+(?:cost|reserve|liability)|facility\s+closure|lease\s+exit|contract\s+termination|employee\s+termination)\b/i.test(l);
  if (isRestructLabel || effSec === "RESTRUCT") {
    if (/\b(?:beginning|opening)\b/i.test(l) && (isRestructLabel || /\b(?:balance|reserve|liability|accrual|provision)\b/i.test(l))) {
      return "BEG_RESTRUCT";
    }
    if (/\b(?:ending|closing)\b/i.test(l) && (isRestructLabel || /\b(?:balance|reserve|liability|accrual|provision)\b/i.test(l))) {
      return "END_RESTRUCT";
    }
    if (/\b(?:reversals?|unused\s+(?:releases?|reserves?)|releases?\s+to\s+(?:income|p&l|earnings)|adjustments?\s+to\s+prior)\b/i.test(l)) {
      return "RESTRUCT_REVERSALS";
    }
    if (/\b(?:non[\s-]*cash|asset\s+write[\s-]*offs?|impairment\s+utilization)\b/i.test(l)) return "RESTRUCT_NONCASH";
    if (/\b(?:cash\s+payments?|payments?|settled|settlements?|utilization)\b/i.test(l)) return "RESTRUCT_PAYMENTS";
    if (/\b(?:charges?|provisions?|additions?|accruals?|incurred|facility\s+closure|lease\s+exit|contract\s+termination|employee\s+termination|severance\s+costs?)\b/i.test(l)) {
      return "RESTRUCT_CHARGES";
    }
    if (/\b(?:fx|foreign\s+(?:currency|exchange)|translation)\b/i.test(l)) return "RESTRUCT_FX";
  }

  // 3. Explicit Product Warranty (ASC 460-10)
  const isWarrLabel = /\bwarrant(?:y|ies)\b/i.test(l);
  if (isWarrLabel || effSec === "WARRANTY") {
    if (/\bwarrant(?:y|ies)\s+(?:accrual\s+)?rate\b|\baccrual\s+rate\b/i.test(l)) return "WARRANTY_ACCRUAL_RATE";
    if (/\b(?:product\s+(?:revenue|sales)|warranted\s+(?:revenue|sales))\b/i.test(l)) return "PRODUCT_REVENUE";
    if (/\b(?:beginning|opening)\b/i.test(l) && (isWarrLabel || /\b(?:balance|reserve|liability|accrual|provision)\b/i.test(l))) {
      return "BEG_WARRANTY";
    }
    if (/\b(?:ending|closing)\b/i.test(l) && (isWarrLabel || /\b(?:balance|reserve|liability|accrual|provision)\b/i.test(l))) {
      return "END_WARRANTY";
    }
    if (/\b(?:claims?\s+paid|settlements?|payments?|utilization|costs?\s+incurred)\b/i.test(l)) return "WARRANTY_CLAIMS";
    if (/\b(?:pre[\s-]*existing|changes?\s+in\s+estimates?|revisions?)\b/i.test(l)) return "WARRANTY_REVISIONS";
    if (/\b(?:new\s+warrant(?:y|ies)|warrant(?:y|ies)\s+issued|provisions?|accruals?|additions?)\b/i.test(l)) return "WARRANTY_ISSUED";
    if (/\b(?:fx|foreign\s+(?:currency|exchange)|translation)\b/i.test(l)) return "WARRANTY_FX";
  }

  // 4. Legal & Loss Contingencies (ASC 450-20)
  const isLegalLabel = /\b(?:legal|litigation|contingenc(?:y|ies)|contingent\s+liabilit|loss\s+range|probable\s+loss|reasonably\s+possible)\b/i.test(l);
  if (isLegalLabel || effSec === "LEGAL") {
    if (/\b(?:unaccrued|excess\s+reasonably\s+possible|reasonably\s+possible\s+(?:in\s+excess|exposure\s+above))\b/i.test(l)) {
      return "UNACCRUED_EXPOSURE";
    }
    if (/\b(?:loss\s+range\s+(?:low|min|minimum)|minimum\s+(?:estimated\s+)?(?:probable\s+)?loss|range\s+of\s+loss\s*\(?low|min\)?)\b/i.test(l)) {
      return "LOSS_RANGE_LOW";
    }
    if (/\b(?:loss\s+range\s+(?:high|max|maximum)|maximum\s+(?:reasonably\s+possible\s+)?loss|upper\s+bound\s+of\s+(?:loss|range)|range\s+of\s+loss\s*\(?high|max\)?)\b/i.test(l)) {
      return "LOSS_RANGE_HIGH";
    }
    if (/\b(?:beginning|opening)\b/i.test(l) && (isLegalLabel || /\b(?:balance|reserve|liability|accrual|provision)\b/i.test(l))) {
      return "BEG_LEGAL";
    }
    if (/\b(?:ending|closing|accrued\s+(?:legal|litigation|loss\s+contingency))\b/i.test(l)) {
      return "END_LEGAL";
    }
    if (/\b(?:releases?|reversals?|unused)\b/i.test(l)) return "LEGAL_RELEASES";
    if (/\b(?:settlements?|payments?|claims?\s+paid)\b/i.test(l)) return "LEGAL_SETTLEMENTS";
    if (/\b(?:provisions?|charges?|additions?|accruals?)\b/i.test(l)) return "LEGAL_PROVISION";
    if (/\b(?:fx|foreign\s+(?:currency|exchange)|translation)\b/i.test(l)) return "LEGAL_FX";
  }

  return null;
}

// RT36-03: Uniform row-level rate normalization (NEVER a per-cell 0.5 cliff!)
function normalizeRateValue(cell: ExtractedProvCell, rowMaxAbsUnformatted: number, rowHasExplicitPctLabel: boolean): number {
  if (cell.isPercentFmt) return cell.rawNumber;
  if (cell.isBpsLabel) return cell.rawNumber / 10_000;
  if (rowHasExplicitPctLabel || rowMaxAbsUnformatted >= 1.0) return cell.rawNumber / 100;
  return cell.rawNumber;
}

function extractSheetProvisionData(
  sheet: XlsxSheetModel,
  wbCurrency: string,
  wbScale: number,
): {
  sheetCurrency: string;
  sheetScale: number;
  standardLabel: string;
  periods: Array<{ col: number; label: string }>;
  seriesByCol: Map<number, Map<ProvSeriesKey, ExtractedProvCell>>;
  rowMaxAbsUnformattedByKey: Map<ProvSeriesKey, number>;
  rowHasPctLabelByKey: Map<ProvSeriesKey, boolean>;
  errorCellsByCol: Map<number, Map<ProvSeriesKey, { errCode: string; label: string; ref: ProvisionCellRef }>>;
  balanceConflicts: Array<{ period: string; labelA: string; valA: number; labelB: string; valB: number; refA: ProvisionCellRef; refB: ProvisionCellRef }>;
  hasAnchorSignal: boolean;
  signalCount: number;
} {
  let maxRow = 0;
  let maxCol = 0;
  const grid = new Map<string, XlsxCellModel>();
  let bannerText = sheet.name + " ";

  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    grid.set(`${cell.row}:${cell.col}`, cell);
    if (cell.row <= 4) {
      const s = getStringFromCell(cell);
      if (s) bannerText += s + " ";
    }
  }

  const sheetCurrency = detectCurrency(bannerText) ?? wbCurrency;
  const detScale = detectUnitScaleFromText(bannerText);
  const sheetScale = detScale !== 1 ? detScale : wbScale;

  const mentionsIas37 = /\bias\s*37\b/i.test(bannerText);
  const mentionsAsc = /\basc\s*(?:410|420|450|460)\b/i.test(bannerText);
  const standardLabel =
    mentionsIas37 && !mentionsAsc ? "IAS 37" : mentionsAsc && !mentionsIas37 ? "ASC 410 / 420 / 450" : "ASC 410/450 / IAS 37";

  const sheetContext = detectSectionHint(bannerText) ?? "DEFAULT";

  let headerRow = -1;
  let periods: Array<{ col: number; label: string }> = [];
  for (let r = 1; r <= Math.min(maxRow, 15); r++) {
    const rowPeriods: Array<{ col: number; label: string }> = [];
    for (let c = 2; c <= Math.min(maxCol, 40); c++) {
      const cell = grid.get(`${r}:${c}`);
      if (!cell) continue;
      const num = getNumericFromCell(cell);
      const str = getStringFromCell(cell);
      if (num !== null && Number.isInteger(num) && num >= 1990 && num <= 2099 && !str) {
        rowPeriods.push({ col: c, label: `FY ${num}` });
      } else if (str && isLikelyPeriodOrEntityHeader(str)) {
        rowPeriods.push({ col: c, label: str });
      }
    }
    if (rowPeriods.length > periods.length) {
      periods = rowPeriods;
      headerRow = r;
    }
  }

  if (periods.length === 0) {
    const colCounts = new Map<number, number>();
    for (let r = 1; r <= Math.min(maxRow, 200); r++) {
      const c1 = grid.get(`${r}:1`);
      if (!c1 || !getStringFromCell(c1)) continue;
      for (let c = 2; c <= Math.min(maxCol, 20); c++) {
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
    if (bestCol >= 2 && bestCnt >= 2) {
      const hc = grid.get(`1:${bestCol}`) ?? grid.get(`2:${bestCol}`);
      periods = [{ col: bestCol, label: (hc ? getStringFromCell(hc) : "") || "Current Period" }];
      headerRow = 1;
    }
  }

  const seriesByCol = new Map<number, Map<ProvSeriesKey, ExtractedProvCell>>();
  const errorCellsByCol = new Map<number, Map<ProvSeriesKey, { errCode: string; label: string; ref: ProvisionCellRef }>>();
  const rowMaxAbsUnformattedByKey = new Map<ProvSeriesKey, number>();
  const rowHasPctLabelByKey = new Map<ProvSeriesKey, boolean>();
  const balanceConflicts: Array<{
    period: string;
    labelA: string;
    valA: number;
    labelB: string;
    valB: number;
    refA: ProvisionCellRef;
    refB: ProvisionCellRef;
  }> = [];
  const matchedKeys = new Set<ProvSeriesKey>();
  let sectionHint: ProvSectionHint = sheetContext;
  // RT36-11: Require at least one explicitly provision-specific row label before activating!
  let hasExplicitProvisionRowAnchor = false;

  for (let r = Math.max(1, headerRow + 1); r <= Math.min(maxRow, 400); r++) {
    const c1 = grid.get(`${r}:1`);
    const label = c1 ? getStringFromCell(c1) : "";
    if (!label) continue;

    const hasNumeric = periods.some((p) => {
      const cell = grid.get(`${r}:${p.col}`);
      return cell && (getNumericFromCell(cell) !== null || getCellErrorString(cell) !== null);
    });
    const sec = detectSectionHint(label);
    if (sec && !hasNumeric) {
      sectionHint = sec;
      continue;
    }

    const key = classifyProvLabel(label, sectionHint, sheetContext);
    if (!key) {
      // RT36-08: Do NOT reset sectionHint on arbitrary descriptive sub-headers (e.g. "North America Program:")!
      continue;
    }

    if (isProvisionSpecificRowLabel(label)) {
      hasExplicitProvisionRowAnchor = true;
    }

    const rowSc = detectUnitScaleFromText(label);
    const effSc = rowSc !== 1 ? rowSc : sheetScale;
    const isBpsLabel = /\b(?:bps|basis\s+points?)\b/i.test(label);
    // RT36-03: Recognize trailing `%` without parens (excluding `% of`)!
    const hasExplicitPctLabel = !/%\s*of\b/i.test(label) && (/\(%\)|\b(?:percent|pct)\b|%\s*$/i.test(label));
    if (PCT_KEYS.has(key) && hasExplicitPctLabel) {
      rowHasPctLabelByKey.set(key, true);
    }

    for (const p of periods) {
      const cell = grid.get(`${r}:${p.col}`);
      if (!cell) continue;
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
      const pctFmt = isPercentFormatCode(cell.numFmt);
      const val = PCT_KEYS.has(key) ? num : num * effSc;

      if (PCT_KEYS.has(key) && !pctFmt && !isBpsLabel) {
        const prev = rowMaxAbsUnformattedByKey.get(key) ?? 0;
        if (Math.abs(num) > prev) rowMaxAbsUnformattedByKey.set(key, Math.abs(num));
      }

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
          scale: PCT_KEYS.has(key) ? 1 : effSc,
          isPercentFmt: pctFmt,
          isBpsLabel,
          hasExplicitPctLabel,
          label,
          ref: { sheet: sheet.name, address: cell.address, label },
        });
        matchedKeys.add(key);
      } else if (ADDITIVE_ACTIVITY_KEYS.has(key)) {
        // RT36-10: Sum additive activity lines (e.g. Severance + Facility Closure + Lease Exit Charges)!
        existing.value += val;
        existing.rawNumber += num;
        existing.extraRefs = [...(existing.extraRefs ?? []), { sheet: sheet.name, address: cell.address, label }];
      } else if (BALANCE_CONFLICT_KEYS.has(key) && Math.abs(existing.value - val) > Math.max(1, effSc * 0.01)) {
        // RT36-10: Surface conflicting balance rows (e.g. "Ending Legal Reserve" = 60 vs "Accrued Legal Reserve" = 99)!
        balanceConflicts.push({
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

  return {
    sheetCurrency,
    sheetScale,
    standardLabel,
    periods,
    seriesByCol,
    rowMaxAbsUnformattedByKey,
    rowHasPctLabelByKey,
    errorCellsByCol,
    balanceConflicts,
    hasAnchorSignal: hasExplicitProvisionRowAnchor,
    signalCount: matchedKeys.size,
  };
}

function outflowImpact(cell?: ExtractedProvCell): number {
  if (!cell) return 0;
  return cell.value > 0 ? -cell.value : cell.value;
}

function allCellRefs(cell?: ExtractedProvCell): ProvisionCellRef[] {
  if (!cell) return [];
  return [cell.ref, ...(cell.extraRefs ?? [])];
}

/**
 * Run institutional ASC 410-20 / ASC 420 / ASC 450 / ASC 460 / IAS 37 Provisions, ARO, Restructuring, Warranty & Contingencies Audit.
 */
export function runProvisionAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: ProvisionAuditOptions = {},
): ProvisionAuditReport {
  const evaluatedAtIso = new Date().toISOString();
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "unknown";
  const hasExplicitMateriality =
    typeof options.materiality === "number" && Number.isFinite(options.materiality) && options.materiality >= 0;
  const materiality = hasExplicitMateriality ? options.materiality! : 1;

  if (!input.xlsxModel || input.xlsxModel.sheets.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      currency: "USD",
      overallStatus: "INCOMPLETE",
      metrics: { standardLabel: "ASC 410/450 / IAS 37", periodCount: 0 },
      schedule: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["Load an Excel (.xlsx/.csv) ASC 410/420/450/460 or IAS 37 ARO, restructuring, warranty, or contingency workbook."],
    };
  }

  const wb = input.xlsxModel;
  let wbCurrency = "USD";
  let wbCurrencyFound = false;
  let wbScale = 1;
  for (const sh of wb.sheets) {
    const sample: string[] = [sh.name];
    for (const c of sh.cells.values()) {
      if (c.row <= 4) {
        const s = getStringFromCell(c);
        if (s) sample.push(s);
      }
    }
    const txt = sample.join(" ");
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

  const checks: ProvisionAuditCheck[] = [];
  const warnings: string[] = [];
  const schedule: ProvisionPeriodSnapshot[] = [];
  let checkSeq = 0;

  const pushCheck = (c: Omit<ProvisionAuditCheck, "id">) => {
    checkSeq += 1;
    checks.push({ id: `PRV-${checkSeq}`, ...c });
  };

  let primaryCurrency: string | null = null;
  const seenCurrencies = new Set<string>();
  let primaryStandard = "ASC 410/450 / IAS 37";
  let anySheetMatched = false;

  for (const sheet of wb.sheets) {
    if (/^_Crossfoot_/i.test(sheet.name)) continue;
    const ext = extractSheetProvisionData(sheet, wbCurrency, wbScale);
    if (!ext.hasAnchorSignal || ext.signalCount < 2) continue;

    anySheetMatched = true;
    if (primaryCurrency === null) primaryCurrency = ext.sheetCurrency;
    seenCurrencies.add(ext.sheetCurrency);
    if (primaryStandard === "ASC 410/450 / IAS 37" && ext.standardLabel !== "ASC 410/450 / IAS 37") {
      primaryStandard = ext.standardLabel;
    }

    const ccy = ext.sheetCurrency;
    const moneyTol = hasExplicitMateriality
      ? Math.max(materiality, 1e-6 * ext.sheetScale)
      : Math.max(1, ext.sheetScale * 0.01);

    const aroRateMax = ext.rowMaxAbsUnformattedByKey.get("ARO_DISCOUNT_RATE") ?? 0;
    const aroRateHasPct = ext.rowHasPctLabelByKey.get("ARO_DISCOUNT_RATE") ?? false;
    const warrRateMax = ext.rowMaxAbsUnformattedByKey.get("WARRANTY_ACCRUAL_RATE") ?? 0;
    const warrRateHasPct = ext.rowHasPctLabelByKey.get("WARRANTY_ACCRUAL_RATE") ?? false;

    // RT36-10: Surface conflicting balance lines as explicit WARNING checks!
    for (const conf of ext.balanceConflicts) {
      pushCheck({
        kind: "PROV_CONTINGENCY_RANGE_PROOF",
        sheet: sheet.name,
        period: conf.period,
        title: `Conflicting Balance Lines on "${conf.labelA}" vs "${conf.labelB}" (${conf.period})`,
        status: "WARNING",
        severity: "AMBER",
        expectedValue: conf.valA,
        actualValue: conf.valB,
        formattedExpected: fmtCurrency(conf.valA, ccy),
        formattedActual: fmtCurrency(conf.valB, ccy),
        detail: `"${conf.labelA}" (${fmtCurrency(conf.valA, ccy)}) conflicts with "${conf.labelB}" (${fmtCurrency(conf.valB, ccy)}) in ${conf.period}; reconcile duplicate reserve balances.`,
        refs: [conf.refA, conf.refB],
      });
    }

    const timeline: Array<{
      period: string;
      parsed: NonNullable<ReturnType<typeof parsePureTemporalPeriod>>;
      begAro?: ExtractedProvCell;
      endAro?: ExtractedProvCell;
      begRestruct?: ExtractedProvCell;
      endRestruct?: ExtractedProvCell;
      begWarranty?: ExtractedProvCell;
      endWarranty?: ExtractedProvCell;
      begLegal?: ExtractedProvCell;
      endLegal?: ExtractedProvCell;
    }> = [];
    const seenTemporalKeys = new Set<string>();

    for (const pInfo of ext.periods) {
      const col = pInfo.col;
      const period = pInfo.label;
      const m = ext.seriesByCol.get(col) ?? new Map<ProvSeriesKey, ExtractedProvCell>();
      const errs = ext.errorCellsByCol.get(col) ?? new Map<ProvSeriesKey, { errCode: string; label: string; ref: ProvisionCellRef }>();
      if (m.size === 0 && errs.size === 0) continue;

      for (const [, eInfo] of errs.entries()) {
        pushCheck({
          kind: "PROV_EVAL_ERROR",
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

      const hasErr = (...keys: ProvSeriesKey[]) => keys.some((k) => errs.has(k));
      const aroRateCell = m.get("ARO_DISCOUNT_RATE");
      const aroRateNorm = aroRateCell ? normalizeRateValue(aroRateCell, aroRateMax, aroRateHasPct) : undefined;
      const warrRateCell = m.get("WARRANTY_ACCRUAL_RATE");
      const warrRateNorm = warrRateCell ? normalizeRateValue(warrRateCell, warrRateMax, warrRateHasPct) : undefined;

      const snapRefs: ProvisionCellRef[] = [];
      for (const v of m.values()) snapRefs.push(...allCellRefs(v));

      schedule.push({
        sheet: sheet.name,
        currency: ccy,
        period,
        periodIndex: schedule.length,
        begAro: m.get("BEG_ARO")?.value,
        aroIncurred: m.get("ARO_INCURRED")?.value,
        aroAccretion: m.get("ARO_ACCRETION")?.value,
        aroSettled: m.get("ARO_SETTLED")?.value,
        aroRevisions: m.get("ARO_REVISIONS")?.value,
        aroFx: m.get("ARO_FX")?.value,
        endAro: m.get("END_ARO")?.value,
        aroCurrent: m.get("ARO_CURRENT")?.value,
        aroNonCurrent: m.get("ARO_NONCURRENT")?.value,
        aroDiscountRatePct: aroRateNorm,
        begRestruct: m.get("BEG_RESTRUCT")?.value,
        restructCharges: m.get("RESTRUCT_CHARGES")?.value,
        restructPayments: m.get("RESTRUCT_PAYMENTS")?.value,
        restructNonCash: m.get("RESTRUCT_NONCASH")?.value,
        restructReversals: m.get("RESTRUCT_REVERSALS")?.value,
        restructFx: m.get("RESTRUCT_FX")?.value,
        endRestruct: m.get("END_RESTRUCT")?.value,
        begWarranty: m.get("BEG_WARRANTY")?.value,
        warrantyIssued: m.get("WARRANTY_ISSUED")?.value,
        warrantyRevisions: m.get("WARRANTY_REVISIONS")?.value,
        warrantyClaimsPaid: m.get("WARRANTY_CLAIMS")?.value,
        warrantyFx: m.get("WARRANTY_FX")?.value,
        endWarranty: m.get("END_WARRANTY")?.value,
        productRevenue: m.get("PRODUCT_REVENUE")?.value,
        warrantyAccrualRatePct: warrRateNorm,
        begLegal: m.get("BEG_LEGAL")?.value,
        legalProvision: m.get("LEGAL_PROVISION")?.value,
        legalSettlements: m.get("LEGAL_SETTLEMENTS")?.value,
        legalReleases: m.get("LEGAL_RELEASES")?.value,
        legalFx: m.get("LEGAL_FX")?.value,
        endLegal: m.get("END_LEGAL")?.value,
        lossRangeLow: m.get("LOSS_RANGE_LOW")?.value,
        lossRangeHigh: m.get("LOSS_RANGE_HIGH")?.value,
        unaccruedExposure: m.get("UNACCRUED_EXPOSURE")?.value,
        refs: snapRefs,
      });

      const parsedP = parsePureTemporalPeriod(period);
      if (parsedP) {
        const tk = `${parsedP.granularity}:${parsedP.seq}`;
        if (seenTemporalKeys.has(tk)) {
          // RT36-12: Warn explicitly on duplicate temporal period columns on the same sheet!
          warnings.push(`Duplicate temporal period header "${period}" detected on sheet "${sheet.name}"; carryforward continuity verified on the first occurrence.`);
        } else {
          seenTemporalKeys.add(tk);
          timeline.push({
            period,
            parsed: parsedP,
            begAro: m.get("BEG_ARO"),
            endAro: m.get("END_ARO"),
            begRestruct: m.get("BEG_RESTRUCT"),
            endRestruct: m.get("END_RESTRUCT"),
            begWarranty: m.get("BEG_WARRANTY"),
            endWarranty: m.get("END_WARRANTY"),
            begLegal: m.get("BEG_LEGAL"),
            endLegal: m.get("END_LEGAL"),
          });
        }
      }

      // ── CHECK 1: ASC 410-20 / IAS 37 Asset Retirement Obligation (ARO) ──
      const begAro = m.get("BEG_ARO");
      const aroInc = m.get("ARO_INCURRED");
      const aroAcc = m.get("ARO_ACCRETION");
      const aroSet = m.get("ARO_SETTLED");
      const aroRev = m.get("ARO_REVISIONS");
      const aroFx = m.get("ARO_FX");
      const endAro = m.get("END_ARO");
      if (!hasErr("BEG_ARO", "ARO_INCURRED", "ARO_ACCRETION", "ARO_SETTLED", "ARO_REVISIONS", "ARO_FX", "END_ARO")) {
        // RT36-02: Non-negative guards for ARO Incurred & Accretion Expense!
        if (aroInc && aroInc.value < -moneyTol) {
          pushCheck({
            kind: "PROV_ARO_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative ARO Liabilities Incurred (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: aroInc.value,
            formattedExpected: ">= $0.00",
            formattedActual: fmtCurrency(aroInc.value, ccy),
            detail: `ARO Liabilities Incurred (${fmtCurrency(aroInc.value, ccy)}) cannot be negative; record downward estimate changes on Revisions.`,
            refs: allCellRefs(aroInc),
          });
        }
        if (aroAcc && aroAcc.value < -moneyTol) {
          pushCheck({
            kind: "PROV_ARO_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative ARO Accretion Expense (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: aroAcc.value,
            formattedExpected: ">= $0.00",
            formattedActual: fmtCurrency(aroAcc.value, ccy),
            detail: `ARO Accretion Expense (${fmtCurrency(aroAcc.value, ccy)}) represents unwinding of discount and must be non-negative.`,
            refs: allCellRefs(aroAcc),
          });
        }
        if (begAro && endAro && (aroInc || aroAcc || aroSet || aroRev || aroFx)) {
          const expEnd =
            begAro.value +
            (aroInc?.value ?? 0) +
            (aroAcc?.value ?? 0) +
            outflowImpact(aroSet) +
            (aroRev?.value ?? 0) +
            (aroFx?.value ?? 0);
          const diff = Math.abs(endAro.value - expEnd);
          const refs = [
            ...allCellRefs(begAro),
            ...allCellRefs(aroInc),
            ...allCellRefs(aroAcc),
            ...allCellRefs(aroSet),
            ...allCellRefs(aroRev),
            ...allCellRefs(aroFx),
            ...allCellRefs(endAro),
          ];
          pushCheck({
            kind: "PROV_ARO_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title:
              diff <= moneyTol
                ? `ASC 410-20 Asset Retirement Obligation (ARO) Rollforward (${period})`
                : `ASC 410-20 ARO Rollforward Break (${period})`,
            status: diff <= moneyTol ? "PASS" : "FAIL",
            severity: diff <= moneyTol ? "GREEN" : "RED",
            expectedValue: expEnd,
            actualValue: endAro.value,
            formattedExpected: fmtCurrency(expEnd, ccy),
            formattedActual: fmtCurrency(endAro.value, ccy),
            detail:
              diff <= moneyTol
                ? `Beg ARO (${fmtCurrency(begAro.value, ccy)}) + Activity ties to Ending ARO (${fmtCurrency(endAro.value, ccy)}).`
                : `Expected Ending ARO ${fmtCurrency(expEnd, ccy)}, but schedule reports ${fmtCurrency(endAro.value, ccy)} (variance ${fmtCurrency(diff, ccy)}).`,
            refs,
          });
        }
        if (endAro && endAro.value < -moneyTol) {
          pushCheck({
            kind: "PROV_ARO_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative Ending ARO Liability (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: endAro.value,
            formattedExpected: ">= $0.00",
            formattedActual: fmtCurrency(endAro.value, ccy),
            detail: `Ending ARO liability (${fmtCurrency(endAro.value, ccy)}) cannot be negative.`,
            refs: [endAro.ref],
          });
        }
      }

      // ARO Accretion Rate Proof (RT36-07: include ARO Revisions in mid-period band!)
      if (!hasErr("BEG_ARO", "ARO_ACCRETION", "ARO_DISCOUNT_RATE") && begAro && aroAcc && aroRateCell && aroRateNorm !== undefined) {
        if (aroRateNorm <= 0 || aroRateNorm > 0.35) {
          pushCheck({
            kind: "PROV_ARO_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: `Invalid ARO Credit-Adjusted Risk-Free Rate (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0.06,
            actualValue: aroRateNorm,
            formattedExpected: "(0%, 35%]",
            formattedActual: fmtPct(aroRateNorm),
            detail: `ARO discount rate ${fmtPct(aroRateNorm)} is outside plausible institutional bounds (0%, 35%].`,
            refs: [aroRateCell.ref],
          });
        } else if (begAro.value > moneyTol && aroAcc.value >= -moneyTol) {
          const expAccBeg = begAro.value * aroRateNorm;
          const midBal = begAro.value + 0.5 * ((aroInc?.value ?? 0) + outflowImpact(aroSet) + (aroRev?.value ?? 0));
          const expAccMid = Math.max(0, midBal) * aroRateNorm;
          const lo = Math.min(expAccBeg, expAccMid) - moneyTol;
          const hi = Math.max(expAccBeg, expAccMid) + moneyTol;
          const inExactBand = aroAcc.value >= lo && aroAcc.value <= hi;
          const pctDrift = Math.abs(aroAcc.value - expAccBeg) / Math.max(1e-9, expAccBeg);
          const refs = [begAro.ref, aroRateCell.ref, aroAcc.ref];
          if (inExactBand || pctDrift <= 0.05) {
            pushCheck({
              kind: "PROV_ARO_ROLLFORWARD_PROOF",
              sheet: sheet.name,
              period,
              title: `ASC 410-20 ARO Accretion Expense Rate Proof (${period})`,
              status: "PASS",
              severity: "GREEN",
              expectedValue: expAccBeg,
              actualValue: aroAcc.value,
              formattedExpected: fmtCurrency(expAccBeg, ccy),
              formattedActual: fmtCurrency(aroAcc.value, ccy),
              detail: `Accretion expense (${fmtCurrency(aroAcc.value, ccy)}) aligns with ARO base × Discount Rate (${fmtPct(aroRateNorm)}).`,
              refs,
            });
          } else if (pctDrift <= 0.2) {
            pushCheck({
              kind: "PROV_ARO_ROLLFORWARD_PROOF",
              sheet: sheet.name,
              period,
              title: `ARO Accretion Expense Timing Drift Watch (${period})`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: expAccBeg,
              actualValue: aroAcc.value,
              formattedExpected: fmtCurrency(expAccBeg, ccy),
              formattedActual: fmtCurrency(aroAcc.value, ccy),
              detail: `Accretion expense (${fmtCurrency(aroAcc.value, ccy)}) diverges ${(pctDrift * 100).toFixed(1)}% from Beg ARO × Rate (${fmtCurrency(expAccBeg, ccy)}); confirm intra-period layer timing or revision dates.`,
              refs,
            });
          } else {
            pushCheck({
              kind: "PROV_ARO_ROLLFORWARD_PROOF",
              sheet: sheet.name,
              period,
              title: `ASC 410-20 ARO Accretion Expense Calculation Break (${period})`,
              status: "FAIL",
              severity: "RED",
              expectedValue: expAccBeg,
              actualValue: aroAcc.value,
              formattedExpected: fmtCurrency(expAccBeg, ccy),
              formattedActual: fmtCurrency(aroAcc.value, ccy),
              detail: `Accretion expense (${fmtCurrency(aroAcc.value, ccy)}) diverges ${(pctDrift * 100).toFixed(1)}% from Beg ARO × Credit-Adjusted Rate (${fmtCurrency(expAccBeg, ccy)}).`,
              refs,
            });
          }
        }
      }

      // Current + Non-Current ARO Split Proof + RT36-01/02 negative guards!
      const aroCurr = m.get("ARO_CURRENT");
      const aroNonCurr = m.get("ARO_NONCURRENT");
      if (!hasErr("ARO_CURRENT", "ARO_NONCURRENT", "END_ARO")) {
        if (aroCurr && aroCurr.value < -moneyTol) {
          pushCheck({
            kind: "PROV_ARO_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative Current ARO Portion (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: aroCurr.value,
            formattedExpected: ">= $0.00",
            formattedActual: fmtCurrency(aroCurr.value, ccy),
            detail: `Current portion of ARO (${fmtCurrency(aroCurr.value, ccy)}) cannot be negative.`,
            refs: [aroCurr.ref],
          });
        }
        if (aroNonCurr && aroNonCurr.value < -moneyTol) {
          pushCheck({
            kind: "PROV_ARO_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative Non-Current ARO Portion (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: aroNonCurr.value,
            formattedExpected: ">= $0.00",
            formattedActual: fmtCurrency(aroNonCurr.value, ccy),
            detail: `Non-current portion of ARO (${fmtCurrency(aroNonCurr.value, ccy)}) cannot be negative.`,
            refs: [aroNonCurr.ref],
          });
        }
        if (aroCurr && aroNonCurr && endAro) {
          const sumSplit = aroCurr.value + aroNonCurr.value;
          const diff = Math.abs(endAro.value - sumSplit);
          pushCheck({
            kind: "PROV_ARO_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: diff <= moneyTol ? `ARO Current / Non-Current Balance Sheet Split (${period})` : `ARO Current / Non-Current Split Break (${period})`,
            status: diff <= moneyTol ? "PASS" : "FAIL",
            severity: diff <= moneyTol ? "GREEN" : "RED",
            expectedValue: sumSplit,
            actualValue: endAro.value,
            formattedExpected: fmtCurrency(sumSplit, ccy),
            formattedActual: fmtCurrency(endAro.value, ccy),
            detail:
              diff <= moneyTol
                ? `Current ARO (${fmtCurrency(aroCurr.value, ccy)}) + Non-Current ARO (${fmtCurrency(aroNonCurr.value, ccy)}) ties to Ending ARO (${fmtCurrency(endAro.value, ccy)}).`
                : `Current + Non-Current ARO (${fmtCurrency(sumSplit, ccy)}) diverges from Ending ARO (${fmtCurrency(endAro.value, ccy)}) by ${fmtCurrency(diff, ccy)}.`,
            refs: [aroCurr.ref, aroNonCurr.ref, endAro.ref],
          });
        }
      }

      // ── CHECK 2: ASC 420 / IAS 37 Restructuring Reserve Rollforward & Cookie-Jar Watch ──
      const begRestr = m.get("BEG_RESTRUCT");
      const restrChg = m.get("RESTRUCT_CHARGES");
      const restrPay = m.get("RESTRUCT_PAYMENTS");
      const restrNc = m.get("RESTRUCT_NONCASH");
      const restrRev = m.get("RESTRUCT_REVERSALS");
      const restrFx = m.get("RESTRUCT_FX");
      const endRestr = m.get("END_RESTRUCT");
      if (!hasErr("BEG_RESTRUCT", "RESTRUCT_CHARGES", "RESTRUCT_PAYMENTS", "RESTRUCT_NONCASH", "RESTRUCT_REVERSALS", "RESTRUCT_FX", "END_RESTRUCT")) {
        if (begRestr && endRestr && (restrChg || restrPay || restrNc || restrRev || restrFx)) {
          const expEnd =
            begRestr.value +
            (restrChg?.value ?? 0) +
            outflowImpact(restrPay) +
            outflowImpact(restrNc) +
            outflowImpact(restrRev) +
            (restrFx?.value ?? 0);
          const diff = Math.abs(endRestr.value - expEnd);
          const refs = [
            ...allCellRefs(begRestr),
            ...allCellRefs(restrChg),
            ...allCellRefs(restrPay),
            ...allCellRefs(restrNc),
            ...allCellRefs(restrRev),
            ...allCellRefs(restrFx),
            ...allCellRefs(endRestr),
          ];
          pushCheck({
            kind: "PROV_RESTRUCTURING_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title:
              diff <= moneyTol
                ? `ASC 420 Restructuring Reserve Rollforward (${period})`
                : `ASC 420 Restructuring Reserve Rollforward Break (${period})`,
            status: diff <= moneyTol ? "PASS" : "FAIL",
            severity: diff <= moneyTol ? "GREEN" : "RED",
            expectedValue: expEnd,
            actualValue: endRestr.value,
            formattedExpected: fmtCurrency(expEnd, ccy),
            formattedActual: fmtCurrency(endRestr.value, ccy),
            detail:
              diff <= moneyTol
                ? `Beg Restructuring Reserve (${fmtCurrency(begRestr.value, ccy)}) + Activity ties to Ending Reserve (${fmtCurrency(endRestr.value, ccy)}).`
                : `Expected Ending Restructuring Reserve ${fmtCurrency(expEnd, ccy)}, but schedule reports ${fmtCurrency(endRestr.value, ccy)} (variance ${fmtCurrency(diff, ccy)}).`,
            refs,
          });
        }
        if (endRestr && endRestr.value < -moneyTol) {
          pushCheck({
            kind: "PROV_RESTRUCTURING_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative Ending Restructuring Reserve (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: endRestr.value,
            formattedExpected: ">= $0.00",
            formattedActual: fmtCurrency(endRestr.value, ccy),
            detail: `Ending Restructuring Reserve (${fmtCurrency(endRestr.value, ccy)}) cannot be negative.`,
            refs: [endRestr.ref],
          });
        }
        // RT36-02: SEC SAB Topic 5.P Cookie-Jar Watch covers BOTH explicit Reversals AND negative net Charges!
        if (begRestr && begRestr.value > moneyTol) {
          const explicitRelease = restrRev ? Math.abs(restrRev.value) : 0;
          const netNegCharge = restrChg && restrChg.value < -moneyTol ? Math.abs(restrChg.value) : 0;
          const totalRelease = explicitRelease + netNegCharge;
          if (totalRelease > moneyTol) {
            const releasePct = totalRelease / begRestr.value;
            if (releasePct >= 0.25 - 1e-6) {
              pushCheck({
                kind: "PROV_RESTRUCTURING_ROLLFORWARD_PROOF",
                sheet: sheet.name,
                period,
                title: `SEC SAB Topic 5.P Restructuring Reserve Reversal ("Cookie-Jar") Watch (${period})`,
                status: "WARNING",
                severity: "AMBER",
                expectedValue: 0.25,
                actualValue: releasePct,
                formattedExpected: "< 25.00% unused reserve reversal",
                formattedActual: fmtPct(releasePct),
                detail: `Restructuring reserve reversal / negative net charge (${fmtCurrency(totalRelease, ccy)}) equals ${fmtPct(releasePct)} of Beginning Reserve (${fmtCurrency(begRestr.value, ccy)}); inspect for prior-period over-accrual.`,
                refs: [begRestr.ref, ...(restrRev ? [restrRev.ref] : []), ...(netNegCharge > 0 && restrChg ? [restrChg.ref] : [])],
              });
            }
          }
        }
      }

      // ── CHECK 3: ASC 460-10 / IAS 37 Product Warranty Reserve Rollforward & Accrual Rate Proof ──
      const begWarr = m.get("BEG_WARRANTY");
      const warrIss = m.get("WARRANTY_ISSUED");
      const warrRev = m.get("WARRANTY_REVISIONS");
      const warrClm = m.get("WARRANTY_CLAIMS");
      const warrFx = m.get("WARRANTY_FX");
      const endWarr = m.get("END_WARRANTY");
      if (!hasErr("BEG_WARRANTY", "WARRANTY_ISSUED", "WARRANTY_REVISIONS", "WARRANTY_CLAIMS", "WARRANTY_FX", "END_WARRANTY")) {
        if (begWarr && endWarr && (warrIss || warrRev || warrClm || warrFx)) {
          const expEnd =
            begWarr.value +
            (warrIss?.value ?? 0) +
            (warrRev?.value ?? 0) +
            outflowImpact(warrClm) +
            (warrFx?.value ?? 0);
          const diff = Math.abs(endWarr.value - expEnd);
          const refs = [
            ...allCellRefs(begWarr),
            ...allCellRefs(warrIss),
            ...allCellRefs(warrRev),
            ...allCellRefs(warrClm),
            ...allCellRefs(warrFx),
            ...allCellRefs(endWarr),
          ];
          pushCheck({
            kind: "PROV_WARRANTY_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title:
              diff <= moneyTol
                ? `ASC 460-10 Product Warranty Reserve Rollforward (${period})`
                : `ASC 460-10 Product Warranty Rollforward Break (${period})`,
            status: diff <= moneyTol ? "PASS" : "FAIL",
            severity: diff <= moneyTol ? "GREEN" : "RED",
            expectedValue: expEnd,
            actualValue: endWarr.value,
            formattedExpected: fmtCurrency(expEnd, ccy),
            formattedActual: fmtCurrency(endWarr.value, ccy),
            detail:
              diff <= moneyTol
                ? `Beg Warranty Reserve (${fmtCurrency(begWarr.value, ccy)}) + Activity ties to Ending Warranty Reserve (${fmtCurrency(endWarr.value, ccy)}).`
                : `Expected Ending Warranty Reserve ${fmtCurrency(expEnd, ccy)}, but schedule reports ${fmtCurrency(endWarr.value, ccy)} (variance ${fmtCurrency(diff, ccy)}).`,
            refs,
          });
        }
        if (endWarr && endWarr.value < -moneyTol) {
          pushCheck({
            kind: "PROV_WARRANTY_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative Ending Product Warranty Reserve (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: endWarr.value,
            formattedExpected: ">= $0.00",
            formattedActual: fmtCurrency(endWarr.value, ccy),
            detail: `Ending Product Warranty Reserve (${fmtCurrency(endWarr.value, ccy)}) cannot be negative.`,
            refs: [endWarr.ref],
          });
        }
      }

      // RT36-02: Validate Product Revenue >= 0 and Warranty Accrual Rate in (0%, 100%]!
      const prodRev = m.get("PRODUCT_REVENUE");
      if (!hasErr("PRODUCT_REVENUE", "WARRANTY_ACCRUAL_RATE", "WARRANTY_ISSUED")) {
        if (prodRev && prodRev.value < -moneyTol) {
          pushCheck({
            kind: "PROV_WARRANTY_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative Product Revenue (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: prodRev.value,
            formattedExpected: ">= $0.00",
            formattedActual: fmtCurrency(prodRev.value, ccy),
            detail: `Product Revenue (${fmtCurrency(prodRev.value, ccy)}) cannot be negative.`,
            refs: [prodRev.ref],
          });
        }
        if (warrRateCell && warrRateNorm !== undefined && (warrRateNorm <= 0 || warrRateNorm > 1.0)) {
          pushCheck({
            kind: "PROV_WARRANTY_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: `Invalid Warranty Accrual Rate (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0.02,
            actualValue: warrRateNorm,
            formattedExpected: "(0%, 100%]",
            formattedActual: fmtPct(warrRateNorm),
            detail: `Warranty accrual rate ${fmtPct(warrRateNorm)} must be within (0%, 100%].`,
            refs: [warrRateCell.ref],
          });
        } else if (prodRev && prodRev.value >= -moneyTol && warrRateCell && warrRateNorm !== undefined && warrIss) {
          const expIss = prodRev.value * warrRateNorm;
          const diff = Math.abs(warrIss.value - expIss);
          pushCheck({
            kind: "PROV_WARRANTY_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title:
              diff <= moneyTol
                ? `Warranty Accrual Rate to Product Revenue Proof (${period})`
                : `Warranty Accrual Rate Break (${period})`,
            status: diff <= moneyTol ? "PASS" : "FAIL",
            severity: diff <= moneyTol ? "GREEN" : "RED",
            expectedValue: expIss,
            actualValue: warrIss.value,
            formattedExpected: fmtCurrency(expIss, ccy),
            formattedActual: fmtCurrency(warrIss.value, ccy),
            detail:
              diff <= moneyTol
                ? `Product Revenue (${fmtCurrency(prodRev.value, ccy)}) × Warranty Rate (${fmtPct(warrRateNorm)}) ties to New Warranties Issued (${fmtCurrency(warrIss.value, ccy)}).`
                : `Product Revenue × Warranty Rate = ${fmtCurrency(expIss, ccy)}, diverging from New Warranties Issued (${fmtCurrency(warrIss.value, ccy)}) by ${fmtCurrency(diff, ccy)}.`,
            refs: [prodRev.ref, warrRateCell.ref, ...allCellRefs(warrIss)],
          });
        }
      }

      // ── CHECK 4: ASC 450-20 / IAS 37 Legal & Loss Contingencies Rollforward & Probable Range Proofs ──
      const begLeg = m.get("BEG_LEGAL");
      const legProv = m.get("LEGAL_PROVISION");
      const legSet = m.get("LEGAL_SETTLEMENTS");
      const legRel = m.get("LEGAL_RELEASES");
      const legFx = m.get("LEGAL_FX");
      const endLeg = m.get("END_LEGAL");
      if (!hasErr("BEG_LEGAL", "LEGAL_PROVISION", "LEGAL_SETTLEMENTS", "LEGAL_RELEASES", "LEGAL_FX", "END_LEGAL")) {
        if (begLeg && endLeg && (legProv || legSet || legRel || legFx)) {
          const expEnd =
            begLeg.value +
            (legProv?.value ?? 0) +
            outflowImpact(legSet) +
            outflowImpact(legRel) +
            (legFx?.value ?? 0);
          const diff = Math.abs(endLeg.value - expEnd);
          const refs = [
            ...allCellRefs(begLeg),
            ...allCellRefs(legProv),
            ...allCellRefs(legSet),
            ...allCellRefs(legRel),
            ...allCellRefs(legFx),
            ...allCellRefs(endLeg),
          ];
          pushCheck({
            kind: "PROV_CONTINGENCY_RANGE_PROOF",
            sheet: sheet.name,
            period,
            title:
              diff <= moneyTol
                ? `ASC 450-20 Legal / Loss Contingency Reserve Rollforward (${period})`
                : `ASC 450-20 Legal Reserve Rollforward Break (${period})`,
            status: diff <= moneyTol ? "PASS" : "FAIL",
            severity: diff <= moneyTol ? "GREEN" : "RED",
            expectedValue: expEnd,
            actualValue: endLeg.value,
            formattedExpected: fmtCurrency(expEnd, ccy),
            formattedActual: fmtCurrency(endLeg.value, ccy),
            detail:
              diff <= moneyTol
                ? `Beg Legal Reserve (${fmtCurrency(begLeg.value, ccy)}) + Activity ties to Ending Legal Reserve (${fmtCurrency(endLeg.value, ccy)}).`
                : `Expected Ending Legal Reserve ${fmtCurrency(expEnd, ccy)}, but schedule reports ${fmtCurrency(endLeg.value, ccy)} (variance ${fmtCurrency(diff, ccy)}).`,
            refs,
          });
        }
        // RT36-02: Explicit non-negative guard on Ending Legal Reserve!
        if (endLeg && endLeg.value < -moneyTol) {
          pushCheck({
            kind: "PROV_CONTINGENCY_RANGE_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative Ending Legal / Loss Contingency Reserve (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: endLeg.value,
            formattedExpected: ">= $0.00",
            formattedActual: fmtCurrency(endLeg.value, ccy),
            detail: `Ending Legal / Loss Contingency Reserve (${fmtCurrency(endLeg.value, ccy)}) cannot be negative.`,
            refs: [endLeg.ref],
          });
        }
      }

      const rangeLo = m.get("LOSS_RANGE_LOW");
      const rangeHi = m.get("LOSS_RANGE_HIGH");
      const unaccExp = m.get("UNACCRUED_EXPOSURE");
      if (!hasErr("LOSS_RANGE_LOW", "LOSS_RANGE_HIGH", "END_LEGAL", "UNACCRUED_EXPOSURE")) {
        // RT36-02: Non-negative guards on Loss Range Low/High & Unaccrued Exposure!
        if (rangeLo && rangeLo.value < -moneyTol) {
          pushCheck({
            kind: "PROV_CONTINGENCY_RANGE_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative ASC 450 Loss Range Low Bound (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: rangeLo.value,
            formattedExpected: ">= $0.00",
            formattedActual: fmtCurrency(rangeLo.value, ccy),
            detail: `Loss Range Low (${fmtCurrency(rangeLo.value, ccy)}) cannot be negative.`,
            refs: [rangeLo.ref],
          });
        }
        if (rangeHi && rangeHi.value < -moneyTol) {
          pushCheck({
            kind: "PROV_CONTINGENCY_RANGE_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative ASC 450 Loss Range High Bound (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: rangeHi.value,
            formattedExpected: ">= $0.00",
            formattedActual: fmtCurrency(rangeHi.value, ccy),
            detail: `Loss Range High (${fmtCurrency(rangeHi.value, ccy)}) cannot be negative.`,
            refs: [rangeHi.ref],
          });
        }
        if (unaccExp && unaccExp.value < -moneyTol) {
          pushCheck({
            kind: "PROV_CONTINGENCY_RANGE_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative Unaccrued Reasonably Possible Exposure (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: unaccExp.value,
            formattedExpected: ">= $0.00",
            formattedActual: fmtCurrency(unaccExp.value, ccy),
            detail: `Unaccrued Reasonably Possible Exposure (${fmtCurrency(unaccExp.value, ccy)}) cannot be negative.`,
            refs: [unaccExp.ref],
          });
        }

        const boundsValidNonNeg =
          (!rangeLo || rangeLo.value >= -moneyTol) &&
          (!rangeHi || rangeHi.value >= -moneyTol) &&
          (!endLeg || endLeg.value >= -moneyTol);

        if (rangeLo && rangeHi && rangeLo.value > rangeHi.value + moneyTol) {
          pushCheck({
            kind: "PROV_CONTINGENCY_RANGE_PROOF",
            sheet: sheet.name,
            period,
            title: `Inverted ASC 450 Loss Range Bounds (Low > High) (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: rangeLo.value,
            actualValue: rangeHi.value,
            formattedExpected: `High >= ${fmtCurrency(rangeLo.value, ccy)}`,
            formattedActual: fmtCurrency(rangeHi.value, ccy),
            detail: `Loss Range Low (${fmtCurrency(rangeLo.value, ccy)}) exceeds Loss Range High (${fmtCurrency(rangeHi.value, ccy)}).`,
            refs: [rangeLo.ref, rangeHi.ref],
          });
        }
        if (boundsValidNonNeg && endLeg && rangeLo && (!rangeHi || rangeLo.value <= rangeHi.value + moneyTol)) {
          if (endLeg.value < rangeLo.value - moneyTol) {
            pushCheck({
              kind: "PROV_CONTINGENCY_RANGE_PROOF",
              sheet: sheet.name,
              period,
              title: `ASC 450-20-30-1 Under-Accrued Probable Loss Floor Violation (${period})`,
              status: "FAIL",
              severity: "RED",
              expectedValue: rangeLo.value,
              actualValue: endLeg.value,
              formattedExpected: `>= ${fmtCurrency(rangeLo.value, ccy)}`,
              formattedActual: fmtCurrency(endLeg.value, ccy),
              detail: `Accrued loss contingency (${fmtCurrency(endLeg.value, ccy)}) is below the minimum of the probable loss range (${fmtCurrency(rangeLo.value, ccy)}), violating ASC 450-20-30-1.`,
              refs: [endLeg.ref, rangeLo.ref],
            });
          } else if (rangeHi && endLeg.value > rangeHi.value + moneyTol) {
            pushCheck({
              kind: "PROV_CONTINGENCY_RANGE_PROOF",
              sheet: sheet.name,
              period,
              title: `ASC 450 Accrued Loss Exceeds Upper Range Bound (${period})`,
              status: "FAIL",
              severity: "RED",
              expectedValue: rangeHi.value,
              actualValue: endLeg.value,
              formattedExpected: `<= ${fmtCurrency(rangeHi.value, ccy)}`,
              formattedActual: fmtCurrency(endLeg.value, ccy),
              detail: `Accrued loss contingency (${fmtCurrency(endLeg.value, ccy)}) exceeds the disclosed upper bound of loss (${fmtCurrency(rangeHi.value, ccy)}).`,
              refs: [endLeg.ref, rangeHi.ref],
            });
          } else {
            pushCheck({
              kind: "PROV_CONTINGENCY_RANGE_PROOF",
              sheet: sheet.name,
              period,
              title: `ASC 450-20-30-1 Probable Loss Range Accrual Compliance (${period})`,
              status: "PASS",
              severity: "GREEN",
              expectedValue: rangeLo.value,
              actualValue: endLeg.value,
              formattedExpected: `${fmtCurrency(rangeLo.value, ccy)}${rangeHi ? ` – ${fmtCurrency(rangeHi.value, ccy)}` : "+"}`,
              formattedActual: fmtCurrency(endLeg.value, ccy),
              detail: `Accrued loss contingency (${fmtCurrency(endLeg.value, ccy)}) lies within the ASC 450-20 disclosed loss range.`,
              refs: [endLeg.ref, rangeLo.ref, ...(rangeHi ? [rangeHi.ref] : [])],
            });
          }
        }
        // RT36-02: Validate Unaccrued Exposure EVEN when endLeg > rangeHi (expected = $0.00)!
        if (boundsValidNonNeg && endLeg && rangeHi && unaccExp && unaccExp.value >= -moneyTol) {
          const expUnacc = Math.max(0, rangeHi.value - endLeg.value);
          const diff = Math.abs(unaccExp.value - expUnacc);
          pushCheck({
            kind: "PROV_CONTINGENCY_RANGE_PROOF",
            sheet: sheet.name,
            period,
            title:
              diff <= moneyTol
                ? `ASC 450-20 Unaccrued Reasonably Possible Exposure Proof (${period})`
                : `ASC 450-20 Unaccrued Reasonably Possible Exposure Break (${period})`,
            status: diff <= moneyTol ? "PASS" : "FAIL",
            severity: diff <= moneyTol ? "GREEN" : "RED",
            expectedValue: expUnacc,
            actualValue: unaccExp.value,
            formattedExpected: fmtCurrency(expUnacc, ccy),
            formattedActual: fmtCurrency(unaccExp.value, ccy),
            detail:
              diff <= moneyTol
                ? `max(0, Loss Range High ${fmtCurrency(rangeHi.value, ccy)} - Accrued Reserve ${fmtCurrency(endLeg.value, ccy)}) ties to Unaccrued Exposure (${fmtCurrency(unaccExp.value, ccy)}).`
                : `Expected Unaccrued Reasonably Possible Exposure ${fmtCurrency(expUnacc, ccy)}, but schedule reports ${fmtCurrency(unaccExp.value, ccy)} (variance ${fmtCurrency(diff, ccy)}).`,
            refs: [rangeHi.ref, endLeg.ref, unaccExp.ref],
          });
        }
      }
    }

    // ── Chronological, Same-Granularity Opening Carryforward across all 4 Reserves ──
    const byGran = new Map<string, typeof timeline>();
    for (const item of timeline) {
      let arr = byGran.get(item.parsed.granularity);
      if (!arr) {
        arr = [];
        byGran.set(item.parsed.granularity, arr);
      }
      arr.push(item);
    }

    const checkCarry = (
      kind: ProvisionCheckKind,
      label: string,
      prevEnd: ExtractedProvCell | undefined,
      currBeg: ExtractedProvCell | undefined,
      prevPeriod: string,
      currPeriod: string,
    ) => {
      if (!prevEnd || !currBeg) return;
      const diff = Math.abs(currBeg.value - prevEnd.value);
      pushCheck({
        kind,
        sheet: sheet.name,
        period: currPeriod,
        title:
          diff <= moneyTol
            ? `${label} Opening Carryforward (${prevPeriod} -> ${currPeriod})`
            : `${label} Opening Carryforward Break (${prevPeriod} -> ${currPeriod})`,
        status: diff <= moneyTol ? "PASS" : "FAIL",
        severity: diff <= moneyTol ? "GREEN" : "RED",
        expectedValue: prevEnd.value,
        actualValue: currBeg.value,
        formattedExpected: fmtCurrency(prevEnd.value, ccy),
        formattedActual: fmtCurrency(currBeg.value, ccy),
        detail:
          diff <= moneyTol
            ? `${currPeriod} Beginning ${label} (${fmtCurrency(currBeg.value, ccy)}) equals ${prevPeriod} Ending ${label} (${fmtCurrency(prevEnd.value, ccy)}).`
            : `${currPeriod} Beginning ${label} (${fmtCurrency(currBeg.value, ccy)}) breaks continuity with ${prevPeriod} Ending ${label} (${fmtCurrency(prevEnd.value, ccy)}) by ${fmtCurrency(diff, ccy)}.`,
        refs: [prevEnd.ref, currBeg.ref],
      });
    };

    for (const [, grp] of byGran.entries()) {
      grp.sort((a, b) => a.parsed.seq - b.parsed.seq);
      for (let i = 1; i < grp.length; i++) {
        const prev = grp[i - 1]!;
        const curr = grp[i]!;
        if (curr.parsed.seq !== prev.parsed.seq + 1) continue;
        checkCarry("PROV_ARO_ROLLFORWARD_PROOF", "ARO", prev.endAro, curr.begAro, prev.period, curr.period);
        checkCarry("PROV_RESTRUCTURING_ROLLFORWARD_PROOF", "Restructuring Reserve", prev.endRestruct, curr.begRestruct, prev.period, curr.period);
        checkCarry("PROV_WARRANTY_ROLLFORWARD_PROOF", "Warranty Reserve", prev.endWarranty, curr.begWarranty, prev.period, curr.period);
        checkCarry("PROV_CONTINGENCY_RANGE_PROOF", "Legal Reserve", prev.endLegal, curr.begLegal, prev.period, curr.period);
      }
    }
  }

  const finalCurrency = primaryCurrency ?? wbCurrency;
  if (seenCurrencies.size > 1) {
    warnings.push(
      `Multiple reporting currencies detected across provisions schedules (${[...seenCurrencies].join(", ")}); summary metrics display ${finalCurrency}.`,
    );
  }

  if (!anySheetMatched || checks.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      currency: finalCurrency,
      overallStatus: "INCOMPLETE",
      metrics: { standardLabel: primaryStandard, periodCount: schedule.length },
      schedule,
      checks,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: [
        "No ASC 410-20 ARO, ASC 420 restructuring, ASC 460 warranty, or ASC 450 legal contingency schedule detected.",
      ],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: ProvisionAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const primarySnaps = schedule.filter((s) => s.currency === finalCurrency && !/^(?:total|consolidated|combined)$/i.test(s.period));
  const metricSrc = primarySnaps.length > 0 ? primarySnaps : schedule;
  const latestOf = <K extends keyof ProvisionPeriodSnapshot>(key: K): number | undefined => {
    for (let i = metricSrc.length - 1; i >= 0; i--) {
      const v = metricSrc[i]![key];
      if (typeof v === "number" && Number.isFinite(v)) return v;
    }
    return undefined;
  };

  return {
    sourceName,
    evaluatedAtIso,
    currency: finalCurrency,
    overallStatus,
    metrics: {
      standardLabel: primaryStandard,
      periodCount: schedule.length,
      latestEndAro: latestOf("endAro"),
      latestAroAccretion: latestOf("aroAccretion"),
      latestEndRestruct: latestOf("endRestruct"),
      latestEndWarranty: latestOf("endWarranty"),
      latestEndLegal: latestOf("endLegal"),
      latestLossRangeHigh: latestOf("lossRangeHigh"),
    },
    schedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

/** Build an executive Markdown audit memo for the ASC 410 / 420 / 450 / 460 / IAS 37 Provisions & Contingencies Engine. */
export function buildProvisionAuditMemoMarkdown(
  report: ProvisionAuditReport,
  engagement?: EngagementMetadata,
): string {
  const ccy = report.currency;
  const lines: string[] = [
    `# Crossfoot ASC 410/420/450 & IAS 37 ARO, Restructuring, Warranty & Contingencies Audit Memo`,
    ``,
    `- **Client / Source:** ${escapeMd(engagement?.clientName ?? report.sourceName)}`,
    `- **Standard:** ${escapeMd(report.metrics.standardLabel)}`,
    `- **Currency:** ${escapeMd(ccy)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${escapeMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escapeMd(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escapeMd(engagement.reviewer)}`);
  lines.push(`- **Evaluated At:** ${report.evaluatedAtIso}`, ``);

  const kpis: string[] = [];
  if (report.metrics.latestEndAro !== undefined) {
    kpis.push(`Latest Ending ARO Liability: **${fmtCurrency(report.metrics.latestEndAro, ccy)}**`);
  }
  if (report.metrics.latestEndRestruct !== undefined) {
    kpis.push(`Latest Restructuring Reserve: **${fmtCurrency(report.metrics.latestEndRestruct, ccy)}**`);
  }
  if (report.metrics.latestEndWarranty !== undefined) {
    kpis.push(`Latest Product Warranty Reserve: **${fmtCurrency(report.metrics.latestEndWarranty, ccy)}**`);
  }
  if (report.metrics.latestEndLegal !== undefined) {
    kpis.push(`Latest Legal / Contingency Reserve: **${fmtCurrency(report.metrics.latestEndLegal, ccy)}**`);
  }
  if (report.metrics.latestLossRangeHigh !== undefined) {
    kpis.push(`Latest Upper Loss Range Bound: **${fmtCurrency(report.metrics.latestLossRangeHigh, ccy)}**`);
  }
  if (kpis.length > 0) {
    lines.push(`## Key Provisions & Contingencies Telemetry`, ...kpis.map((k) => `- ${k}`), ``);
  }

  lines.push(
    `## Verification Checks`,
    `| ID | Period | Check | Expected | Actual | Status | Cells |`,
    `| --- | --- | --- | --- | --- | --- | --- |`,
  );
  for (const c of report.checks) {
    const cells = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ");
    lines.push(
      `| ${escapeMd(c.id)} | ${escapeMd(c.period ?? "—")} | ${escapeMd(c.title)} | ${escapeMd(c.formattedExpected ?? "—")} | ${escapeMd(c.formattedActual ?? "—")} | **${c.status}** | ${escapeMd(cells || "—")} |`,
    );
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings`, ...report.warnings.map((w) => `- ${escapeMd(w)}`));
  }

  lines.push(
    ``,
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 410/420/450/460 / IAS 37 audit)._`,
  );
  return lines.join("\n");
}
