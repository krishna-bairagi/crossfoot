/**
 * Crossfoot v3.9.0 — Institutional ASC 360 / IAS 16 Fixed Assets (PP&E) &
 * ASC 350 / IAS 38 Intangible Assets Rollforward, Accumulated Depreciation/Amortization,
 * Disposals Gain/Loss & Impairment Audit Engine!
 *
 * Deterministically audits Big 4 & Corporate Controllership Fixed Assets & Intangibles workpapers
 * across horizontal multi-period schedules, asset-class tables, vertical schedules, and multi-tab models:
 *  1. Gross PP&E Cost Rollforward (`PPE_GROSS_COST_ROLLFORWARD`, ASC 360-10-50-1 / IAS 16.73(e)):
 *     - `Ending Gross PP&E === Beginning Gross PP&E + CapEx/Additions + Acquisitions + CIP Transfers - |Disposals Gross| + FX/Reclass`
 *     - Inter-period carryforward `Beg(t) === End(t-1)` (excluding mixed-granularity summary rollups!) & non-negativity
 *  2. Accumulated Depreciation Rollforward (`PPE_ACCUM_DEPR_ROLLFORWARD`, ASC 360-10-50-1 / IAS 16.73(e)):
 *     - Supports both positive-balance and contra-asset negative-balance schedules cleanly!
 *     - `|End Accum Depr| === |Beg Accum Depr| + |Depr Expense| + |Accum Impairment| - |Disposals Accum Depr| ± FX/Reclass`
 *     - Ceiling proof: `0 <= |Ending Accum Depr| <= Ending Gross PP&E` & inter-period carryforward
 *  3. Net Book Value (NBV) Proof (`PPE_NET_BOOK_VALUE_PROOF`, ASC 360-10-35 / IAS 16.30):
 *     - `Net PP&E === Gross PP&E - |Accumulated Depreciation|` (Beginning & Ending)
 *     - Direct Net PP&E bridge: `End Net === Beg Net + CapEx + Acquisitions - |Depr| - |Disposal NBV| - |Impairment| + FX/Reclass`
 *     - Non-negativity (`Net PP&E >= 0`)
 *  4. Asset Disposals & Retirements Gain/(Loss) Proof (`PPE_DISPOSAL_GAIN_LOSS_PROOF`, ASC 360-10-40-5 / IAS 16.71):
 *     - `Disposal NBV === |Disposal Gross Cost| - |Disposal Accum Depr|` and `|Disposal Accum Depr| <= |Disposal Gross Cost|`
 *     - `Gain/(Loss) on Disposal === Disposal Proceeds - Disposal NBV`
 *  5. ASC 350 / IAS 38 Intangible Assets Rollforward (`INTANGIBLES_ROLLFORWARD`, ASC 350-30 / IAS 38.118):
 *     - Gross Intangibles rollforward, Accumulated Amortization rollforward, Net Intangibles `= Gross - |Accum Amort|`
 *     - Ceiling proof `0 <= |Ending Accum Amort| <= Ending Gross Intangibles` & inter-period carryforward
 *  6. Useful Life & Straight-Line Depreciation Proof (`PPE_USEFUL_LIFE_SL_PROOF`, ASC 360-10-35-4 / IAS 16.50):
 *     - Verifies `(Depreciable Cost - Salvage Value) / Useful Life` for single-base or stable-base asset classes
 *     - Domain validation (`Useful Life > 0`, `0 <= Salvage <= Cost`) & implied remaining life sanity
 *  7. Fail-closed `PPE_EVAL_ERROR` halting & strict non-PP&E 3-statement exclusion (0% FPR on plain BS/CF models!)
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

export type FixedAssetCheckKind =
  | "PPE_GROSS_COST_ROLLFORWARD"
  | "PPE_ACCUM_DEPR_ROLLFORWARD"
  | "PPE_NET_BOOK_VALUE_PROOF"
  | "PPE_DISPOSAL_GAIN_LOSS_PROOF"
  | "INTANGIBLES_ROLLFORWARD"
  | "PPE_USEFUL_LIFE_SL_PROOF"
  | "PPE_EVAL_ERROR";

export type FixedAssetCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface FixedAssetCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface FixedAssetAuditCheck {
  id: string;
  kind: FixedAssetCheckKind;
  sheet?: string;
  period?: string;
  title: string;
  status: FixedAssetCheckStatus;
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: FixedAssetCellRef[];
}

export interface FixedAssetPeriodSnapshot {
  period: string;
  periodIndex: number;
  // PP&E Gross Cost
  begGrossPpe?: number;
  capexAdditions?: number;
  acquisitionsPpe?: number;
  cipTransfers?: number;
  disposalsGrossPpe?: number;
  fxReclassGrossPpe?: number;
  endGrossPpe?: number;
  // PP&E Accumulated Depreciation
  begAccumDepr?: number;
  deprExpense?: number;
  disposalsAccumDepr?: number;
  impairmentPpe?: number;
  fxReclassAccumDepr?: number;
  endAccumDepr?: number;
  // PP&E Net Book Value
  begNetPpe?: number;
  endNetPpe?: number;
  // Disposals & Useful Life
  disposalProceeds?: number;
  disposalNbv?: number;
  disposalGainLoss?: number;
  usefulLifeYears?: number;
  salvageValue?: number;
  depreciableBase?: number;
  // ASC 350 / IAS 38 Intangibles
  begGrossIntangibles?: number;
  additionsIntangibles?: number;
  disposalsGrossIntangibles?: number;
  fxReclassGrossIntangibles?: number;
  endGrossIntangibles?: number;
  begAccumAmort?: number;
  amortExpense?: number;
  disposalsAccumAmort?: number;
  impairmentIntangibles?: number;
  fxReclassAccumAmort?: number;
  endAccumAmort?: number;
  begNetIntangibles?: number;
  endNetIntangibles?: number;
  refs: FixedAssetCellRef[];
}

export interface FixedAssetSummaryMetrics {
  standardLabel: "ASC 360 / IAS 16 & ASC 350 / IAS 38";
  periodCount: number;
  latestPeriod?: string;
  latestGrossPpe?: number;
  latestAccumDepr?: number;
  latestNetPpe?: number;
  latestCapex?: number;
  latestDeprExpense?: number;
  latestNetIntangibles?: number;
  latestAmortExpense?: number;
  latestDisposalGainLoss?: number;
  latestImpliedRemainingLifeYears?: number;
}

export interface FixedAssetsAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  sheetEvaluated?: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: FixedAssetSummaryMetrics;
  schedule: FixedAssetPeriodSnapshot[];
  checks: FixedAssetAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface FixedAssetsAuditOptions {
  materiality?: number;
}

type FixedAssetSeriesKey =
  | "BEG_GROSS_PPE"
  | "CAPEX_ADDITIONS"
  | "ACQUISITIONS_PPE"
  | "CIP_TRANSFERS"
  | "DISPOSALS_GROSS_PPE"
  | "FX_RECLASS_GROSS_PPE"
  | "END_GROSS_PPE"
  | "BEG_ACCUM_DEPR"
  | "DEPR_EXPENSE"
  | "DISPOSALS_ACCUM_DEPR"
  | "IMPAIRMENT_PPE"
  | "FX_RECLASS_ACCUM_DEPR"
  | "END_ACCUM_DEPR"
  | "BEG_NET_PPE"
  | "END_NET_PPE"
  | "DISPOSAL_PROCEEDS"
  | "DISPOSAL_NBV"
  | "DISPOSAL_GAIN_LOSS"
  | "USEFUL_LIFE_YEARS"
  | "SALVAGE_VALUE"
  | "DEPRECIABLE_BASE"
  | "BEG_GROSS_INTANG"
  | "ADDITIONS_INTANG"
  | "DISPOSALS_GROSS_INTANG"
  | "FX_RECLASS_GROSS_INTANG"
  | "END_GROSS_INTANG"
  | "BEG_ACCUM_AMORT"
  | "AMORT_EXPENSE"
  | "DISPOSALS_ACCUM_AMORT"
  | "IMPAIRMENT_INTANG"
  | "FX_RECLASS_ACCUM_AMORT"
  | "END_ACCUM_AMORT"
  | "BEG_NET_INTANG"
  | "END_NET_INTANG";

type PeriodGranularity = "MONTH" | "QUARTER" | "HALF" | "YEAR" | "GENERIC";
type FixedAssetSectionHint =
  | "DEFAULT"
  | "PPE_GROSS"
  | "PPE_ACCUM"
  | "PPE_NET"
  | "DISPOSALS"
  | "INTANG_GROSS"
  | "INTANG_ACCUM"
  | "INTANG_NET";

interface ExtractedFaCell {
  value: number;
  rawNumber: number;
  scale: number;
  label: string;
  ref: FixedAssetCellRef;
  extraRefs?: FixedAssetCellRef[];
}

const EXCEL_ERROR_LITERAL_RE =
  /^#(DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A!?|NULL!|CALC!|SPILL!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|GETTING_DATA)$/i;

const SHEET_STRONG_FA_HINT_RE =
  /\b(asc\s*360|ias\s*16|asc\s*350|ias\s*38|fixed\s+assets?|pp\s*&\s*e|ppe\s+(?:roll|sched|audit|bridge)|property[\s,]+plant|depreciation\s+sched|intangibles?\s+(?:roll|sched|audit)|amortization\s+sched|capex\s+sched|asset\s+rollforward)\b/i;

const NON_DOLLAR_UNIT_KEYS = new Set<FixedAssetSeriesKey>(["USEFUL_LIFE_YEARS"]);

const DEDICATED_FA_KEYS = new Set<FixedAssetSeriesKey>([
  "BEG_GROSS_PPE",
  "END_GROSS_PPE",
  "BEG_ACCUM_DEPR",
  "END_ACCUM_DEPR",
  "DISPOSALS_GROSS_PPE",
  "DISPOSALS_ACCUM_DEPR",
  "DISPOSAL_PROCEEDS",
  "DISPOSAL_NBV",
  "DISPOSAL_GAIN_LOSS",
  "USEFUL_LIFE_YEARS",
  "SALVAGE_VALUE",
  "DEPRECIABLE_BASE",
  "BEG_GROSS_INTANG",
  "END_GROSS_INTANG",
  "BEG_ACCUM_AMORT",
  "END_ACCUM_AMORT",
  "DISPOSALS_GROSS_INTANG",
  "DISPOSALS_ACCUM_AMORT",
]);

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

function mdEsc(s: string): string {
  return s.replace(/[\r\n]+/g, " ").replace(/\|/g, "\\|").trim();
}

function isErrorVal(v: unknown): string | null {
  if (typeof v === "string" && EXCEL_ERROR_LITERAL_RE.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return null;
}

function detectDollarScale(bannerText: string): number {
  const lower = bannerText
    .toLowerCase()
    .replace(/\b(?:shares?|units?|years?|assets?)\s+in\s+(?:billions?|millions?|thousands?|000'?s?|k|mm|bn)\b/gi, "");
  if (/\(\s*(?:(?:in\s+)?(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:billions?|bn|b)|in\s+billions?)\s*\)|\b(?:in\s+)?(?:usd|eur|gbp|\$|€|£)?\s*in\s+billions?\b/.test(lower)) {
    return 1_000_000_000;
  }
  if (/\(\s*(?:(?:in\s+)?(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:millions?|mm|m)|in\s+millions?)\s*\)|\b(?:in\s+)?(?:usd|eur|gbp|\$|€|£)?\s*in\s+millions?\b/.test(lower)) {
    return 1_000_000;
  }
  if (/\(\s*(?:(?:in\s+)?(?:usd|eur|gbp|\$|€|£)\s*(?:in\s+)?(?:thousands?|000'?s?|k)|in\s+thousands?)\s*\)|\b(?:in\s+)?(?:usd|eur|gbp|\$|€|£)?\s*in\s+thousands?\b/.test(lower)) {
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
  if (/^(?:period|per|class|asset|tranche)\s*#?\s*\d+[a-z]?$/i.test(s)) return "GENERIC";
  return null;
}

// RT29-04: Never classify `"Total"` as an asset class column — `isSummaryRollup` handles totals separately!
function isAssetClassColumnHeader(raw: string): boolean {
  const s = normLabel(raw).toLowerCase();
  if (!s) return false;
  return /^(?:land|buildings?|machinery|equipment|machinery\s*(?:&|and)\s*equipment|furniture|fixtures|vehicles?|leasehold\s+improvements?|computer\s+equipment|it\s+equipment|servers?|construction\s+in\s+progress|cip|software|patents?|trademarks?|customer\s+relationships?|developed\s+technology)$/.test(
    s,
  );
}

function isTotalColumnHeader(raw: string): boolean {
  const s = normLabel(raw).toLowerCase();
  return /^(?:total|total\s+pp\s*&\s*e|total\s+fixed\s+assets?|total\s+intangibles?)$/.test(s);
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

function detectSectionHint(rawLabel: string): FixedAssetSectionHint | null {
  const s = normLabel(rawLabel).toLowerCase();
  if (!s) return null;
  const hasPpe = /\b(pp\s*&\s*e|ppe|fixed\s+assets?|property[\s,]+plant)\b/.test(s);
  const hasIntang = /\b(intangibles?|amortiz(?:ation|ed))\b/.test(s);
  // RT29-03: Never poison a combined "PP&E & Intangibles" sheet/title into INTANG_GROSS!
  if (hasPpe && hasIntang) return null;
  if (hasIntang) {
    if (/\b(accum(?:ulated)?\s+amort(?:ization)?)\b/.test(s)) return "INTANG_ACCUM";
    if (/\b(net\s+intangibles?|carrying\s+amount)\b/.test(s)) return "INTANG_NET";
    if (/\b(gross|cost|rollforward|schedule|intangibles?)\b/.test(s)) return "INTANG_GROSS";
  }
  if (/\b(accum(?:ulated)?\s+depr(?:eciation)?)\b/.test(s) && !/\b(beg(?:inning)?|opening|end(?:ing)?|closing|disposals?|retire)\b/.test(s)) {
    return "PPE_ACCUM";
  }
  if (/\b(disposals?\s+(?:schedule|summary|gain|loss|analysis)|asset\s+disposals?)\b/.test(s)) {
    return "DISPOSALS";
  }
  // RT29-05: Reset sectionHint on plain "Net PP&E", "Fixed Assets (PP&E)", "Useful Life" headers!
  if (/\b(net\s+(?:pp\s*&\s*e|ppe|fixed\s+assets?|book\s+value)|(?:pp\s*&\s*e|ppe|fixed\s+assets?),?\s*net)\b/.test(s) && !/\b(beg(?:inning)?|opening|end(?:ing)?|closing)\b/.test(s)) {
    return "PPE_NET";
  }
  if (/\b(gross\s+(?:pp\s*&\s*e|ppe|fixed\s+assets?|property)|cost\s+rollforward|historical\s+cost|fixed\s+assets?(?:\s*\(pp\s*&\s*e\))?|property[\s,]+plant(?:\s*(?:&|and)\s*equipment)?|^pp\s*&\s*e$)\b/.test(s) && !/\b(beg(?:inning)?|opening|end(?:ing)?|closing)\b/.test(s)) {
    return "PPE_GROSS";
  }
  if (/\b(useful\s+life|depreciation\s+assumptions?|asset\s+assumptions?)\b/.test(s)) {
    return "DEFAULT";
  }
  return null;
}

function classifyFaLabel(rawLabel: string, sectionHint: FixedAssetSectionHint): FixedAssetSeriesKey | null {
  const s = normLabel(rawLabel).toLowerCase();
  if (!s) return null;

  // RT29-09: Exclude unrelated BS/CF lines AND ratio/growth/margin rows!
  if (/\b(goodwill|rou\s+asset|right[\s-]?of[\s-]?use|lease\s+liab|deferred\s+tax|working\s+capital|revenue|ebitda|capex\s*(?:%|to\s+rev|as\s+%)|depr(?:eciation)?\s*(?:%|as\s+%)|accounts?\s+receivable|inventory|growth|yoy|qoq|ratio|multiple|margin|turnover|intensity)\b|\/\s*(?:depr|rev|sales|ebitda)|\(\s*%\s*\)|%$/.test(s)) {
    return null;
  }

  // ── 1. Disposals Gain/Loss & Proceeds (explicit across all sections) ──
  if (/\b(proceeds?\s+from\s+(?:sales?|disposals?)|disposal\s+proceeds?|sale\s+proceeds?|cash\s+proceeds?\s+from\s+(?:sales?|disposals?))\b/.test(s)) {
    return "DISPOSAL_PROCEEDS";
  }
  // RT29-09: Pluralize sales?/disposals?/retirements?!
  if (/\b((?:gain|loss)\s*(?:\/|\s+or\s+)?\s*\(?loss\)?\s+on\s+(?:sales?|disposals?|retirements?)|disposals?\s+gain\s*\/?\s*\(?loss\)?|net\s+(?:gain|loss)\s+on\s+(?:sales?|disposals?|retirements?))\b/.test(s)) {
    return "DISPOSAL_GAIN_LOSS";
  }
  if (/\b((?:net\s+book\s+value|nbv|carrying\s+(?:amount|value))\s+of\s+(?:disposals?|assets?\s+(?:sold|disposed)|retirements?)|disposal\s+(?:nbv|net\s+book\s+value)|net\s+disposals?)\b/.test(s)) {
    return "DISPOSAL_NBV";
  }

  // ── 2. Useful Life / Salvage / Depreciable Base ──
  if (/\b(useful\s+life|depreciable\s+life|estimated\s+life|avg\.?\s+useful\s+life|service\s+life)\b/.test(s) && !/\bremaining\b/.test(s)) {
    return "USEFUL_LIFE_YEARS";
  }
  if (/\b(salvage\s+value|residual\s+value)\b/.test(s)) {
    return "SALVAGE_VALUE";
  }
  if (/\b(depreciable\s+(?:base|cost|amount))\b/.test(s)) {
    return "DEPRECIABLE_BASE";
  }

  // ── 3. ASC 350 / IAS 38 Intangibles (explicit label OR section hint, NEVER hijacking explicit PP&E/depreciation lines!) ──
  const isPpeOrDeprExplicit = /\b(pp\s*&\s*e|ppe|fixed\s+assets?|property[\s,]+plant|depr(?:eciation)?|capex|nbv|net\s+book\s+value)\b/.test(s);
  const isIntangExplicit = /\b(intangibles?|amortiz(?:ation|ed)|amort\.?)\b/.test(s);
  const inIntangSection =
    !isPpeOrDeprExplicit && (sectionHint === "INTANG_GROSS" || sectionHint === "INTANG_ACCUM" || sectionHint === "INTANG_NET");

  if (isIntangExplicit || inIntangSection) {
    // Accum Amortization
    if (/\baccum(?:ulated)?\s+amort(?:ization)?\b/.test(s) || (sectionHint === "INTANG_ACCUM" && !/\b(gross|net)\b/.test(s))) {
      if (/\b(beg(?:inning)?|opening|start(?:ing)?)\b/.test(s)) return "BEG_ACCUM_AMORT";
      if (/\b(end(?:ing)?|closing)\b/.test(s)) return "END_ACCUM_AMORT";
      if (/\b(disposals?|retire(?:d|ments?)|write[\s-]?offs?|derecogni(?:zed|tion)?)\b/.test(s)) return "DISPOSALS_ACCUM_AMORT";
      if (/\b(impair(?:ment)?)\b/.test(s)) return "IMPAIRMENT_INTANG";
      if (/\b(fx|foreign\s+exchange|translation|reclass|other\s+adj)\b/.test(s)) return "FX_RECLASS_ACCUM_AMORT";
      if (/\b(amort(?:ization)?\s+exp(?:ense)?|annual\s+amort|period\s+amort|additions?|provision|charge)\b/.test(s)) return "AMORT_EXPENSE";
      if (/\baccum(?:ulated)?\s+amort(?:ization)?\b/.test(s)) return "END_ACCUM_AMORT";
    }
    if (/\b(amort(?:ization)?\s+exp(?:ense)?|intangible\s+amort(?:ization)?)\b/.test(s) && !/\b(depr(?:eciation)?|accum)\b/.test(s)) {
      return "AMORT_EXPENSE";
    }
    if (/\b(intangible\s+impair(?:ment)?|impair(?:ment)?\s+(?:of|on)\s+intangibles?)\b/.test(s) || (inIntangSection && /\bimpair(?:ment)?\b/.test(s))) {
      return "IMPAIRMENT_INTANG";
    }
    // Net Intangibles
    if (/\b(net\s+intangibles?|intangibles?,?\s*net|net\s+carrying\s+(?:amount|value)\s+(?:of\s+)?intangibles?)\b/.test(s) || (sectionHint === "INTANG_NET" && /\b(beg|opening|end|closing)\b/.test(s))) {
      if (/\b(beg(?:inning)?|opening|start(?:ing)?)\b/.test(s)) return "BEG_NET_INTANG";
      return "END_NET_INTANG";
    }
    // Gross Intangibles
    if (/\b(gross\s+intangibles?|intangibles?\s+gross|intangibles?\s+cost)\b/.test(s) || sectionHint === "INTANG_GROSS" || isIntangExplicit) {
      if (/\b(beg(?:inning)?|opening|start(?:ing)?)\b/.test(s)) return "BEG_GROSS_INTANG";
      if (/\b(end(?:ing)?|closing)\b/.test(s)) return "END_GROSS_INTANG";
      if (/\b(additions?|acquisitions?|capitalized|purchases?)\b/.test(s)) return "ADDITIONS_INTANG";
      if (/\b(disposals?|retire(?:d|ments?)|write[\s-]?offs?|derecogni(?:zed|tion)?)\b/.test(s)) return "DISPOSALS_GROSS_INTANG";
      if (/\b(fx|foreign\s+exchange|translation|reclass|other\s+adj)\b/.test(s)) return "FX_RECLASS_GROSS_INTANG";
      if (/\b(gross\s+intangibles?|intangibles?\s+gross)\b/.test(s)) return "END_GROSS_INTANG";
    }
  }

  // ── 4. PP&E Accumulated Depreciation (RT29-05: guard against Net/NBV/CapEx/Additions-to-PP&E lines!) ──
  const isNetOrCapexLine = /\b(gross|net\s+pp|net\s+fixed|net\s+book|nbv|pp\s*&\s*e,?\s*net|fixed\s+assets?,?\s*net|capex|additions?\s+to\s+(?:pp\s*&\s*e|ppe|fixed\s+assets?))\b/.test(s);
  if (/\baccum(?:ulated)?\s+depr(?:eciation)?\b/.test(s) || (sectionHint === "PPE_ACCUM" && !isNetOrCapexLine)) {
    if (/\b(beg(?:inning)?|opening|start(?:ing)?)\b/.test(s)) return "BEG_ACCUM_DEPR";
    if (/\b(end(?:ing)?|closing)\b/.test(s)) return "END_ACCUM_DEPR";
    if (/\b(disposals?|retire(?:d|ments?)|write[\s-]?offs?|derecogni(?:zed|tion)?|sold)\b/.test(s)) return "DISPOSALS_ACCUM_DEPR";
    if (/\b(impair(?:ment)?)\b/.test(s)) return "IMPAIRMENT_PPE";
    if (/\b(fx|foreign\s+exchange|translation|reclass|other\s+adj)\b/.test(s)) return "FX_RECLASS_ACCUM_DEPR";
    if (/\b(depr(?:eciation)?\s+exp(?:ense)?|annual\s+depr|period\s+depr|additions?|provision|charge)\b/.test(s)) return "DEPR_EXPENSE";
    if (/\baccum(?:ulated)?\s+depr(?:eciation)?\b/.test(s)) return "END_ACCUM_DEPR";
  }

  // Explicit Disposals Accum Depr even outside PPE_ACCUM section
  if (/\b(disposals?\s*[-–:]?\s*accum(?:ulated)?\s+depr|accum(?:ulated)?\s+depr(?:eciation)?\s+(?:on|of)\s+(?:disposals?|retirements?|assets?\s+sold))\b/.test(s)) {
    return "DISPOSALS_ACCUM_DEPR";
  }

  // Depreciation Expense (explicit, not combined D&A unless in PP&E schedule without intangibles)
  if (/\b(depr(?:eciation)?\s+exp(?:ense)?|annual\s+depr(?:eciation)?|period\s+depr(?:eciation)?|straight[\s-]?line\s+depr(?:eciation)?)\b/.test(s) && !/\b(accum|amort)\b/.test(s)) {
    return "DEPR_EXPENSE";
  }
  if (/^depreciation$/i.test(s)) {
    return "DEPR_EXPENSE";
  }

  // PP&E Impairment
  if (/\b((?:pp\s*&\s*e|ppe|fixed\s+asset|asset)\s+impair(?:ment)?|impair(?:ment)?\s+(?:loss|charge|write[\s-]?down))\b/.test(s)) {
    return "IMPAIRMENT_PPE";
  }

  // ── 5. Net PP&E (Net Book Value) ──
  if (/\b(net\s+(?:pp\s*&\s*e|ppe|fixed\s+assets?|property[\s,]+plant|book\s+value)|(?:pp\s*&\s*e|ppe|fixed\s+assets?|property[\s,]+plant.*equipment),?\s*net|ending\s+nbv|beginning\s+nbv)\b/.test(s) || (sectionHint === "PPE_NET" && /\b(beg|opening|end|closing)\b/.test(s))) {
    if (/\b(beg(?:inning)?|opening|start(?:ing)?)\b/.test(s)) return "BEG_NET_PPE";
    return "END_NET_PPE";
  }

  // ── 6. Gross PP&E Rollforward ──
  if (/\b(gross\s+(?:pp\s*&\s*e|ppe|fixed\s+assets?|property)|(?:pp\s*&\s*e|ppe|fixed\s+assets?)\s+(?:gross|cost))\b/.test(s) || sectionHint === "PPE_GROSS" || sectionHint === "DEFAULT") {
    if (/\b(beg(?:inning)?|opening|start(?:ing)?)\b/.test(s) && (/\b(gross|cost|pp\s*&\s*e|ppe|fixed\s+asset|balance)\b/.test(s) || sectionHint === "PPE_GROSS")) {
      return "BEG_GROSS_PPE";
    }
    if (/\b(end(?:ing)?|closing)\b/.test(s) && (/\b(gross|cost|pp\s*&\s*e|ppe|fixed\s+asset|balance)\b/.test(s) || sectionHint === "PPE_GROSS")) {
      return "END_GROSS_PPE";
    }
    if (/\b(capex|capital\s+expenditures?|additions?\s*(?:to\s+(?:pp\s*&\s*e|ppe|fixed\s+assets?))?|pp\s*&\s*e\s+additions?|purchases?\s+of\s+(?:pp\s*&\s*e|property))\b/.test(s)) {
      return "CAPEX_ADDITIONS";
    }
    if (sectionHint === "PPE_GROSS" && /^additions?$/i.test(s)) {
      return "CAPEX_ADDITIONS";
    }
    if (/\b(acquisitions?|business\s+combinations?|acquired\s+(?:pp\s*&\s*e|fixed\s+assets?))\b/.test(s)) {
      return "ACQUISITIONS_PPE";
    }
    if (/\b(cip\s+transfers?|transfers?\s+(?:from|in)\s+cip|construction\s+in\s+progress\s+transfers?)\b/.test(s)) {
      return "CIP_TRANSFERS";
    }
    if (/\b(disposals?\s*(?:[-–:]?\s*gross|\s*cost|\s*\/?\s*retirements?)?|retirements?\s*(?:gross|cost)?|cost\s+of\s+(?:disposals?|assets?\s+sold)|gross\s+disposals?)\b/.test(s) && !/\b(accum|nbv|net\s+book|proceeds?|gain|loss)\b/.test(s)) {
      return "DISPOSALS_GROSS_PPE";
    }
    // RT29-09: Require PPE_GROSS section or explicit PP&E/Gross qualifier before classifying generic FX/Reclass/Other Adjustments!
    if ((sectionHint === "PPE_GROSS" || /\b(pp\s*&\s*e|ppe|fixed\s+assets?|gross)\b/.test(s)) && /\b(fx|foreign\s+exchange|translation|reclass(?:ifications?)?|other\s+adj(?:ustments?)?)\b/.test(s)) {
      return "FX_RECLASS_GROSS_PPE";
    }
    if (/\b(gross\s+(?:pp\s*&\s*e|ppe|fixed\s+assets?|property)|(?:pp\s*&\s*e|ppe|fixed\s+assets?)\s+(?:gross|cost))\b/.test(s)) {
      return "END_GROSS_PPE";
    }
  }

  return null;
}

interface ExtractedFaPeriod {
  period: string;
  granularity: PeriodGranularity;
  cells: Partial<Record<FixedAssetSeriesKey, ExtractedFaCell>>;
}

interface SheetFaExtraction {
  sheetName: string;
  currency: string;
  dollarScale: number;
  strongHint: boolean;
  evalErrors: Array<{ ref: FixedAssetCellRef; code: string }>;
  periods: ExtractedFaPeriod[];
  conflicts: Array<{ period: string; key: FixedAssetSeriesKey; existing: ExtractedFaCell; incoming: ExtractedFaCell }>;
}

function setFaCell(
  target: Partial<Record<FixedAssetSeriesKey, ExtractedFaCell>>,
  key: FixedAssetSeriesKey,
  cell: ExtractedFaCell,
  period: string,
  conflicts: SheetFaExtraction["conflicts"],
): void {
  const existing = target[key];
  if (!existing) {
    target[key] = cell;
    return;
  }
  const tol = Math.max(1e-4, Math.abs(existing.value) * 1e-4, Math.max(existing.scale, cell.scale) * 0.01);
  if (Math.abs(existing.value - cell.value) <= tol) {
    existing.extraRefs = [...(existing.extraRefs ?? []), cell.ref];
    return;
  }
  conflicts.push({ period, key, existing, incoming: cell });
}

function extractFaFromSheet(sheet: XlsxSheetModel): SheetFaExtraction {
  const rowsByIdx = new Map<number, XlsxCellModel[]>();
  let maxRow = 0;
  for (const cell of sheet.cells.values()) {
    const arr = rowsByIdx.get(cell.row);
    if (arr) arr.push(cell);
    else rowsByIdx.set(cell.row, [cell]);
    if (cell.row > maxRow) maxRow = cell.row;
  }
  for (const arr of rowsByIdx.values()) arr.sort((a, b) => a.col - b.col);

  // Top-5-row banner scan ONLY for scale & currency (never polluted by data rows!)
  const bannerParts: string[] = [sheet.name];
  for (let r = 1; r <= Math.min(5, maxRow); r++) {
    const row = rowsByIdx.get(r);
    if (!row) continue;
    for (const c of row) {
      const s = getStringFromCell(c);
      if (s) bannerParts.push(s);
    }
  }
  const bannerText = bannerParts.join(" ");
  const dollarScale = detectDollarScale(bannerText);
  const currency = detectSheetCurrency(bannerText);
  const strongHint = SHEET_STRONG_FA_HINT_RE.test(bannerText);

  const evalErrors: Array<{ ref: FixedAssetCellRef; code: string }> = [];
  for (const cell of sheet.cells.values()) {
    const err = getErrorFromCell(cell);
    if (err) {
      evalErrors.push({ ref: { sheet: sheet.name, address: cell.address }, code: err });
    }
  }

  const conflicts: SheetFaExtraction["conflicts"] = [];

  // ── Strategy A: Horizontal layout (periods or asset classes across columns, metrics down rows) ──
  let bestPeriodRow = -1;
  let bestPeriodCols: Array<{ col: number; period: string; granularity: PeriodGranularity }> = [];
  for (let r = 1; r <= Math.min(14, maxRow); r++) {
    const row = rowsByIdx.get(r);
    if (!row) continue;
    const found: Array<{ col: number; period: string; granularity: PeriodGranularity }> = [];
    for (const c of row) {
      const s = getStringFromCell(c);
      if (!s) continue;
      const g = getPeriodGranularity(s);
      if (g) {
        found.push({ col: c.col, period: normLabel(s), granularity: g });
      } else if (isAssetClassColumnHeader(s) || isTotalColumnHeader(s)) {
        found.push({ col: c.col, period: normLabel(s), granularity: "GENERIC" });
      }
    }
    if (found.length > bestPeriodCols.length) {
      bestPeriodCols = found;
      bestPeriodRow = r;
    }
  }

  const horizPeriods: ExtractedFaPeriod[] = [];
  if (bestPeriodCols.length >= 1) {
    const firstDataCol = bestPeriodCols[0]!.col;
    const pMap = new Map<number, ExtractedFaPeriod>();
    for (const pc of bestPeriodCols) {
      const obj: ExtractedFaPeriod = { period: pc.period, granularity: pc.granularity, cells: {} };
      pMap.set(pc.col, obj);
      horizPeriods.push(obj);
    }

    let sectionHint: FixedAssetSectionHint = detectSectionHint(sheet.name) ?? "DEFAULT";
    for (let r = bestPeriodRow + 1; r <= maxRow; r++) {
      const row = rowsByIdx.get(r);
      if (!row || row.length === 0) continue;
      const labelParts: string[] = [];
      let hasNumericInPeriodCols = false;
      for (const c of row) {
        if (c.col < firstDataCol) {
          const s = getStringFromCell(c);
          if (s) labelParts.push(s);
        } else if (pMap.has(c.col) && getNumericFromCell(c) !== null) {
          hasNumericInPeriodCols = true;
        }
      }
      const rawLabel = labelParts.join(" ").trim();
      if (!rawLabel) continue;

      if (!hasNumericInPeriodCols) {
        const nextHint = detectSectionHint(rawLabel);
        if (nextHint) sectionHint = nextHint;
        continue;
      }

      const key = classifyFaLabel(rawLabel, sectionHint);
      if (!key) continue;

      for (const c of row) {
        const pObj = pMap.get(c.col);
        if (!pObj) continue;
        const rawNum = getNumericFromCell(c);
        if (rawNum === null) continue;
        const effScale = NON_DOLLAR_UNIT_KEYS.has(key) ? 1 : dollarScale;
        setFaCell(
          pObj.cells,
          key,
          {
            value: rawNum * effScale,
            rawNumber: rawNum,
            scale: effScale,
            label: rawLabel,
            ref: { sheet: sheet.name, address: c.address, label: rawLabel },
          },
          pObj.period,
          conflicts,
        );
      }
    }
  }

  // ── Strategy B: Vertical layout (metrics across header row, periods/assets down rows) ──
  let bestVertRow = -1;
  let bestVertCols: Array<{ col: number; key: FixedAssetSeriesKey; label: string }> = [];
  for (let r = 1; r <= Math.min(14, maxRow); r++) {
    const row = rowsByIdx.get(r);
    if (!row) continue;
    const matched: Array<{ col: number; key: FixedAssetSeriesKey; label: string }> = [];
    const headerHint = detectSectionHint(sheet.name) ?? "DEFAULT";
    for (const c of row) {
      const s = getStringFromCell(c);
      if (!s) continue;
      const k = classifyFaLabel(s, headerHint);
      if (k) matched.push({ col: c.col, key: k, label: s });
    }
    if (matched.length > bestVertCols.length) {
      bestVertCols = matched;
      bestVertRow = r;
    }
  }

  const vertPeriods: ExtractedFaPeriod[] = [];
  if (bestVertCols.length >= 2) {
    const minMetricCol = Math.min(...bestVertCols.map((m) => m.col));
    const colKeyMap = new Map<number, { key: FixedAssetSeriesKey; label: string }>();
    for (const m of bestVertCols) colKeyMap.set(m.col, { key: m.key, label: m.label });

    for (let r = bestVertRow + 1; r <= maxRow; r++) {
      const row = rowsByIdx.get(r);
      if (!row) continue;
      const labelParts: string[] = [];
      for (const c of row) {
        if (c.col < minMetricCol) {
          const s = getStringFromCell(c);
          if (s) labelParts.push(s);
        }
      }
      const pLabel = labelParts.join(" ").trim();
      if (!pLabel || /^notes?$/i.test(pLabel)) continue;

      const gran = getPeriodGranularity(pLabel) ?? "GENERIC";
      const cells: Partial<Record<FixedAssetSeriesKey, ExtractedFaCell>> = {};
      let count = 0;
      for (const c of row) {
        const meta = colKeyMap.get(c.col);
        if (!meta) continue;
        const rawNum = getNumericFromCell(c);
        if (rawNum === null) continue;
        const effScale = NON_DOLLAR_UNIT_KEYS.has(meta.key) ? 1 : dollarScale;
        setFaCell(
          cells,
          meta.key,
          {
            value: rawNum * effScale,
            rawNumber: rawNum,
            scale: effScale,
            label: meta.label,
            ref: { sheet: sheet.name, address: c.address, label: `${pLabel} — ${meta.label}` },
          },
          pLabel,
          conflicts,
        );
        count++;
      }
      if (count >= 2) {
        vertPeriods.push({ period: pLabel, granularity: gran, cells });
      }
    }
  }

  const countFilled = (ps: ExtractedFaPeriod[]) => ps.reduce((acc, p) => acc + Object.keys(p.cells).length, 0);
  const periods = countFilled(vertPeriods) > countFilled(horizPeriods) ? vertPeriods : horizPeriods;

  return {
    sheetName: sheet.name,
    currency,
    dollarScale,
    strongHint,
    evalErrors,
    periods,
    conflicts,
  };
}

function sheetQualifiesForFaAudit(ex: SheetFaExtraction): boolean {
  const presentKeys = new Set<FixedAssetSeriesKey>();
  for (const p of ex.periods) {
    for (const k of Object.keys(p.cells) as FixedAssetSeriesKey[]) {
      presentKeys.add(k);
    }
  }
  if (presentKeys.size === 0) return ex.strongHint && ex.evalErrors.length > 0;
  let dedicatedCount = 0;
  for (const k of presentKeys) {
    if (DEDICATED_FA_KEYS.has(k)) dedicatedCount++;
  }
  // Strict non-PP&E 3-statement exclusion: plain BS/CF with only END_NET_PPE + CAPEX_ADDITIONS + DEPR_EXPENSE has dedicatedCount === 0!
  if (dedicatedCount >= 2) return true;
  if (ex.strongHint && presentKeys.size >= 2) return true;
  // Gross PP&E + Accum Depr + Net PP&E on the same sheet
  if (
    (presentKeys.has("END_GROSS_PPE") || presentKeys.has("BEG_GROSS_PPE")) &&
    (presentKeys.has("END_ACCUM_DEPR") || presentKeys.has("BEG_ACCUM_DEPR")) &&
    (presentKeys.has("END_NET_PPE") || presentKeys.has("BEG_NET_PPE"))
  ) {
    return true;
  }
  return false;
}

/**
 * Execute Institutional ASC 360 / IAS 16 Fixed Assets (PP&E) & ASC 350 / IAS 38 Intangibles Audit.
 */
export function runFixedAssetsAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: FixedAssetsAuditOptions,
): FixedAssetsAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "fixed_assets_model";
  const warnings: string[] = [];
  const checks: FixedAssetAuditCheck[] = [];

  const pushCheck = (c: Omit<FixedAssetAuditCheck, "id">) => {
    checks.push({ id: `FA-${checks.length + 1}`, ...c });
  };

  const emptyReport = (status: FixedAssetsAuditReport["overallStatus"] = "INCOMPLETE"): FixedAssetsAuditReport => ({
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: "USD",
    overallStatus: status,
    metrics: { standardLabel: "ASC 360 / IAS 16 & ASC 350 / IAS 38", periodCount: 0 },
    schedule: [],
    checks,
    passCount: checks.filter((c) => c.status === "PASS").length,
    warningCount: checks.filter((c) => c.status === "WARNING").length,
    failCount: checks.filter((c) => c.status === "FAIL").length,
    warnings,
  });

  if (!input.xlsxModel) {
    warnings.push("Fixed Assets / Intangibles audit requires an Excel (.xlsx/.csv) workpaper.");
    return emptyReport("INCOMPLETE");
  }

  const extractions = input.xlsxModel.sheets.map(extractFaFromSheet);
  const qualified = extractions.filter(sheetQualifiesForFaAudit);
  if (qualified.length === 0) {
    return emptyReport("INCOMPLETE");
  }

  // Cross-currency multi-sheet guard (never sum USD & EUR tabs!)
  const primarySheet = qualified[0]!;
  const primaryCurrency = primarySheet.currency;
  const compatibleSheets: SheetFaExtraction[] = [];
  for (const s of qualified) {
    if (s.currency !== primaryCurrency) {
      warnings.push(
        `Excluded sheet "${s.sheetName}" (${s.currency}) from cross-sheet Fixed Assets consolidation to prevent mixing currencies with primary currency ${primaryCurrency}.`,
      );
      continue;
    }
    compatibleSheets.push(s);
  }

  // Fail-closed eval errors on any qualified PP&E/Intangibles sheet
  for (const s of compatibleSheets) {
    for (const err of s.evalErrors) {
      pushCheck({
        kind: "PPE_EVAL_ERROR",
        sheet: s.sheetName,
        title: `Formula Error on ${s.sheetName}!${err.ref.address}`,
        status: "FAIL",
        severity: "RED",
        detail: `Excel formula error "${err.code}" detected on Fixed Assets / Intangibles workpaper cell ${s.sheetName}!${err.ref.address}. Resolve before sign-off.`,
        refs: [err.ref],
      });
    }
  }

  // Consolidate periods across compatible sheets (detecting contradictions!)
  const mergedPeriods: ExtractedFaPeriod[] = [];
  const periodByKey = new Map<string, ExtractedFaPeriod>();
  const allConflicts: SheetFaExtraction["conflicts"] = [];
  for (const s of compatibleSheets) {
    allConflicts.push(...s.conflicts);
    for (const p of s.periods) {
      const pKey = p.period.toLowerCase();
      let dest = periodByKey.get(pKey);
      if (!dest) {
        dest = { period: p.period, granularity: p.granularity, cells: {} };
        periodByKey.set(pKey, dest);
        mergedPeriods.push(dest);
      }
      for (const [k, cell] of Object.entries(p.cells) as Array<[FixedAssetSeriesKey, ExtractedFaCell]>) {
        setFaCell(dest.cells, k, cell, dest.period, allConflicts);
      }
    }
  }

  // RT29-12: Map series key to exact check kind & format non-dollar unit keys as years!
  const seriesKeyToCheckKind = (key: FixedAssetSeriesKey): FixedAssetCheckKind => {
    if (key.includes("INTANG") || key.includes("AMORT")) return "INTANGIBLES_ROLLFORWARD";
    if (key.includes("DISPOSAL_PROCEEDS") || key.includes("DISPOSAL_NBV") || key.includes("DISPOSAL_GAIN")) return "PPE_DISPOSAL_GAIN_LOSS_PROOF";
    if (key === "USEFUL_LIFE_YEARS" || key === "SALVAGE_VALUE" || key === "DEPRECIABLE_BASE") return "PPE_USEFUL_LIFE_SL_PROOF";
    if (key.includes("ACCUM_DEPR") || key === "DEPR_EXPENSE" || key === "IMPAIRMENT_PPE") return "PPE_ACCUM_DEPR_ROLLFORWARD";
    if (key.includes("NET_PPE")) return "PPE_NET_BOOK_VALUE_PROOF";
    return "PPE_GROSS_COST_ROLLFORWARD";
  };
  const fmtKeyVal = (key: FixedAssetSeriesKey, val: number): string =>
    NON_DOLLAR_UNIT_KEYS.has(key) ? `${val} yrs` : formatMoney(val, primaryCurrency);

  for (const conf of allConflicts) {
    pushCheck({
      kind: seriesKeyToCheckKind(conf.key),
      sheet: conf.incoming.ref.sheet,
      period: conf.period,
      title: `${conf.period}: Conflicting ${conf.key} Values Across Workpaper`,
      status: "FAIL",
      severity: "RED",
      expectedValue: conf.existing.value,
      actualValue: conf.incoming.value,
      formattedExpected: fmtKeyVal(conf.key, conf.existing.value),
      formattedActual: fmtKeyVal(conf.key, conf.incoming.value),
      detail: `Conflicting values for ${conf.key} in ${conf.period}: ${conf.existing.ref.sheet}!${conf.existing.ref.address} (${fmtKeyVal(conf.key, conf.existing.value)}) vs ${conf.incoming.ref.sheet}!${conf.incoming.ref.address} (${fmtKeyVal(conf.key, conf.incoming.value)}).`,
      refs: [conf.existing.ref, conf.incoming.ref],
    });
  }

  const userMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0
      ? opts.materiality
      : undefined;

  // RT29-11: Floor materiality=0 at IEEE-754 rounding tolerance so 10.1+0.2 === 10.3 never false-fails!
  const moneyTol = (mag: number, cells: Array<ExtractedFaCell | undefined>): number => {
    if (userMat !== undefined) return Math.max(userMat, 1e-9, Math.abs(mag) * 1e-12);
    let maxScale = 1;
    for (const c of cells) {
      if (c && c.scale > maxScale) maxScale = c.scale;
    }
    return Math.max(0.5, maxScale * 0.01, Math.abs(mag) * 1e-4);
  };

  const collectRefs = (...cells: Array<ExtractedFaCell | undefined>): FixedAssetCellRef[] => {
    const out: FixedAssetCellRef[] = [];
    const seen = new Set<string>();
    for (const c of cells) {
      if (!c) continue;
      for (const r of [c.ref, ...(c.extraRefs ?? [])]) {
        const k = `${r.sheet}!${r.address}`;
        if (!seen.has(k)) {
          seen.add(k);
          out.push(r);
        }
      }
    }
    return out;
  };

  // Detect mixed granularity (e.g. Q1..Q4 + FY2024 or Jan..Dec + Total) so carryforward skips summary rollups!
  const hasSubAnnual = mergedPeriods.some((p) => p.granularity === "MONTH" || p.granularity === "QUARTER" || p.granularity === "HALF");
  const isSummaryRollup = (p: ExtractedFaPeriod): boolean => {
    if (/^total\b/i.test(p.period)) return true;
    if (hasSubAnnual && p.granularity === "YEAR") return true;
    return false;
  };
  // RT29-04: Determine asset-class schedule ONLY from non-summary columns (never let a Total column disable carryforward checks!)
  const isAssetClassSchedule = mergedPeriods.some((p) => !isSummaryRollup(p) && isAssetClassColumnHeader(p.period));

  const schedule: FixedAssetPeriodSnapshot[] = [];
  let prevNonSummary: ExtractedFaPeriod | null = null;

  for (let idx = 0; idx < mergedPeriods.length; idx++) {
    const pd = mergedPeriods[idx]!;
    const c = pd.cells;
    const isTotalCol = isSummaryRollup(pd);
    const snapRefs = collectRefs(...Object.values(c));

    schedule.push({
      period: pd.period,
      periodIndex: idx,
      begGrossPpe: c.BEG_GROSS_PPE?.value,
      capexAdditions: c.CAPEX_ADDITIONS?.value,
      acquisitionsPpe: c.ACQUISITIONS_PPE?.value,
      cipTransfers: c.CIP_TRANSFERS?.value,
      disposalsGrossPpe: c.DISPOSALS_GROSS_PPE?.value,
      fxReclassGrossPpe: c.FX_RECLASS_GROSS_PPE?.value,
      endGrossPpe: c.END_GROSS_PPE?.value,
      begAccumDepr: c.BEG_ACCUM_DEPR?.value,
      deprExpense: c.DEPR_EXPENSE?.value,
      disposalsAccumDepr: c.DISPOSALS_ACCUM_DEPR?.value,
      impairmentPpe: c.IMPAIRMENT_PPE?.value,
      fxReclassAccumDepr: c.FX_RECLASS_ACCUM_DEPR?.value,
      endAccumDepr: c.END_ACCUM_DEPR?.value,
      begNetPpe: c.BEG_NET_PPE?.value,
      endNetPpe: c.END_NET_PPE?.value,
      disposalProceeds: c.DISPOSAL_PROCEEDS?.value,
      disposalNbv: c.DISPOSAL_NBV?.value,
      disposalGainLoss: c.DISPOSAL_GAIN_LOSS?.value,
      usefulLifeYears: c.USEFUL_LIFE_YEARS?.value,
      salvageValue: c.SALVAGE_VALUE?.value,
      depreciableBase: c.DEPRECIABLE_BASE?.value,
      begGrossIntangibles: c.BEG_GROSS_INTANG?.value,
      additionsIntangibles: c.ADDITIONS_INTANG?.value,
      disposalsGrossIntangibles: c.DISPOSALS_GROSS_INTANG?.value,
      fxReclassGrossIntangibles: c.FX_RECLASS_GROSS_INTANG?.value,
      endGrossIntangibles: c.END_GROSS_INTANG?.value,
      begAccumAmort: c.BEG_ACCUM_AMORT?.value,
      amortExpense: c.AMORT_EXPENSE?.value,
      disposalsAccumAmort: c.DISPOSALS_ACCUM_AMORT?.value,
      impairmentIntangibles: c.IMPAIRMENT_INTANG?.value,
      fxReclassAccumAmort: c.FX_RECLASS_ACCUM_AMORT?.value,
      endAccumAmort: c.END_ACCUM_AMORT?.value,
      begNetIntangibles: c.BEG_NET_INTANG?.value,
      endNetIntangibles: c.END_NET_INTANG?.value,
      refs: snapRefs,
    });

    // ── 1. Gross PP&E Cost Rollforward (ASC 360-10-50-1) ──
    if (c.BEG_GROSS_PPE && c.END_GROSS_PPE) {
      const add = c.CAPEX_ADDITIONS?.value ?? 0;
      const acq = c.ACQUISITIONS_PPE?.value ?? 0;
      const cip = c.CIP_TRANSFERS?.value ?? 0;
      const dispAbs = c.DISPOSALS_GROSS_PPE ? Math.abs(c.DISPOSALS_GROSS_PPE.value) : 0;
      const fx = c.FX_RECLASS_GROSS_PPE?.value ?? 0;
      const expectedEnd = c.BEG_GROSS_PPE.value + add + acq + cip - dispAbs + fx;
      const tol = moneyTol(Math.max(Math.abs(expectedEnd), Math.abs(c.END_GROSS_PPE.value)), [
        c.BEG_GROSS_PPE,
        c.CAPEX_ADDITIONS,
        c.ACQUISITIONS_PPE,
        c.CIP_TRANSFERS,
        c.DISPOSALS_GROSS_PPE,
        c.FX_RECLASS_GROSS_PPE,
        c.END_GROSS_PPE,
      ]);
      const diff = c.END_GROSS_PPE.value - expectedEnd;
      const ok = Math.abs(diff) <= tol && c.BEG_GROSS_PPE.value >= -tol && c.END_GROSS_PPE.value >= -tol;
      pushCheck({
        kind: "PPE_GROSS_COST_ROLLFORWARD",
        sheet: c.END_GROSS_PPE.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Gross PP&E Cost Rollforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expectedEnd,
        actualValue: c.END_GROSS_PPE.value,
        formattedExpected: formatMoney(expectedEnd, primaryCurrency),
        formattedActual: formatMoney(c.END_GROSS_PPE.value, primaryCurrency),
        detail: ok
          ? `Ending Gross PP&E (${formatMoney(c.END_GROSS_PPE.value, primaryCurrency)}) reconciles exactly: Beg ${formatMoney(c.BEG_GROSS_PPE.value, primaryCurrency)} + Additions ${formatMoney(add + acq + cip, primaryCurrency)} - Disposals ${formatMoney(dispAbs, primaryCurrency)}${fx !== 0 ? ` + FX/Reclass ${formatMoney(fx, primaryCurrency)}` : ""}.`
          : `Gross PP&E rollforward break of ${formatMoney(diff, primaryCurrency)} (expected ${formatMoney(expectedEnd, primaryCurrency)}, reported ${formatMoney(c.END_GROSS_PPE.value, primaryCurrency)}).`,
        refs: collectRefs(
          c.BEG_GROSS_PPE,
          c.CAPEX_ADDITIONS,
          c.ACQUISITIONS_PPE,
          c.CIP_TRANSFERS,
          c.DISPOSALS_GROSS_PPE,
          c.FX_RECLASS_GROSS_PPE,
          c.END_GROSS_PPE,
        ),
      });
    }

    // RT29-11: Run negative CapEx domain check whenever CAPEX_ADDITIONS is present (even without BEG_GROSS_PPE)!
    if (c.CAPEX_ADDITIONS) {
      const capTol = moneyTol(Math.abs(c.CAPEX_ADDITIONS.value), [c.CAPEX_ADDITIONS]);
      if (c.CAPEX_ADDITIONS.value < -capTol) {
        pushCheck({
          kind: "PPE_GROSS_COST_ROLLFORWARD",
          sheet: c.CAPEX_ADDITIONS.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Negative CapEx / PP&E Additions`,
          status: "FAIL",
          severity: "RED",
          expectedValue: 0,
          actualValue: c.CAPEX_ADDITIONS.value,
          formattedExpected: `>= ${formatMoney(0, primaryCurrency)}`,
          formattedActual: formatMoney(c.CAPEX_ADDITIONS.value, primaryCurrency),
          detail: `PP&E Additions/CapEx (${formatMoney(c.CAPEX_ADDITIONS.value, primaryCurrency)}) is negative — asset disposals or reclassifications must be reported on their own rollforward lines.`,
          refs: collectRefs(c.CAPEX_ADDITIONS),
        });
      }
    }

    // Inter-period Gross PP&E carryforward (only for time-series periods, not asset-class columns!)
    if (!isAssetClassSchedule && !isTotalCol && prevNonSummary?.cells.END_GROSS_PPE && c.BEG_GROSS_PPE) {
      const prevEnd = prevNonSummary.cells.END_GROSS_PPE;
      const tol = moneyTol(Math.max(Math.abs(prevEnd.value), Math.abs(c.BEG_GROSS_PPE.value)), [prevEnd, c.BEG_GROSS_PPE]);
      const diff = c.BEG_GROSS_PPE.value - prevEnd.value;
      const ok = Math.abs(diff) <= tol;
      pushCheck({
        kind: "PPE_GROSS_COST_ROLLFORWARD",
        sheet: c.BEG_GROSS_PPE.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Gross PP&E Opening Carryforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: prevEnd.value,
        actualValue: c.BEG_GROSS_PPE.value,
        formattedExpected: formatMoney(prevEnd.value, primaryCurrency),
        formattedActual: formatMoney(c.BEG_GROSS_PPE.value, primaryCurrency),
        detail: ok
          ? `Beginning Gross PP&E (${formatMoney(c.BEG_GROSS_PPE.value, primaryCurrency)}) ties to prior ${prevNonSummary.period} Ending Gross PP&E.`
          : `Gross PP&E opening carryforward break of ${formatMoney(diff, primaryCurrency)}: ${pd.period} Beginning (${formatMoney(c.BEG_GROSS_PPE.value, primaryCurrency)}) != ${prevNonSummary.period} Ending (${formatMoney(prevEnd.value, primaryCurrency)}).`,
        refs: collectRefs(prevEnd, c.BEG_GROSS_PPE),
      });
    }

    // ── 2. Accumulated Depreciation Rollforward & Ceiling (ASC 360-10-50-1) ──
    if (c.BEG_ACCUM_DEPR && c.END_ACCUM_DEPR) {
      const isContraNeg = c.BEG_ACCUM_DEPR.value <= 0 && c.END_ACCUM_DEPR.value <= 0 && (c.BEG_ACCUM_DEPR.value < 0 || c.END_ACCUM_DEPR.value < 0);
      const signFlip = (c.BEG_ACCUM_DEPR.value > 0 && c.END_ACCUM_DEPR.value < 0) || (c.BEG_ACCUM_DEPR.value < 0 && c.END_ACCUM_DEPR.value > 0);
      const begMag = Math.abs(c.BEG_ACCUM_DEPR.value);
      const endMag = Math.abs(c.END_ACCUM_DEPR.value);
      const deprMag = c.DEPR_EXPENSE ? Math.abs(c.DEPR_EXPENSE.value) : 0;
      const dispAccumMag = c.DISPOSALS_ACCUM_DEPR ? Math.abs(c.DISPOSALS_ACCUM_DEPR.value) : 0;
      const impMag = c.IMPAIRMENT_PPE ? Math.abs(c.IMPAIRMENT_PPE.value) : 0;
      const fxRaw = c.FX_RECLASS_ACCUM_DEPR?.value ?? 0;
      const fxInBalanceSign = isContraNeg ? -fxRaw : fxRaw;
      const expectedEndMag = begMag + deprMag + impMag - dispAccumMag + fxInBalanceSign;
      const expectedEndSigned = isContraNeg ? -expectedEndMag : expectedEndMag;
      const tol = moneyTol(Math.max(expectedEndMag, endMag), [
        c.BEG_ACCUM_DEPR,
        c.DEPR_EXPENSE,
        c.DISPOSALS_ACCUM_DEPR,
        c.IMPAIRMENT_PPE,
        c.FX_RECLASS_ACCUM_DEPR,
        c.END_ACCUM_DEPR,
      ]);
      const diff = c.END_ACCUM_DEPR.value - expectedEndSigned;
      const ok = !signFlip && Math.abs(diff) <= tol && expectedEndMag >= -tol;
      pushCheck({
        kind: "PPE_ACCUM_DEPR_ROLLFORWARD",
        sheet: c.END_ACCUM_DEPR.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Accumulated Depreciation Rollforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expectedEndSigned,
        actualValue: c.END_ACCUM_DEPR.value,
        formattedExpected: formatMoney(expectedEndSigned, primaryCurrency),
        formattedActual: formatMoney(c.END_ACCUM_DEPR.value, primaryCurrency),
        detail: signFlip
          ? `Accumulated Depreciation flipped sign mid-period (Beg ${formatMoney(c.BEG_ACCUM_DEPR.value, primaryCurrency)} -> End ${formatMoney(c.END_ACCUM_DEPR.value, primaryCurrency)}).`
          : ok
            ? `Ending Accumulated Depreciation (${formatMoney(c.END_ACCUM_DEPR.value, primaryCurrency)}) reconciles exactly: Beg ${formatMoney(begMag, primaryCurrency)} + Depr ${formatMoney(deprMag, primaryCurrency)}${impMag > 0 ? ` + Impairment ${formatMoney(impMag, primaryCurrency)}` : ""} - Disposals Accum ${formatMoney(dispAccumMag, primaryCurrency)}.`
            : `Accumulated Depreciation rollforward break of ${formatMoney(diff, primaryCurrency)} (expected ${formatMoney(expectedEndSigned, primaryCurrency)}, reported ${formatMoney(c.END_ACCUM_DEPR.value, primaryCurrency)}).`,
        refs: collectRefs(
          c.BEG_ACCUM_DEPR,
          c.DEPR_EXPENSE,
          c.DISPOSALS_ACCUM_DEPR,
          c.IMPAIRMENT_PPE,
          c.FX_RECLASS_ACCUM_DEPR,
          c.END_ACCUM_DEPR,
        ),
      });
    }

    // Inter-period Accum Depr carryforward
    if (!isAssetClassSchedule && !isTotalCol && prevNonSummary?.cells.END_ACCUM_DEPR && c.BEG_ACCUM_DEPR) {
      const prevEnd = prevNonSummary.cells.END_ACCUM_DEPR;
      const tol = moneyTol(Math.max(Math.abs(prevEnd.value), Math.abs(c.BEG_ACCUM_DEPR.value)), [prevEnd, c.BEG_ACCUM_DEPR]);
      const diff = c.BEG_ACCUM_DEPR.value - prevEnd.value;
      const ok = Math.abs(diff) <= tol;
      pushCheck({
        kind: "PPE_ACCUM_DEPR_ROLLFORWARD",
        sheet: c.BEG_ACCUM_DEPR.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Accumulated Depreciation Opening Carryforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: prevEnd.value,
        actualValue: c.BEG_ACCUM_DEPR.value,
        formattedExpected: formatMoney(prevEnd.value, primaryCurrency),
        formattedActual: formatMoney(c.BEG_ACCUM_DEPR.value, primaryCurrency),
        detail: ok
          ? `Beginning Accumulated Depreciation (${formatMoney(c.BEG_ACCUM_DEPR.value, primaryCurrency)}) ties to prior ${prevNonSummary.period} Ending.`
          : `Accumulated Depreciation opening carryforward break of ${formatMoney(diff, primaryCurrency)} (${pd.period} Beg ${formatMoney(c.BEG_ACCUM_DEPR.value, primaryCurrency)} != ${prevNonSummary.period} End ${formatMoney(prevEnd.value, primaryCurrency)}).`,
        refs: collectRefs(prevEnd, c.BEG_ACCUM_DEPR),
      });
    }

    // Accumulated Depreciation Ceiling (`0 <= |Accum Depr| <= Gross PP&E`)
    if (c.END_GROSS_PPE && c.END_ACCUM_DEPR) {
      const accumMag = Math.abs(c.END_ACCUM_DEPR.value);
      const tol = moneyTol(Math.max(Math.abs(c.END_GROSS_PPE.value), accumMag), [c.END_GROSS_PPE, c.END_ACCUM_DEPR]);
      const ok = accumMag <= c.END_GROSS_PPE.value + tol && c.END_GROSS_PPE.value >= -tol;
      pushCheck({
        kind: "PPE_ACCUM_DEPR_ROLLFORWARD",
        sheet: c.END_ACCUM_DEPR.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Accumulated Depreciation Ceiling Proof`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: c.END_GROSS_PPE.value,
        actualValue: accumMag,
        formattedExpected: `<= ${formatMoney(c.END_GROSS_PPE.value, primaryCurrency)}`,
        formattedActual: formatMoney(accumMag, primaryCurrency),
        detail: ok
          ? `Ending Accumulated Depreciation (${formatMoney(accumMag, primaryCurrency)}) is within Ending Gross PP&E ceiling (${formatMoney(c.END_GROSS_PPE.value, primaryCurrency)}).`
          : `Over-depreciation detected! Ending Accumulated Depreciation (${formatMoney(accumMag, primaryCurrency)}) exceeds Ending Gross PP&E (${formatMoney(c.END_GROSS_PPE.value, primaryCurrency)}) by ${formatMoney(accumMag - c.END_GROSS_PPE.value, primaryCurrency)}.`,
        refs: collectRefs(c.END_GROSS_PPE, c.END_ACCUM_DEPR),
      });
    }

    // ── 3. Net Book Value (NBV) Proof (ASC 360-10-35) ──
    if (c.BEG_GROSS_PPE && c.BEG_ACCUM_DEPR && c.BEG_NET_PPE) {
      const expectedBegNet = c.BEG_GROSS_PPE.value - Math.abs(c.BEG_ACCUM_DEPR.value);
      const tol = moneyTol(Math.max(Math.abs(expectedBegNet), Math.abs(c.BEG_NET_PPE.value)), [c.BEG_GROSS_PPE, c.BEG_ACCUM_DEPR, c.BEG_NET_PPE]);
      const diff = c.BEG_NET_PPE.value - expectedBegNet;
      const ok = Math.abs(diff) <= tol && c.BEG_NET_PPE.value >= -tol;
      pushCheck({
        kind: "PPE_NET_BOOK_VALUE_PROOF",
        sheet: c.BEG_NET_PPE.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Beginning Net PP&E (NBV) Tie-Out`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expectedBegNet,
        actualValue: c.BEG_NET_PPE.value,
        formattedExpected: formatMoney(expectedBegNet, primaryCurrency),
        formattedActual: formatMoney(c.BEG_NET_PPE.value, primaryCurrency),
        detail: ok
          ? `Beginning Net PP&E (${formatMoney(c.BEG_NET_PPE.value, primaryCurrency)}) equals Gross (${formatMoney(c.BEG_GROSS_PPE.value, primaryCurrency)}) - Accum Depr (${formatMoney(Math.abs(c.BEG_ACCUM_DEPR.value), primaryCurrency)}).`
          : `Beginning Net PP&E tie-out break of ${formatMoney(diff, primaryCurrency)} (expected ${formatMoney(expectedBegNet, primaryCurrency)}, reported ${formatMoney(c.BEG_NET_PPE.value, primaryCurrency)}).`,
        refs: collectRefs(c.BEG_GROSS_PPE, c.BEG_ACCUM_DEPR, c.BEG_NET_PPE),
      });
    }

    if (c.END_GROSS_PPE && c.END_ACCUM_DEPR && c.END_NET_PPE) {
      const expectedEndNet = c.END_GROSS_PPE.value - Math.abs(c.END_ACCUM_DEPR.value);
      const tol = moneyTol(Math.max(Math.abs(expectedEndNet), Math.abs(c.END_NET_PPE.value)), [c.END_GROSS_PPE, c.END_ACCUM_DEPR, c.END_NET_PPE]);
      const diff = c.END_NET_PPE.value - expectedEndNet;
      const ok = Math.abs(diff) <= tol && c.END_NET_PPE.value >= -tol;
      pushCheck({
        kind: "PPE_NET_BOOK_VALUE_PROOF",
        sheet: c.END_NET_PPE.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Ending Net PP&E (NBV) Tie-Out`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expectedEndNet,
        actualValue: c.END_NET_PPE.value,
        formattedExpected: formatMoney(expectedEndNet, primaryCurrency),
        formattedActual: formatMoney(c.END_NET_PPE.value, primaryCurrency),
        detail: ok
          ? `Ending Net PP&E (${formatMoney(c.END_NET_PPE.value, primaryCurrency)}) equals Gross PP&E (${formatMoney(c.END_GROSS_PPE.value, primaryCurrency)}) - Accum Depr (${formatMoney(Math.abs(c.END_ACCUM_DEPR.value), primaryCurrency)}).`
          : `Ending Net PP&E tie-out break of ${formatMoney(diff, primaryCurrency)} (expected ${formatMoney(expectedEndNet, primaryCurrency)}, reported ${formatMoney(c.END_NET_PPE.value, primaryCurrency)}).`,
        refs: collectRefs(c.END_GROSS_PPE, c.END_ACCUM_DEPR, c.END_NET_PPE),
      });
    } else if (c.BEG_NET_PPE && c.END_NET_PPE && (c.CAPEX_ADDITIONS || c.DEPR_EXPENSE)) {
      // Direct Net PP&E Rollforward when Gross/Accum breakdown is omitted
      const add = (c.CAPEX_ADDITIONS?.value ?? 0) + (c.ACQUISITIONS_PPE?.value ?? 0) + (c.CIP_TRANSFERS?.value ?? 0);
      const depr = c.DEPR_EXPENSE ? Math.abs(c.DEPR_EXPENSE.value) : 0;
      const imp = c.IMPAIRMENT_PPE ? Math.abs(c.IMPAIRMENT_PPE.value) : 0;
      const dispNbv =
        c.DISPOSAL_NBV !== undefined
          ? Math.abs(c.DISPOSAL_NBV.value)
          : c.DISPOSALS_GROSS_PPE
            ? Math.abs(c.DISPOSALS_GROSS_PPE.value) - (c.DISPOSALS_ACCUM_DEPR ? Math.abs(c.DISPOSALS_ACCUM_DEPR.value) : 0)
            : 0;
      const fx = c.FX_RECLASS_GROSS_PPE?.value ?? 0;
      const expectedEndNet = c.BEG_NET_PPE.value + add - depr - dispNbv - imp + fx;
      // RT29-06: Include ALL contributing cells in tolerance & refs for Direct Net PP&E Rollforward!
      const tol = moneyTol(Math.max(Math.abs(expectedEndNet), Math.abs(c.END_NET_PPE.value)), [
        c.BEG_NET_PPE,
        c.CAPEX_ADDITIONS,
        c.ACQUISITIONS_PPE,
        c.CIP_TRANSFERS,
        c.DEPR_EXPENSE,
        c.DISPOSAL_NBV,
        c.DISPOSALS_GROSS_PPE,
        c.DISPOSALS_ACCUM_DEPR,
        c.IMPAIRMENT_PPE,
        c.FX_RECLASS_GROSS_PPE,
        c.END_NET_PPE,
      ]);
      const diff = c.END_NET_PPE.value - expectedEndNet;
      const ok = Math.abs(diff) <= tol && c.END_NET_PPE.value >= -tol;
      pushCheck({
        kind: "PPE_NET_BOOK_VALUE_PROOF",
        sheet: c.END_NET_PPE.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Direct Net PP&E Rollforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expectedEndNet,
        actualValue: c.END_NET_PPE.value,
        formattedExpected: formatMoney(expectedEndNet, primaryCurrency),
        formattedActual: formatMoney(c.END_NET_PPE.value, primaryCurrency),
        detail: ok
          ? `Ending Net PP&E (${formatMoney(c.END_NET_PPE.value, primaryCurrency)}) reconciles via direct NBV bridge (Beg + CapEx - Depr - Disposal NBV - Impairment).`
          : `Direct Net PP&E bridge break of ${formatMoney(diff, primaryCurrency)} (expected ${formatMoney(expectedEndNet, primaryCurrency)}, reported ${formatMoney(c.END_NET_PPE.value, primaryCurrency)}).`,
        refs: collectRefs(
          c.BEG_NET_PPE,
          c.CAPEX_ADDITIONS,
          c.ACQUISITIONS_PPE,
          c.CIP_TRANSFERS,
          c.DEPR_EXPENSE,
          c.DISPOSAL_NBV,
          c.DISPOSALS_GROSS_PPE,
          c.DISPOSALS_ACCUM_DEPR,
          c.IMPAIRMENT_PPE,
          c.FX_RECLASS_GROSS_PPE,
          c.END_NET_PPE,
        ),
      });
    }

    // ── 4. Disposals & Retirements Gain / (Loss) Proof (ASC 360-10-40-5) ──
    const dispGrossAbs = c.DISPOSALS_GROSS_PPE ? Math.abs(c.DISPOSALS_GROSS_PPE.value) : undefined;
    const dispAccumAbs = c.DISPOSALS_ACCUM_DEPR ? Math.abs(c.DISPOSALS_ACCUM_DEPR.value) : undefined;
    let derivedDispNbv: number | undefined;

    if (dispGrossAbs !== undefined && dispAccumAbs !== undefined) {
      derivedDispNbv = dispGrossAbs - dispAccumAbs;
      const tol = moneyTol(Math.max(dispGrossAbs, dispAccumAbs), [c.DISPOSALS_GROSS_PPE, c.DISPOSALS_ACCUM_DEPR, c.DISPOSAL_NBV]);
      if (dispAccumAbs > dispGrossAbs + tol) {
        pushCheck({
          kind: "PPE_DISPOSAL_GAIN_LOSS_PROOF",
          sheet: c.DISPOSALS_ACCUM_DEPR!.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Disposals Accum Depr Exceeds Gross Cost`,
          status: "FAIL",
          severity: "RED",
          expectedValue: dispGrossAbs,
          actualValue: dispAccumAbs,
          formattedExpected: `<= ${formatMoney(dispGrossAbs, primaryCurrency)}`,
          formattedActual: formatMoney(dispAccumAbs, primaryCurrency),
          detail: `Accumulated Depreciation derecognized on disposal (${formatMoney(dispAccumAbs, primaryCurrency)}) exceeds Gross Cost of disposed assets (${formatMoney(dispGrossAbs, primaryCurrency)}).`,
          refs: collectRefs(c.DISPOSALS_GROSS_PPE, c.DISPOSALS_ACCUM_DEPR),
        });
      }
      if (c.DISPOSAL_NBV !== undefined) {
        const diff = Math.abs(c.DISPOSAL_NBV.value) - derivedDispNbv;
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "PPE_DISPOSAL_GAIN_LOSS_PROOF",
          sheet: c.DISPOSAL_NBV.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Net Book Value of Disposed Assets`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: derivedDispNbv,
          actualValue: Math.abs(c.DISPOSAL_NBV.value),
          formattedExpected: formatMoney(derivedDispNbv, primaryCurrency),
          formattedActual: formatMoney(Math.abs(c.DISPOSAL_NBV.value), primaryCurrency),
          detail: ok
            ? `Disposal NBV (${formatMoney(Math.abs(c.DISPOSAL_NBV.value), primaryCurrency)}) equals Gross Cost Disposed (${formatMoney(dispGrossAbs, primaryCurrency)}) - Accum Depr Removed (${formatMoney(dispAccumAbs, primaryCurrency)}).`
            : `Disposal NBV mismatch of ${formatMoney(diff, primaryCurrency)} (expected ${formatMoney(derivedDispNbv, primaryCurrency)}, reported ${formatMoney(Math.abs(c.DISPOSAL_NBV.value), primaryCurrency)}).`,
          refs: collectRefs(c.DISPOSALS_GROSS_PPE, c.DISPOSALS_ACCUM_DEPR, c.DISPOSAL_NBV),
        });
      }
    }

    const effectiveDispNbv = c.DISPOSAL_NBV !== undefined ? Math.abs(c.DISPOSAL_NBV.value) : derivedDispNbv;
    if (c.DISPOSAL_PROCEEDS !== undefined && effectiveDispNbv !== undefined && c.DISPOSAL_GAIN_LOSS !== undefined) {
      const expectedGainLoss = c.DISPOSAL_PROCEEDS.value - effectiveDispNbv;
      const tol = moneyTol(Math.max(Math.abs(c.DISPOSAL_PROCEEDS.value), Math.abs(effectiveDispNbv), Math.abs(c.DISPOSAL_GAIN_LOSS.value)), [
        c.DISPOSAL_PROCEEDS,
        c.DISPOSAL_NBV,
        c.DISPOSALS_GROSS_PPE,
        c.DISPOSALS_ACCUM_DEPR,
        c.DISPOSAL_GAIN_LOSS,
      ]);
      const diff = c.DISPOSAL_GAIN_LOSS.value - expectedGainLoss;
      const ok = Math.abs(diff) <= tol;
      pushCheck({
        kind: "PPE_DISPOSAL_GAIN_LOSS_PROOF",
        sheet: c.DISPOSAL_GAIN_LOSS.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Gain / (Loss) on Asset Disposal Proof`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expectedGainLoss,
        actualValue: c.DISPOSAL_GAIN_LOSS.value,
        formattedExpected: formatMoney(expectedGainLoss, primaryCurrency),
        formattedActual: formatMoney(c.DISPOSAL_GAIN_LOSS.value, primaryCurrency),
        detail: ok
          ? `Gain/(Loss) on Disposal (${formatMoney(c.DISPOSAL_GAIN_LOSS.value, primaryCurrency)}) matches Proceeds (${formatMoney(c.DISPOSAL_PROCEEDS.value, primaryCurrency)}) - Disposal NBV (${formatMoney(effectiveDispNbv, primaryCurrency)}).`
          : `Disposal Gain/(Loss) break of ${formatMoney(diff, primaryCurrency)}: Proceeds (${formatMoney(c.DISPOSAL_PROCEEDS.value, primaryCurrency)}) - NBV (${formatMoney(effectiveDispNbv, primaryCurrency)}) = ${formatMoney(expectedGainLoss, primaryCurrency)}, reported ${formatMoney(c.DISPOSAL_GAIN_LOSS.value, primaryCurrency)}.`,
        refs: collectRefs(c.DISPOSAL_PROCEEDS, c.DISPOSAL_NBV, c.DISPOSALS_GROSS_PPE, c.DISPOSALS_ACCUM_DEPR, c.DISPOSAL_GAIN_LOSS),
      });
    }

    // ── 5. ASC 350 / IAS 38 Intangibles Rollforward ──
    if (c.BEG_GROSS_INTANG && c.END_GROSS_INTANG) {
      const add = c.ADDITIONS_INTANG?.value ?? 0;
      const dispAbs = c.DISPOSALS_GROSS_INTANG ? Math.abs(c.DISPOSALS_GROSS_INTANG.value) : 0;
      const fx = c.FX_RECLASS_GROSS_INTANG?.value ?? 0;
      const expectedEnd = c.BEG_GROSS_INTANG.value + add - dispAbs + fx;
      const tol = moneyTol(Math.max(Math.abs(expectedEnd), Math.abs(c.END_GROSS_INTANG.value)), [
        c.BEG_GROSS_INTANG,
        c.ADDITIONS_INTANG,
        c.DISPOSALS_GROSS_INTANG,
        c.FX_RECLASS_GROSS_INTANG,
        c.END_GROSS_INTANG,
      ]);
      const diff = c.END_GROSS_INTANG.value - expectedEnd;
      const ok = Math.abs(diff) <= tol && c.END_GROSS_INTANG.value >= -tol;
      pushCheck({
        kind: "INTANGIBLES_ROLLFORWARD",
        sheet: c.END_GROSS_INTANG.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Gross Intangibles Cost Rollforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expectedEnd,
        actualValue: c.END_GROSS_INTANG.value,
        formattedExpected: formatMoney(expectedEnd, primaryCurrency),
        formattedActual: formatMoney(c.END_GROSS_INTANG.value, primaryCurrency),
        detail: ok
          ? `Ending Gross Intangibles (${formatMoney(c.END_GROSS_INTANG.value, primaryCurrency)}) reconciles exactly (Beg + Additions - Disposals).`
          : `Gross Intangibles rollforward break of ${formatMoney(diff, primaryCurrency)} (expected ${formatMoney(expectedEnd, primaryCurrency)}, reported ${formatMoney(c.END_GROSS_INTANG.value, primaryCurrency)}).`,
        refs: collectRefs(c.BEG_GROSS_INTANG, c.ADDITIONS_INTANG, c.DISPOSALS_GROSS_INTANG, c.FX_RECLASS_GROSS_INTANG, c.END_GROSS_INTANG),
      });
    }

    if (c.BEG_ACCUM_AMORT && c.END_ACCUM_AMORT) {
      const isContraNeg = c.BEG_ACCUM_AMORT.value <= 0 && c.END_ACCUM_AMORT.value <= 0 && (c.BEG_ACCUM_AMORT.value < 0 || c.END_ACCUM_AMORT.value < 0);
      const signFlip = (c.BEG_ACCUM_AMORT.value > 0 && c.END_ACCUM_AMORT.value < 0) || (c.BEG_ACCUM_AMORT.value < 0 && c.END_ACCUM_AMORT.value > 0);
      const begMag = Math.abs(c.BEG_ACCUM_AMORT.value);
      const endMag = Math.abs(c.END_ACCUM_AMORT.value);
      const amortMag = c.AMORT_EXPENSE ? Math.abs(c.AMORT_EXPENSE.value) : 0;
      const dispMag = c.DISPOSALS_ACCUM_AMORT ? Math.abs(c.DISPOSALS_ACCUM_AMORT.value) : 0;
      const impMag = c.IMPAIRMENT_INTANG ? Math.abs(c.IMPAIRMENT_INTANG.value) : 0;
      const fxRaw = c.FX_RECLASS_ACCUM_AMORT?.value ?? 0;
      const expectedEndMag = begMag + amortMag + impMag - dispMag + (isContraNeg ? -fxRaw : fxRaw);
      const expectedEndSigned = isContraNeg ? -expectedEndMag : expectedEndMag;
      const tol = moneyTol(Math.max(expectedEndMag, endMag), [
        c.BEG_ACCUM_AMORT,
        c.AMORT_EXPENSE,
        c.DISPOSALS_ACCUM_AMORT,
        c.IMPAIRMENT_INTANG,
        c.FX_RECLASS_ACCUM_AMORT,
        c.END_ACCUM_AMORT,
      ]);
      const diff = c.END_ACCUM_AMORT.value - expectedEndSigned;
      const ok = !signFlip && Math.abs(diff) <= tol && expectedEndMag >= -tol;
      pushCheck({
        kind: "INTANGIBLES_ROLLFORWARD",
        sheet: c.END_ACCUM_AMORT.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Accumulated Amortization Rollforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expectedEndSigned,
        actualValue: c.END_ACCUM_AMORT.value,
        formattedExpected: formatMoney(expectedEndSigned, primaryCurrency),
        formattedActual: formatMoney(c.END_ACCUM_AMORT.value, primaryCurrency),
        detail: ok
          ? `Ending Accumulated Amortization (${formatMoney(c.END_ACCUM_AMORT.value, primaryCurrency)}) reconciles exactly.`
          : `Accumulated Amortization rollforward break of ${formatMoney(diff, primaryCurrency)} (expected ${formatMoney(expectedEndSigned, primaryCurrency)}, reported ${formatMoney(c.END_ACCUM_AMORT.value, primaryCurrency)}).`,
        refs: collectRefs(c.BEG_ACCUM_AMORT, c.AMORT_EXPENSE, c.DISPOSALS_ACCUM_AMORT, c.IMPAIRMENT_INTANG, c.FX_RECLASS_ACCUM_AMORT, c.END_ACCUM_AMORT),
      });
    }

    // RT29-06: Beginning Net Intangibles tie-out (`Beg Net === Beg Gross - |Beg Accum Amort|`)!
    if (c.BEG_GROSS_INTANG && c.BEG_ACCUM_AMORT && c.BEG_NET_INTANG) {
      const begAccumMag = Math.abs(c.BEG_ACCUM_AMORT.value);
      const expectedBegNet = c.BEG_GROSS_INTANG.value - begAccumMag;
      const tol = moneyTol(Math.max(Math.abs(expectedBegNet), Math.abs(c.BEG_NET_INTANG.value)), [c.BEG_GROSS_INTANG, c.BEG_ACCUM_AMORT, c.BEG_NET_INTANG]);
      const diff = c.BEG_NET_INTANG.value - expectedBegNet;
      const ok = Math.abs(diff) <= tol && c.BEG_NET_INTANG.value >= -tol;
      pushCheck({
        kind: "INTANGIBLES_ROLLFORWARD",
        sheet: c.BEG_NET_INTANG.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Beginning Net Intangibles Tie-Out`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expectedBegNet,
        actualValue: c.BEG_NET_INTANG.value,
        formattedExpected: formatMoney(expectedBegNet, primaryCurrency),
        formattedActual: formatMoney(c.BEG_NET_INTANG.value, primaryCurrency),
        detail: ok
          ? `Beginning Net Intangibles (${formatMoney(c.BEG_NET_INTANG.value, primaryCurrency)}) equals Beg Gross (${formatMoney(c.BEG_GROSS_INTANG.value, primaryCurrency)}) - Beg Accum Amort (${formatMoney(begAccumMag, primaryCurrency)}).`
          : `Beginning Net Intangibles tie-out break of ${formatMoney(diff, primaryCurrency)} (expected ${formatMoney(expectedBegNet, primaryCurrency)}, reported ${formatMoney(c.BEG_NET_INTANG.value, primaryCurrency)}).`,
        refs: collectRefs(c.BEG_GROSS_INTANG, c.BEG_ACCUM_AMORT, c.BEG_NET_INTANG),
      });
    }

    if (c.END_GROSS_INTANG && c.END_ACCUM_AMORT) {
      const accumMag = Math.abs(c.END_ACCUM_AMORT.value);
      const tol = moneyTol(Math.max(Math.abs(c.END_GROSS_INTANG.value), accumMag), [c.END_GROSS_INTANG, c.END_ACCUM_AMORT, c.END_NET_INTANG]);
      if (accumMag > c.END_GROSS_INTANG.value + tol) {
        pushCheck({
          kind: "INTANGIBLES_ROLLFORWARD",
          sheet: c.END_ACCUM_AMORT.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Accumulated Amortization Ceiling Breach`,
          status: "FAIL",
          severity: "RED",
          expectedValue: c.END_GROSS_INTANG.value,
          actualValue: accumMag,
          formattedExpected: `<= ${formatMoney(c.END_GROSS_INTANG.value, primaryCurrency)}`,
          formattedActual: formatMoney(accumMag, primaryCurrency),
          detail: `Ending Accumulated Amortization (${formatMoney(accumMag, primaryCurrency)}) exceeds Ending Gross Intangibles (${formatMoney(c.END_GROSS_INTANG.value, primaryCurrency)}).`,
          refs: collectRefs(c.END_GROSS_INTANG, c.END_ACCUM_AMORT),
        });
      }
      if (c.END_NET_INTANG) {
        const expectedNet = c.END_GROSS_INTANG.value - accumMag;
        const diff = c.END_NET_INTANG.value - expectedNet;
        const ok = Math.abs(diff) <= tol && c.END_NET_INTANG.value >= -tol;
        pushCheck({
          kind: "INTANGIBLES_ROLLFORWARD",
          sheet: c.END_NET_INTANG.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Ending Net Intangibles Tie-Out`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedNet,
          actualValue: c.END_NET_INTANG.value,
          formattedExpected: formatMoney(expectedNet, primaryCurrency),
          formattedActual: formatMoney(c.END_NET_INTANG.value, primaryCurrency),
          detail: ok
            ? `Ending Net Intangibles (${formatMoney(c.END_NET_INTANG.value, primaryCurrency)}) equals Gross Intangibles (${formatMoney(c.END_GROSS_INTANG.value, primaryCurrency)}) - Accum Amort (${formatMoney(accumMag, primaryCurrency)}).`
            : `Ending Net Intangibles tie-out break of ${formatMoney(diff, primaryCurrency)} (expected ${formatMoney(expectedNet, primaryCurrency)}, reported ${formatMoney(c.END_NET_INTANG.value, primaryCurrency)}).`,
          refs: collectRefs(c.END_GROSS_INTANG, c.END_ACCUM_AMORT, c.END_NET_INTANG),
        });
      }
    }

    // Inter-period Intangibles carryforward (Gross + Accum Amortization — RT29-06!)
    if (!isAssetClassSchedule && !isTotalCol && prevNonSummary?.cells.END_GROSS_INTANG && c.BEG_GROSS_INTANG) {
      const prevEnd = prevNonSummary.cells.END_GROSS_INTANG;
      const tol = moneyTol(Math.max(Math.abs(prevEnd.value), Math.abs(c.BEG_GROSS_INTANG.value)), [prevEnd, c.BEG_GROSS_INTANG]);
      const diff = c.BEG_GROSS_INTANG.value - prevEnd.value;
      const ok = Math.abs(diff) <= tol;
      pushCheck({
        kind: "INTANGIBLES_ROLLFORWARD",
        sheet: c.BEG_GROSS_INTANG.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Gross Intangibles Opening Carryforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: prevEnd.value,
        actualValue: c.BEG_GROSS_INTANG.value,
        formattedExpected: formatMoney(prevEnd.value, primaryCurrency),
        formattedActual: formatMoney(c.BEG_GROSS_INTANG.value, primaryCurrency),
        detail: ok
          ? `Beginning Gross Intangibles ties to prior ${prevNonSummary.period} Ending.`
          : `Gross Intangibles opening carryforward break of ${formatMoney(diff, primaryCurrency)}.`,
        refs: collectRefs(prevEnd, c.BEG_GROSS_INTANG),
      });
    }
    if (!isAssetClassSchedule && !isTotalCol && prevNonSummary?.cells.END_ACCUM_AMORT && c.BEG_ACCUM_AMORT) {
      const prevEnd = prevNonSummary.cells.END_ACCUM_AMORT;
      const tol = moneyTol(Math.max(Math.abs(prevEnd.value), Math.abs(c.BEG_ACCUM_AMORT.value)), [prevEnd, c.BEG_ACCUM_AMORT]);
      const diff = c.BEG_ACCUM_AMORT.value - prevEnd.value;
      const ok = Math.abs(diff) <= tol;
      pushCheck({
        kind: "INTANGIBLES_ROLLFORWARD",
        sheet: c.BEG_ACCUM_AMORT.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Accumulated Amortization Opening Carryforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: prevEnd.value,
        actualValue: c.BEG_ACCUM_AMORT.value,
        formattedExpected: formatMoney(prevEnd.value, primaryCurrency),
        formattedActual: formatMoney(c.BEG_ACCUM_AMORT.value, primaryCurrency),
        detail: ok
          ? `Beginning Accumulated Amortization ties to prior ${prevNonSummary.period} Ending.`
          : `Accumulated Amortization opening carryforward break of ${formatMoney(diff, primaryCurrency)} (${pd.period} Beg ${formatMoney(c.BEG_ACCUM_AMORT.value, primaryCurrency)} != ${prevNonSummary.period} End ${formatMoney(prevEnd.value, primaryCurrency)}).`,
        refs: collectRefs(prevEnd, c.BEG_ACCUM_AMORT),
      });
    }

    // ── 6. Useful Life & Straight-Line Depreciation Proof (ASC 360-10-35-4) ──
    if (c.USEFUL_LIFE_YEARS) {
      const life = c.USEFUL_LIFE_YEARS.value;
      const isNonDepreciableClass = /^(?:land|cip|construction\s+in\s+progress)$/i.test(normLabel(pd.period));
      const deprMagForZero = c.DEPR_EXPENSE ? Math.abs(c.DEPR_EXPENSE.value) : 0;
      const zeroTol = moneyTol(deprMagForZero, [c.DEPR_EXPENSE]);
      // RT29-10: Exempt non-depreciable Land / CIP when Useful Life = 0 and Depreciation = 0 (ASC 360 / IAS 16.58)!
      if (isNonDepreciableClass && life === 0 && deprMagForZero <= zeroTol) {
        pushCheck({
          kind: "PPE_USEFUL_LIFE_SL_PROOF",
          sheet: c.USEFUL_LIFE_YEARS.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Non-Depreciable Asset Class (Life = 0)`,
          status: "PASS",
          severity: "GREEN",
          expectedValue: 0,
          actualValue: deprMagForZero,
          formattedExpected: formatMoney(0, primaryCurrency),
          formattedActual: formatMoney(deprMagForZero, primaryCurrency),
          detail: `${pd.period} is a non-depreciable asset class with Useful Life = 0 and $0 depreciation per ASC 360 / IAS 16.58.`,
          refs: collectRefs(c.USEFUL_LIFE_YEARS, c.DEPR_EXPENSE),
        });
      } else if (life <= 0 || life > 200) {
        pushCheck({
          kind: "PPE_USEFUL_LIFE_SL_PROOF",
          sheet: c.USEFUL_LIFE_YEARS.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Invalid Useful Life Domain`,
          status: "FAIL",
          severity: "RED",
          expectedValue: 1,
          actualValue: life,
          formattedExpected: "0 < Years <= 200",
          formattedActual: `${life} yrs`,
          detail: `Useful Life (${life} years) is outside valid ASC 360 / IAS 16 depreciable range (0, 200].`,
          refs: collectRefs(c.USEFUL_LIFE_YEARS),
        });
      } else if (c.DEPR_EXPENSE && (c.DEPRECIABLE_BASE || c.BEG_GROSS_PPE || c.END_GROSS_PPE)) {
        const salvage = c.SALVAGE_VALUE?.value ?? 0;
        const usingPostSalvageBase = Boolean(c.DEPRECIABLE_BASE && !/\bcost\b/i.test(c.DEPRECIABLE_BASE.label));
        const baseCell = c.DEPRECIABLE_BASE ?? c.BEG_GROSS_PPE ?? c.END_GROSS_PPE!;
        const grossCostForSalvageCheck = c.BEG_GROSS_PPE?.value ?? c.END_GROSS_PPE?.value ?? (usingPostSalvageBase ? baseCell.value + salvage : baseCell.value);
        const baseVal = baseCell.value;
        const tol = moneyTol(Math.max(Math.abs(baseVal), Math.abs(c.DEPR_EXPENSE.value)), [baseCell, c.SALVAGE_VALUE, c.DEPR_EXPENSE]);

        if (c.SALVAGE_VALUE && (salvage < -tol || salvage > grossCostForSalvageCheck + tol)) {
          pushCheck({
            kind: "PPE_USEFUL_LIFE_SL_PROOF",
            sheet: c.SALVAGE_VALUE.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Invalid Salvage Value Domain`,
            status: "FAIL",
            severity: "RED",
            expectedValue: grossCostForSalvageCheck,
            actualValue: salvage,
            formattedExpected: `0 .. ${formatMoney(grossCostForSalvageCheck, primaryCurrency)}`,
            formattedActual: formatMoney(salvage, primaryCurrency),
            detail: `Salvage Value (${formatMoney(salvage, primaryCurrency)}) must lie between $0 and Gross Cost (${formatMoney(grossCostForSalvageCheck, primaryCurrency)}).`,
            refs: collectRefs(baseCell, c.SALVAGE_VALUE),
          });
        } else {
          const actualDepr = Math.abs(c.DEPR_EXPENSE.value);
          // RT29-10: Include CIP_TRANSFERS & FX_RECLASS_GROSS_PPE in mid-year activity detection!
          const hasMidYearActivity =
            !c.DEPRECIABLE_BASE &&
            ((c.CAPEX_ADDITIONS && Math.abs(c.CAPEX_ADDITIONS.value) > tol) ||
              (c.DISPOSALS_GROSS_PPE && Math.abs(c.DISPOSALS_GROSS_PPE.value) > tol) ||
              (c.ACQUISITIONS_PPE && Math.abs(c.ACQUISITIONS_PPE.value) > tol) ||
              (c.CIP_TRANSFERS && Math.abs(c.CIP_TRANSFERS.value) > tol) ||
              (c.FX_RECLASS_GROSS_PPE && Math.abs(c.FX_RECLASS_GROSS_PPE.value) > tol));
          if (!hasMidYearActivity) {
            // RT29-10: Under ASC 360 / IAS 16.6, "Depreciable Base" is ALREADY Cost - Salvage — never double-subtract Salvage!
            const depreciableAmt = usingPostSalvageBase ? Math.max(0, baseVal) : Math.max(0, baseVal - salvage);
            const expectedSl = depreciableAmt / life;
            const diff = actualDepr - expectedSl;
            const ok = Math.abs(diff) <= tol;
            pushCheck({
              kind: "PPE_USEFUL_LIFE_SL_PROOF",
              sheet: c.DEPR_EXPENSE.ref.sheet,
              period: pd.period,
              title: `${pd.period}: Straight-Line Depreciation Proof`,
              status: ok ? "PASS" : "FAIL",
              severity: ok ? "GREEN" : "RED",
              expectedValue: expectedSl,
              actualValue: actualDepr,
              formattedExpected: formatMoney(expectedSl, primaryCurrency),
              formattedActual: formatMoney(actualDepr, primaryCurrency),
              detail: ok
                ? `Annual Depreciation (${formatMoney(actualDepr, primaryCurrency)}) matches Straight-Line ${usingPostSalvageBase ? `${formatMoney(baseVal, primaryCurrency)} / ${life} yrs` : `(${formatMoney(baseVal, primaryCurrency)} - ${formatMoney(salvage, primaryCurrency)}) / ${life} yrs`} = ${formatMoney(expectedSl, primaryCurrency)}.`
                : `Straight-Line Depreciation variance of ${formatMoney(diff, primaryCurrency)}: expected ${usingPostSalvageBase ? `${formatMoney(baseVal, primaryCurrency)} / ${life} yrs` : `(${formatMoney(baseVal, primaryCurrency)} - ${formatMoney(salvage, primaryCurrency)}) / ${life} yrs`} = ${formatMoney(expectedSl, primaryCurrency)}, reported ${formatMoney(actualDepr, primaryCurrency)}.`,
              refs: collectRefs(baseCell, c.SALVAGE_VALUE, c.USEFUL_LIFE_YEARS, c.DEPR_EXPENSE),
            });
          } else {
            const begB = c.BEG_GROSS_PPE?.value ?? baseVal;
            const endB =
              c.END_GROSS_PPE?.value ??
              begB +
                (c.CAPEX_ADDITIONS?.value ?? 0) +
                (c.ACQUISITIONS_PPE?.value ?? 0) +
                (c.CIP_TRANSFERS?.value ?? 0) -
                (c.DISPOSALS_GROSS_PPE ? Math.abs(c.DISPOSALS_GROSS_PPE.value) : 0) +
                (c.FX_RECLASS_GROSS_PPE?.value ?? 0);
            const loBase = Math.max(0, Math.min(begB, endB) - salvage);
            const hiBase = Math.max(0, Math.max(begB, endB) - salvage);
            const loDepr = loBase / life;
            const hiDepr = hiBase / life;
            const midDepr = Math.max(0, 0.5 * (begB + endB) - salvage) / life;
            const ok = actualDepr >= loDepr - tol && actualDepr <= hiDepr + tol;
            pushCheck({
              kind: "PPE_USEFUL_LIFE_SL_PROOF",
              sheet: c.DEPR_EXPENSE.ref.sheet,
              period: pd.period,
              title: `${pd.period}: Straight-Line Depreciation Envelope (Mid-Year Activity)`,
              status: ok ? "PASS" : "WARNING",
              severity: ok ? "GREEN" : "AMBER",
              expectedValue: midDepr,
              actualValue: actualDepr,
              formattedExpected: `${formatMoney(loDepr, primaryCurrency)} .. ${formatMoney(hiDepr, primaryCurrency)}`,
              formattedActual: formatMoney(actualDepr, primaryCurrency),
              detail: ok
                ? `Depreciation (${formatMoney(actualDepr, primaryCurrency)}) lies cleanly inside the ${life}-year Straight-Line envelope [${formatMoney(loDepr, primaryCurrency)}, ${formatMoney(hiDepr, primaryCurrency)}] (half-year center ${formatMoney(midDepr, primaryCurrency)}).`
                : `Depreciation (${formatMoney(actualDepr, primaryCurrency)}) lies outside the ${life}-year Straight-Line envelope [${formatMoney(loDepr, primaryCurrency)}, ${formatMoney(hiDepr, primaryCurrency)}] — verify accelerated method, fully depreciated assets, or useful-life change.`,
              refs: collectRefs(c.BEG_GROSS_PPE, c.END_GROSS_PPE, c.SALVAGE_VALUE, c.USEFUL_LIFE_YEARS, c.DEPR_EXPENSE),
            });
          }
        }
      }
    }

    if (!isTotalCol) prevNonSummary = pd;
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: FixedAssetsAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  // RT29-08: Pick last NON-summary period for latest snapshot & annualize depreciation by period granularity!
  let latestIdx = schedule.length - 1;
  for (let i = mergedPeriods.length - 1; i >= 0; i--) {
    if (!isSummaryRollup(mergedPeriods[i]!)) {
      latestIdx = i;
      break;
    }
  }
  const latest = latestIdx >= 0 ? schedule[latestIdx] : undefined;
  const latestGran = latestIdx >= 0 ? mergedPeriods[latestIdx]!.granularity : undefined;
  const latestDeprAbs = latest?.deprExpense !== undefined ? Math.abs(latest.deprExpense) : undefined;
  const annualizeFactor =
    latestGran === "MONTH" ? 12 : latestGran === "QUARTER" ? 4 : latestGran === "HALF" ? 2 : latestGran === "YEAR" ? 1 : undefined;
  const impliedRemLife =
    latest?.endNetPpe !== undefined && latestDeprAbs !== undefined && latestDeprAbs > 0 && annualizeFactor !== undefined
      ? latest.endNetPpe / (latestDeprAbs * annualizeFactor)
      : undefined;

  const metrics: FixedAssetSummaryMetrics = {
    standardLabel: "ASC 360 / IAS 16 & ASC 350 / IAS 38",
    periodCount: schedule.length,
    latestPeriod: latest?.period,
    latestGrossPpe: latest?.endGrossPpe,
    latestAccumDepr: latest?.endAccumDepr,
    latestNetPpe: latest?.endNetPpe,
    latestCapex: latest?.capexAdditions,
    latestDeprExpense: latest?.deprExpense,
    latestNetIntangibles: latest?.endNetIntangibles,
    latestAmortExpense: latest?.amortExpense,
    latestDisposalGainLoss: latest?.disposalGainLoss,
    latestImpliedRemainingLifeYears: impliedRemLife,
  };

  if (checks.length === 0) {
    warnings.push("Fixed Assets / Intangibles labels detected, but insufficient paired components to run ASC 360 / ASC 350 verification checks.");
  }

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    sheetEvaluated: compatibleSheets.map((s) => s.sheetName).join(", "),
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

/** Build Big 4 / Controllership ASC 360 / IAS 16 Fixed Assets & ASC 350 Intangibles Audit Memo Markdown! */
export function buildFixedAssetsMemoMarkdown(
  report: FixedAssetsAuditReport,
  engagement?: EngagementMetadata,
): string {
  const cur = report.currency;
  const m = report.metrics;
  const lines: string[] = [
    `# Crossfoot Institutional ASC 360 / IAS 16 Fixed Assets & ASC 350 Intangibles Audit Memo`,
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
    lines.push(`## Executive Fixed Assets & Intangibles Summary (${mdEsc(m.latestPeriod ?? "Latest Period")})`, ``);
    if (m.latestGrossPpe !== undefined) lines.push(`- **Ending Gross PP&E:** ${formatMoney(m.latestGrossPpe, cur)}`);
    if (m.latestAccumDepr !== undefined) lines.push(`- **Ending Accumulated Depreciation:** ${formatMoney(m.latestAccumDepr, cur)}`);
    if (m.latestNetPpe !== undefined) lines.push(`- **Ending Net PP&E (NBV):** ${formatMoney(m.latestNetPpe, cur)}`);
    if (m.latestCapex !== undefined) lines.push(`- **Capital Expenditures (CapEx):** ${formatMoney(m.latestCapex, cur)}`);
    if (m.latestDeprExpense !== undefined) lines.push(`- **Depreciation Expense:** ${formatMoney(m.latestDeprExpense, cur)}`);
    if (m.latestImpliedRemainingLifeYears !== undefined) {
      lines.push(`- **Implied Avg Remaining Useful Life:** ${m.latestImpliedRemainingLifeYears.toFixed(1)} yrs`);
    }
    if (m.latestNetIntangibles !== undefined) lines.push(`- **Ending Net Intangibles:** ${formatMoney(m.latestNetIntangibles, cur)}`);
    if (m.latestDisposalGainLoss !== undefined) lines.push(`- **Gain/(Loss) on Asset Disposals:** ${formatMoney(m.latestDisposalGainLoss, cur)}`);
    lines.push(``);
  }

  if (report.checks.length > 0) {
    lines.push(
      `## ASC 360 / IAS 16 & ASC 350 Verification Schedule`,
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
