/**
 * Crossfoot v4.0.0 — Institutional ASC 330 / IAS 2 Inventory Valuation (FIFO / LIFO / Weighted-Average),
 * LIFO Reserve Reconciliation, Lower-of-Cost-or-NRV (LCNRV) Write-Down, Component Breakdown
 * & COGS Rollforward Audit Engine (Round 30 Hardened: RT30-01 .. RT30-22)!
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

export type InventoryCheckKind =
  | "INV_ROLLFORWARD_COGS_PROOF"
  | "INV_COMPONENTS_SUM_PROOF"
  | "INV_LIFO_RESERVE_PROOF"
  | "INV_LCNRV_CEILING_PROOF"
  | "INV_UNIT_COST_PROOF"
  | "INV_EVAL_ERROR";

export type InventoryCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface InventoryCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface InventoryAuditCheck {
  id: string;
  kind: InventoryCheckKind;
  sheet?: string;
  period?: string;
  title: string;
  status: InventoryCheckStatus;
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: InventoryCellRef[];
}

export interface InventoryPeriodSnapshot {
  period: string;
  periodIndex: number;
  begInventory?: number;
  purchases?: number;
  directLabor?: number;
  mfgOverhead?: number;
  acquisitionsInv?: number;
  cogs?: number;
  writeDownObsolescence?: number;
  fxReclassInv?: number;
  endInventory?: number;
  rawMaterials?: number;
  workInProcess?: number;
  finishedGoods?: number;
  merchandiseSupplies?: number;
  grossInventory?: number;
  obsolescenceReserve?: number;
  fifoInventory?: number;
  begLifoReserve?: number;
  lifoReserveChange?: number;
  lifoReserve?: number;
  lifoInventory?: number;
  inventoryCost?: number;
  estSellingPrice?: number;
  costsToCompleteSell?: number;
  nrv?: number;
  lcnrvWriteDown?: number;
  begUnits?: number;
  unitsPurchased?: number;
  unitsSold?: number;
  unitsScrapped?: number;
  endUnits?: number;
  costGoodsAvailable?: number;
  unitsAvailable?: number;
  unitCost?: number;
  refs: InventoryCellRef[];
}

export interface InventorySummaryMetrics {
  standardLabel: "ASC 330 / IAS 2";
  periodCount: number;
  latestPeriod?: string;
  latestEndingInventory?: number;
  latestCogs?: number;
  latestObsolescenceReserve?: number;
  latestLifoReserve?: number;
  latestLcnrvWriteDown?: number;
  latestEndingUnits?: number;
  latestUnitCost?: number;
  latestInventoryTurnover?: number;
  latestDioDays?: number;
}

export interface InventoryAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  sheetEvaluated?: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: InventorySummaryMetrics;
  schedule: InventoryPeriodSnapshot[];
  checks: InventoryAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface InventoryAuditOptions {
  materiality?: number;
}

type InvSeriesKey =
  | "BEG_INVENTORY"
  | "PURCHASES"
  | "DIRECT_LABOR"
  | "MFG_OVERHEAD"
  | "ACQUISITIONS_INV"
  | "COGS"
  | "WRITEDOWN_EXPENSE"
  | "FX_RECLASS_INV"
  | "END_INVENTORY"
  | "RAW_MATERIALS"
  | "WIP"
  | "FINISHED_GOODS"
  | "MERCHANDISE_SUPPLIES"
  | "GROSS_INVENTORY"
  | "OBSOLESCENCE_RESERVE"
  | "FIFO_INVENTORY"
  | "BEG_LIFO_RESERVE"
  | "LIFO_RESERVE_CHANGE"
  | "LIFO_RESERVE"
  | "LIFO_INVENTORY"
  | "INVENTORY_COST"
  | "EST_SELLING_PRICE"
  | "COSTS_TO_COMPLETE"
  | "NRV"
  | "LCNRV_WRITEDOWN"
  | "BEG_UNITS"
  | "UNITS_PURCHASED"
  | "UNITS_SOLD"
  | "UNITS_SCRAPPED"
  | "END_UNITS"
  | "COST_AVAILABLE"
  | "UNITS_AVAILABLE"
  | "UNIT_COST";

type PeriodGranularity = "MONTH" | "QUARTER" | "HALF" | "YEAR" | "GENERIC";
type InvSectionHint = "DEFAULT" | "ROLLFORWARD" | "COMPONENTS" | "LIFO" | "LCNRV" | "UNITS";

interface ExtractedInvCell {
  value: number;
  rawNumber: number;
  scale: number;
  label: string;
  ref: InventoryCellRef;
  extraRefs?: InventoryCellRef[];
}

const EXCEL_ERROR_LITERAL_RE =
  /^#(DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A!?|NULL!|CALC!|SPILL!|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|GETTING_DATA)$/i;

const SHEET_STRONG_INV_HINT_RE =
  /\b(asc\s*330|ias\s*2|inventory\s+(?:rollforward|valuation|sched|audit|bridge|reserve|water|detail|breakdown)|lifo\s+(?:reserve|sched|valuation)|fifo\s+(?:sched|valuation)|lcnrv|lower\s+of\s+cost\s+or\s+(?:nrv|market)|cogs\s+(?:sched|rollforward)|obsolescence\s+reserve|raw\s+materials)\b/i;

const UNIT_COUNT_KEYS = new Set<InvSeriesKey>([
  "BEG_UNITS",
  "UNITS_PURCHASED",
  "UNITS_SOLD",
  "UNITS_SCRAPPED",
  "END_UNITS",
  "UNITS_AVAILABLE",
]);

const PER_UNIT_KEYS = new Set<InvSeriesKey>(["UNIT_COST"]);

const DEDICATED_INV_KEYS = new Set<InvSeriesKey>([
  "BEG_INVENTORY",
  "PURCHASES",
  "DIRECT_LABOR",
  "MFG_OVERHEAD",
  "RAW_MATERIALS",
  "WIP",
  "FINISHED_GOODS",
  "GROSS_INVENTORY",
  "OBSOLESCENCE_RESERVE",
  "FIFO_INVENTORY",
  "BEG_LIFO_RESERVE",
  "LIFO_RESERVE_CHANGE",
  "LIFO_RESERVE",
  "LIFO_INVENTORY",
  "INVENTORY_COST",
  "EST_SELLING_PRICE",
  "COSTS_TO_COMPLETE",
  "NRV",
  "LCNRV_WRITEDOWN",
  "BEG_UNITS",
  "UNITS_PURCHASED",
  "UNITS_SOLD",
  "END_UNITS",
  "COST_AVAILABLE",
  "UNITS_AVAILABLE",
  "UNIT_COST",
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

/** RT30-22: Upgrade to exact currency precision whenever abbreviated Expected/Actual collide on a failing check! */
function formatMoneyExact(val: number, currency = "USD"): string {
  const sym = currencySymbol(currency);
  const abs = Math.abs(val);
  const sign = val < 0 && abs >= 1e-6 ? "-" : "";
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function formatMoneyPair(expected: number, actual: number, currency: string, isFail: boolean): [string, string] {
  const fe = formatMoney(expected, currency);
  const fa = formatMoney(actual, currency);
  if (isFail && fe === fa) {
    return [formatMoneyExact(expected, currency), formatMoneyExact(actual, currency)];
  }
  return [fe, fa];
}

function formatUnits(val: number): string {
  const abs = Math.abs(val);
  const sign = val < 0 && abs >= 0.5 ? "-" : "";
  if (abs >= 1_000_000) return `${sign}${(abs / 1_000_000).toFixed(2)}M units`;
  if (abs >= 1_000) return `${sign}${Math.round(abs).toLocaleString("en-US")} units`;
  return `${sign}${abs.toFixed(2)} units`;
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

/** RT30-19: Strip BOTH `"units in millions"` AND `"in millions of units"` BEFORE matching dollar scale! */
function detectDollarScale(bannerText: string): number {
  const lower = bannerText
    .toLowerCase()
    .replace(/\b(?:units?|skus?|items?|pieces?|tons?|kg|lbs?)\s+in\s+(?:billions?|millions?|thousands?|000'?s?|k|mm|bn)\b/gi, "")
    .replace(/\bin\s+(?:billions?|millions?|thousands?)\s+of\s+(?:units?|skus?|items?|pieces?|tons?|kg|lbs?)\b/gi, "");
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

function detectUnitScale(bannerText: string): number {
  const lower = bannerText.toLowerCase();
  if (
    /\b(?:units?|skus?|items?)\s+in\s+millions?\b|\(\s*units?\s+in\s+millions?\s*\)|\bin\s+millions?\s+of\s+(?:units?|skus?|items?|pieces?)\b/.test(lower)
  ) {
    return 1_000_000;
  }
  if (
    /\b(?:units?|skus?|items?)\s+in\s+thousands?\b|\(\s*units?\s+in\s+thousands?\s*\)|\bin\s+thousands?\s+of\s+(?:units?|skus?|items?|pieces?)\b/.test(lower)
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
  if (/^(?:fy\s*)?(?:19|20)\d{2}[ae]?$/i.test(s) || /^(?:year|yr|fy)\s*\d+(?:\s*[-/]\s*\d{2,4})?$/i.test(s)) return "YEAR";
  if (/^(?:period|per|sku|product|warehouse|item|lot|batch)\s*#?\s*[a-z0-9-]+$/i.test(s)) return "GENERIC";
  return null;
}

/** RT30-15: Recognize Grand Total, Subtotal, Total All SKUs, FY2025 Total, Consolidated! */
function isTotalHeader(raw: string): boolean {
  const s = normLabel(raw).toLowerCase();
  if (!s) return false;
  return /^(?:grand\s+total|sub[\s-]?total|total(?:\s+(?:all\s+)?(?:inventory|skus?|products?|items?|company))?|consolidated|(?:fy\s*)?20\d{2}\s+total)$/.test(s);
}

function isSkuOrItemHeader(raw: string): boolean {
  return /^(?:sku|product|warehouse|item|lot|batch|category|location|description)\b/i.test(normLabel(raw));
}

/** RT30-18: Extract chronological sort key from year/quarter labels so descending 10-K columns (`FY2025 | FY2024`) are ordered chronologically! */
function extractChronoKey(raw: string): number | null {
  const s = normLabel(raw);
  const ym = /^(?:fy\s*)?(19\d{2}|20\d{2})[ae]?$/i.exec(s);
  if (ym) return Number(ym[1]!) * 100;
  const qm = /^q([1-4])\s*['’]?(20\d{2}|\d{2})$/i.exec(s);
  if (qm) {
    const yr = qm[2]!.length === 2 ? 2000 + Number(qm[2]!) : Number(qm[2]!);
    return yr * 100 + Number(qm[1]!);
  }
  const qm2 = /^(?:fy\s*)?(20\d{2})\s*q([1-4])$/i.exec(s);
  if (qm2) return Number(qm2[1]!) * 100 + Number(qm2[2]!);
  return null;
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

/** RT30-18: Accept numeric integer Excel year cells (1990..2100) as period headers! */
function getHeaderLabelFromCell(cell: XlsxCellModel): string | null {
  const s = getStringFromCell(cell);
  if (s) return s;
  const n = getNumericFromCell(cell);
  if (n !== null && Number.isInteger(n) && n >= 1990 && n <= 2100) return String(n);
  return null;
}

function detectSectionHint(rawLabel: string): InvSectionHint | null {
  const s = normLabel(rawLabel).toLowerCase();
  if (!s) return null;
  if (/\b(lifo\s+(?:reserve|bridge|reconciliation|valuation))\b/.test(s)) return "LIFO";
  if (/\b(lcnrv|lower\s+of\s+cost|net\s+realizable\s+value\s+(?:test|analysis|valuation|schedule))\b/.test(s)) return "LCNRV";
  if (/\b(unit\s+(?:rollforward|activity|costing|schedule)|perpetual\s+units?|physical\s+units?)\b/.test(s)) return "UNITS";
  if (/\b(inventory\s+(?:components?|breakdown|composition|categories)|by\s+category)\b/.test(s)) return "COMPONENTS";
  if (/\b(inventory\s+(?:rollforward|bridge|schedule)|cogs\s+(?:rollforward|schedule))\b/.test(s)) return "ROLLFORWARD";
  return null;
}

function classifyInvLabel(
  rawLabel: string,
  sectionHint: InvSectionHint,
  hasInventoryContext = true,
): InvSeriesKey | null {
  const s = normLabel(rawLabel).toLowerCase();
  if (!s) return null;

  // RT30-20: Strip parenthetical `(incl./excl. depreciation)` BEFORE checking standalone depreciation exclusion!
  const sNoParens = s.replace(/\(\s*(?:incl(?:uding)?|excl(?:uding)?)\.?[^)]*\)/g, " ");
  // RT30-06: Exclude non-inventory SaaS/HR lines (`customers`, `subscribers`, `seats`, `employees`, `headcount`) AND ratios/margins!
  if (
    /\b(turnover|dio|days\s+inventory|gross\s+margin|gross\s+profit|revenue|net\s+sales|accounts?\s+(?:receivable|payable)|cash|pp\s*&\s*e|goodwill|depreciation|growth|yoy|qoq|ratio|multiple|margin|%\s+of|customers?|subscribers?|seats?|users?|headcount|employees?)\b|\(\s*%\s*\)|%$/.test(
      sNoParens,
    )
  ) {
    return null;
  }

  // ── 1. LIFO Reserve & FIFO/LIFO Bridge (ASC 330-10-50) ──
  // RT30-04: Exclude obsolescence/excess/E&O/valuation reserves from LIFO section fallback!
  const isNonLifoReserve = /\b(obsoles|excess|e\s*&\s*o|valuation|allowance)\b/.test(s);
  if (/\blifo\s+reserve\b/.test(s) || (sectionHint === "LIFO" && /\breserve\b/.test(s) && !isNonLifoReserve)) {
    if (/\b(beg(?:inning)?|opening|prior)\b/.test(s)) return "BEG_LIFO_RESERVE";
    if (/\b(change|delta|provision|liquidation|increase|decrease|adj)\b/.test(s)) return "LIFO_RESERVE_CHANGE";
    return "LIFO_RESERVE";
  }
  if (/\b(change\s+in\s+lifo\s+reserve|lifo\s+(?:provision|liquidation\s+impact|adjustment))\b/.test(s)) {
    return "LIFO_RESERVE_CHANGE";
  }
  // RT30-14: Exclude Beginning/Opening FIFO & LIFO balances from ending FIFO/LIFO keys!
  if (/\b(fifo\s+inventory|inventory\s+(?:at|on)\s+fifo|inventory\s+before\s+lifo)\b/.test(s) && !/\b(beg(?:inning)?|opening|prior)\b/.test(s)) {
    return "FIFO_INVENTORY";
  }
  if (/\b(lifo\s+inventory|inventory\s+(?:at|on)\s+lifo|net\s+lifo\s+inventory)\b/.test(s) && !/\b(beg(?:inning)?|opening|prior)\b/.test(s)) {
    return "LIFO_INVENTORY";
  }

  // ── 2. Lower of Cost or NRV (LCNRV, ASC 330-10-35-1B / IAS 2.9) ──
  if (/\b(estimated\s+selling\s+price|est\.?\s+selling\s+price|selling\s+price)\b/.test(s)) {
    return "EST_SELLING_PRICE";
  }
  if (/\b(costs?\s+to\s+complete|selling\s+(?:&|and)\s+disposal\s+costs?|costs?\s+to\s+sell|completion\s+(?:&|and)\s+selling\s+costs?)\b/.test(s)) {
    return "COSTS_TO_COMPLETE";
  }
  // RT30-02: Check LCNRV / NRV Write-Down BEFORE NRV!
  if (/\b(lcnrv\s+write[\s-]?down|nrv\s+write[\s-]?down|net\s+realizable\s+value\s+write[\s-]?down|lower\s+of\s+cost.*write[\s-]?down|valuation\s+write[\s-]?down)\b/.test(s)) {
    return "LCNRV_WRITEDOWN";
  }
  if (/\b(net\s+realizable\s+value|^nrv$|nrv\s+value)\b/.test(s)) {
    return "NRV";
  }
  if (/\b(historical\s+cost|inventory\s+cost(?:\s+basis)?|cost\s+before\s+(?:nrv|lcnrv|write[\s-]?down))\b/.test(s) || (sectionHint === "LCNRV" && /^cost$/i.test(s))) {
    return "INVENTORY_COST";
  }

  // ── 3. Unit Costing & Physical Unit Rollforward ──
  if (/\b(weighted[\s-]?avg\.?\s+unit\s+cost|avg\.?\s+unit\s+cost|unit\s+cost|cost\s+per\s+unit|fifo\s+unit\s+cost)\b/.test(s)) {
    return "UNIT_COST";
  }
  if (/\b(cost\s+of\s+goods\s+available|total\s+cost\s+available)\b/.test(s)) {
    return "COST_AVAILABLE";
  }
  if (/\b(units?\s+available(?:\s+for\s+sale)?|total\s+units?\s+available)\b/.test(s)) {
    return "UNITS_AVAILABLE";
  }
  // RT30-05 & RT30-06: Guard UNITS section against dollar rollforward labels (`inventory`/`COGS`) AND require inventory context!
  const isDollarRollforwardLabel = /\b(inventor(?:y|ies)|cost\s+of\s+(?:goods|products?|merchandise|sales)|cogs)\b/.test(s);
  if (/\bunits?\b/.test(s) || (sectionHint === "UNITS" && hasInventoryContext && !isDollarRollforwardLabel)) {
    if (/\b(beg(?:inning)?|opening|start(?:ing)?)\b/.test(s)) return "BEG_UNITS";
    if (/\b(end(?:ing)?|closing)\b/.test(s)) return "END_UNITS";
    if (/\b(purchas(?:ed|es?)|produc(?:ed|tion)|additions?|received|manufactured)\b/.test(s)) return "UNITS_PURCHASED";
    if (/\b(sold|shipped|issued|consumed)\b/.test(s)) return "UNITS_SOLD";
    if (/\b(scrap(?:ped)?|shrink(?:age)?|damaged|written[\s-]?off|obsolete)\b/.test(s)) return "UNITS_SCRAPPED";
  }

  // ── 4. Purchases (RT30-01: check BEFORE RAW_MATERIALS so "Raw Material Purchases" maps to PURCHASES!) ──
  if (/\b(inventory\s+purchas(?:es?|ed)|merchandise\s+purchas(?:es?|ed)|raw\s+materials?\s+purchas(?:es?|ed)|manufacturing\s+costs?|production\s+costs?|^purchases?$)\b/.test(s)) {
    return "PURCHASES";
  }
  if (/\b(direct\s+labor)\b/.test(s)) return "DIRECT_LABOR";
  if (/\b(manufacturing\s+overhead|factory\s+overhead|mfg\.?\s+overhead|production\s+overhead)\b/.test(s)) {
    return "MFG_OVERHEAD";
  }

  // ── 5. Inventory Components & Obsolescence Reserve (ASC 330-10-50-1) ──
  if (/\b(raw\s+materials?(?:\s+(?:&|and)\s+supplies)?)\b/.test(s) && !/\b(purchas(?:es?|ed)|used|consumed|beg(?:inning)?|end(?:ing)?)\b/.test(s)) {
    return "RAW_MATERIALS";
  }
  if (/\b(work[\s-]?in[\s-]?proc(?:ess|essing)|^wip$|work[\s-]?in[\s-]?progress)\b/.test(s)) return "WIP";
  if (/\b(finished\s+goods?)\b/.test(s)) return "FINISHED_GOODS";
  if (/\b(merchandise\s+inventory|packaging\s+(?:&|and)\s+supplies|manufacturing\s+supplies|spare\s+parts)\b/.test(s)) {
    return "MERCHANDISE_SUPPLIES";
  }
  // RT30-03 & RT30-14: Never hijack "Ending Inventory, Net of Obsolescence Reserve" OR "Beginning Obsolescence Reserve"!
  if (
    /\b(obsolescence\s+reserve|excess\s+(?:&|and)\s+obsolete\s+reserve|e\s*&\s*o\s+reserve|inventory\s+(?:valuation\s+)?reserve|inventory\s+allowance)\b/.test(s) &&
    !/\b(lifo|net\s+of|beg(?:inning)?|opening|prior|change|provision)\b/.test(s)
  ) {
    return "OBSOLESCENCE_RESERVE";
  }
  if (/\b(gross\s+inventor(?:y|ies)|total\s+gross\s+inventor(?:y|ies)|inventor(?:y|ies),?\s*gross)\b/.test(s)) {
    return "GROSS_INVENTORY";
  }

  // ── 6. Inventory & COGS Rollforward (ASC 330-10-30) ──
  if (/\b(beg(?:inning)?\s+(?:net\s+)?inventor(?:y|ies)|opening\s+inventor(?:y|ies))\b/.test(s)) {
    return "BEG_INVENTORY";
  }
  if (/\b(end(?:ing)?\s+(?:net\s+)?inventor(?:y|ies)|closing\s+inventor(?:y|ies)|total\s+(?:net\s+)?inventor(?:y|ies)|inventor(?:y|ies),?\s*net|lcnrv\s+carrying\s+value|carrying\s+value)\b/.test(s)) {
    return "END_INVENTORY";
  }
  if (/\b(cost\s+of\s+(?:goods|products?|merchandise)\s+sold|cost\s+of\s+sales|^cogs$)\b/.test(s)) {
    return "COGS";
  }
  if (/\b(acquired\s+inventor(?:y|ies)|acquisitions?\s*(?:of\s+inventor(?:y|ies))?)\b/.test(s)) {
    return "ACQUISITIONS_INV";
  }
  if (/\b(inventory\s+write[\s-]?down|shrinkage|obsolescence\s+(?:expense|charge|provision)|write[\s-]?off|scrap\s+expense)\b/.test(s)) {
    return "WRITEDOWN_EXPENSE";
  }
  if ((sectionHint === "ROLLFORWARD" || /\binventor(?:y|ies)\b/.test(s)) && /\b(fx|foreign\s+exchange|translation|reclass(?:ifications?)?|other\s+adj(?:ustments?)?)\b/.test(s)) {
    return "FX_RECLASS_INV";
  }
  if (/^inventor(?:y|ies)$/i.test(s)) {
    return "END_INVENTORY";
  }

  return null;
}

interface ExtractedInvPeriod {
  period: string;
  granularity: PeriodGranularity;
  cells: Partial<Record<InvSeriesKey, ExtractedInvCell>>;
  errorKeys: Set<InvSeriesKey>;
}

interface SheetInvExtraction {
  sheetName: string;
  currency: string;
  dollarScale: number;
  unitScale: number;
  strongHint: boolean;
  isCrossSectional: boolean;
  evalErrors: Array<{ ref: InventoryCellRef; code: string }>;
  periods: ExtractedInvPeriod[];
  conflicts: Array<{ period: string; key: InvSeriesKey; existing: ExtractedInvCell; incoming: ExtractedInvCell }>;
}

function setInvCell(
  target: Partial<Record<InvSeriesKey, ExtractedInvCell>>,
  key: InvSeriesKey,
  cell: ExtractedInvCell,
  period: string,
  conflicts: SheetInvExtraction["conflicts"],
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

function extractInvFromSheet(sheet: XlsxSheetModel): SheetInvExtraction {
  const rowsByIdx = new Map<number, XlsxCellModel[]>();
  let maxRow = 0;
  for (const cell of sheet.cells.values()) {
    const arr = rowsByIdx.get(cell.row);
    if (arr) arr.push(cell);
    else rowsByIdx.set(cell.row, [cell]);
    if (cell.row > maxRow) maxRow = cell.row;
  }
  for (const arr of rowsByIdx.values()) arr.sort((a, b) => a.col - b.col);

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
  const unitScale = detectUnitScale(bannerText);
  const currency = detectSheetCurrency(bannerText);
  const strongHint = SHEET_STRONG_INV_HINT_RE.test(bannerText);

  const evalErrors: Array<{ ref: InventoryCellRef; code: string }> = [];
  for (const cell of sheet.cells.values()) {
    const err = getErrorFromCell(cell);
    if (err) evalErrors.push({ ref: { sheet: sheet.name, address: cell.address }, code: err });
  }

  const conflicts: SheetInvExtraction["conflicts"] = [];
  const scaleForKey = (k: InvSeriesKey) => (PER_UNIT_KEYS.has(k) ? 1 : UNIT_COUNT_KEYS.has(k) ? unitScale : dollarScale);

  // Strategy A: Horizontal layout
  let bestPeriodRow = -1;
  let bestPeriodCols: Array<{ col: number; period: string; granularity: PeriodGranularity }> = [];
  for (let r = 1; r <= Math.min(14, maxRow); r++) {
    const row = rowsByIdx.get(r);
    if (!row) continue;
    const found: Array<{ col: number; period: string; granularity: PeriodGranularity }> = [];
    for (const c of row) {
      const s = getHeaderLabelFromCell(c);
      if (!s) continue;
      const g = getPeriodGranularity(s);
      if (g) found.push({ col: c.col, period: normLabel(s), granularity: g });
      else if (isTotalHeader(s)) found.push({ col: c.col, period: normLabel(s), granularity: "GENERIC" });
    }
    if (found.length > bestPeriodCols.length) {
      bestPeriodCols = found;
      bestPeriodRow = r;
    }
  }

  const horizPeriods: ExtractedInvPeriod[] = [];
  if (bestPeriodCols.length >= 1) {
    const firstDataCol = bestPeriodCols[0]!.col;
    const pMap = new Map<number, ExtractedInvPeriod>();
    for (const pc of bestPeriodCols) {
      const obj: ExtractedInvPeriod = { period: pc.period, granularity: pc.granularity, cells: {}, errorKeys: new Set() };
      pMap.set(pc.col, obj);
      horizPeriods.push(obj);
    }

    let sectionHint: InvSectionHint = detectSectionHint(sheet.name) ?? "DEFAULT";
    for (let r = bestPeriodRow + 1; r <= maxRow; r++) {
      const row = rowsByIdx.get(r);
      if (!row || row.length === 0) continue;
      const labelParts: string[] = [];
      let hasDataInPeriodCols = false;
      for (const c of row) {
        if (c.col < firstDataCol) {
          const s = getStringFromCell(c);
          if (s) labelParts.push(s);
        } else if (pMap.has(c.col) && (getNumericFromCell(c) !== null || getErrorFromCell(c) !== null)) {
          hasDataInPeriodCols = true;
        }
      }
      const rawLabel = labelParts.join(" ").trim();
      if (!rawLabel) continue;

      if (!hasDataInPeriodCols) {
        // RT30-04 & RT30-05: Reset sectionHint to "DEFAULT" on unrecognized non-numeric subheaders!
        sectionHint = detectSectionHint(rawLabel) ?? "DEFAULT";
        continue;
      }

      const key = classifyInvLabel(rawLabel, sectionHint, strongHint);
      if (!key) continue;

      for (const c of row) {
        const pObj = pMap.get(c.col);
        if (!pObj) continue;
        // RT30-21: Record errored keys in this period so dependent proofs do NOT emit bogus PASS!
        if (getErrorFromCell(c) !== null) {
          pObj.errorKeys.add(key);
          continue;
        }
        const rawNum = getNumericFromCell(c);
        if (rawNum === null) continue;
        const effScale = scaleForKey(key);
        setInvCell(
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

  // Strategy B: Vertical layout (metrics across header row, periods/SKUs down rows)
  let bestVertRow = -1;
  let bestVertCols: Array<{ col: number; key: InvSeriesKey; label: string }> = [];
  let vertFirstColHeader = "";
  for (let r = 1; r <= Math.min(14, maxRow); r++) {
    const row = rowsByIdx.get(r);
    if (!row) continue;
    // RT30-10: Derive headerHint from bannerText / prior title rows, not only sheet.name!
    const preHeaderParts: string[] = [sheet.name];
    for (let pr = 1; pr < r; pr++) {
      for (const pc of rowsByIdx.get(pr) ?? []) {
        const ps = getStringFromCell(pc);
        if (ps) preHeaderParts.push(ps);
      }
    }
    const headerHint = detectSectionHint(preHeaderParts.join(" ")) ?? detectSectionHint(bannerText) ?? "DEFAULT";
    const matched: Array<{ col: number; key: InvSeriesKey; label: string }> = [];
    for (const c of row) {
      const s = getStringFromCell(c);
      if (!s) continue;
      const k = classifyInvLabel(s, headerHint, strongHint);
      if (k) matched.push({ col: c.col, key: k, label: s });
    }
    if (matched.length > bestVertCols.length) {
      bestVertCols = matched;
      bestVertRow = r;
      const minC = matched.length > 0 ? Math.min(...matched.map((m) => m.col)) : 1;
      const firstLblCell = row.find((c) => c.col < minC && getStringFromCell(c));
      vertFirstColHeader = firstLblCell ? getStringFromCell(firstLblCell) ?? "" : "";
    }
  }

  const vertPeriods: ExtractedInvPeriod[] = [];
  if (bestVertCols.length >= 2) {
    const minMetricCol = Math.min(...bestVertCols.map((m) => m.col));
    const colKeyMap = new Map<number, { key: InvSeriesKey; label: string }>();
    for (const m of bestVertCols) colKeyMap.set(m.col, { key: m.key, label: m.label });

    for (let r = bestVertRow + 1; r <= maxRow; r++) {
      const row = rowsByIdx.get(r);
      if (!row) continue;
      const labelParts: string[] = [];
      for (const c of row) {
        if (c.col < minMetricCol) {
          const s = getHeaderLabelFromCell(c);
          if (s) labelParts.push(s);
        }
      }
      const pLabel = labelParts.join(" ").trim();
      if (!pLabel || /^notes?$/i.test(pLabel)) continue;

      const gran = getPeriodGranularity(pLabel) ?? "GENERIC";
      const cells: Partial<Record<InvSeriesKey, ExtractedInvCell>> = {};
      const errorKeys = new Set<InvSeriesKey>();
      let count = 0;
      for (const c of row) {
        const meta = colKeyMap.get(c.col);
        if (!meta) continue;
        if (getErrorFromCell(c) !== null) {
          errorKeys.add(meta.key);
          continue;
        }
        const rawNum = getNumericFromCell(c);
        if (rawNum === null) continue;
        const effScale = scaleForKey(meta.key);
        setInvCell(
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
      if (count >= 2 || errorKeys.size > 0) vertPeriods.push({ period: pLabel, granularity: gran, cells, errorKeys });
    }
  }

  const countFilled = (ps: ExtractedInvPeriod[]) => ps.reduce((acc, p) => acc + Object.keys(p.cells).length, 0);
  const useVert = countFilled(vertPeriods) > countFilled(horizPeriods);
  const periods = useVert ? vertPeriods : horizPeriods;

  // RT30-15: Vertical table whose first column header is Product/SKU/Item/Warehouse/Category OR has zero date-granularity rows is cross-sectional!
  const hasTemporalRows = periods.some((p) => !isTotalHeader(p.period) && p.granularity !== "GENERIC");
  const isCrossSectional =
    (useVert && (isSkuOrItemHeader(vertFirstColHeader) || !hasTemporalRows)) ||
    periods.some((p) => !isTotalHeader(p.period) && isSkuOrItemHeader(p.period));

  return {
    sheetName: sheet.name,
    currency,
    dollarScale,
    unitScale,
    strongHint,
    isCrossSectional,
    evalErrors,
    periods,
    conflicts,
  };
}

function sheetQualifiesForInvAudit(ex: SheetInvExtraction): boolean {
  const presentKeys = new Set<InvSeriesKey>();
  for (const p of ex.periods) {
    for (const k of Object.keys(p.cells) as InvSeriesKey[]) presentKeys.add(k);
  }
  if (presentKeys.size === 0) return ex.strongHint && ex.evalErrors.length > 0;
  let dedicatedCount = 0;
  for (const k of presentKeys) {
    if (DEDICATED_INV_KEYS.has(k)) dedicatedCount++;
  }
  if (dedicatedCount >= 2) return true;
  if (ex.strongHint && presentKeys.size >= 2) return true;
  if (presentKeys.has("BEG_INVENTORY") && presentKeys.has("END_INVENTORY") && presentKeys.has("COGS")) return true;
  return false;
}

/**
 * Execute Institutional ASC 330 / IAS 2 Inventory Valuation (FIFO/LIFO/Weighted-Average),
 * LCNRV Write-Down, Component Breakdown & COGS Rollforward Audit.
 */
export function runInventoryAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: InventoryAuditOptions,
): InventoryAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "inventory_model";
  const warnings: string[] = [];
  const checks: InventoryAuditCheck[] = [];

  const pushCheck = (c: Omit<InventoryAuditCheck, "id">) => {
    checks.push({ id: `INV-${checks.length + 1}`, ...c });
  };

  const emptyReport = (status: InventoryAuditReport["overallStatus"] = "INCOMPLETE"): InventoryAuditReport => ({
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: "USD",
    overallStatus: status,
    metrics: { standardLabel: "ASC 330 / IAS 2", periodCount: 0 },
    schedule: [],
    checks,
    passCount: checks.filter((c) => c.status === "PASS").length,
    warningCount: checks.filter((c) => c.status === "WARNING").length,
    failCount: checks.filter((c) => c.status === "FAIL").length,
    warnings,
  });

  if (!input.xlsxModel) {
    warnings.push("Inventory valuation audit requires an Excel (.xlsx/.csv) workpaper.");
    return emptyReport("INCOMPLETE");
  }

  const extractions = input.xlsxModel.sheets.map(extractInvFromSheet);
  const qualified = extractions.filter(sheetQualifiesForInvAudit);
  if (qualified.length === 0) return emptyReport("INCOMPLETE");

  const primaryCurrency = qualified[0]!.currency;
  const compatibleSheets: SheetInvExtraction[] = [];
  for (const s of qualified) {
    if (s.currency !== primaryCurrency) {
      warnings.push(
        `Excluded sheet "${s.sheetName}" (${s.currency}) from cross-sheet Inventory consolidation to prevent mixing currencies with primary currency ${primaryCurrency}.`,
      );
      continue;
    }
    compatibleSheets.push(s);
  }

  for (const s of compatibleSheets) {
    for (const err of s.evalErrors) {
      pushCheck({
        kind: "INV_EVAL_ERROR",
        sheet: s.sheetName,
        title: `Formula Error on ${s.sheetName}!${err.ref.address}`,
        status: "FAIL",
        severity: "RED",
        detail: `Excel formula error "${err.code}" detected on Inventory workpaper cell ${s.sheetName}!${err.ref.address}. Resolve before sign-off.`,
        refs: [err.ref],
      });
    }
  }

  const mergedPeriods: ExtractedInvPeriod[] = [];
  const periodByKey = new Map<string, ExtractedInvPeriod>();
  const allConflicts: SheetInvExtraction["conflicts"] = [];
  for (const s of compatibleSheets) {
    allConflicts.push(...s.conflicts);
    for (const p of s.periods) {
      const pKey = p.period.toLowerCase();
      let dest = periodByKey.get(pKey);
      if (!dest) {
        dest = { period: p.period, granularity: p.granularity, cells: {}, errorKeys: new Set() };
        periodByKey.set(pKey, dest);
        mergedPeriods.push(dest);
      }
      for (const ek of p.errorKeys) dest.errorKeys.add(ek);
      for (const [k, cell] of Object.entries(p.cells) as Array<[InvSeriesKey, ExtractedInvCell]>) {
        setInvCell(dest.cells, k, cell, dest.period, allConflicts);
      }
    }
  }

  // RT30-18: Detect descending chronological SEC 10-K columns (e.g. `FY2025 | FY2024`) and order chronologically!
  const nonSummaryWithChrono = mergedPeriods
    .filter((p) => !isTotalHeader(p.period))
    .map((p) => extractChronoKey(p.period));
  if (
    nonSummaryWithChrono.length >= 2 &&
    nonSummaryWithChrono.every((k) => k !== null) &&
    nonSummaryWithChrono.every((k, i) => i === 0 || k! < nonSummaryWithChrono[i - 1]!)
  ) {
    const summaries = mergedPeriods.filter((p) => isTotalHeader(p.period));
    const nonSummaries = mergedPeriods.filter((p) => !isTotalHeader(p.period)).reverse();
    mergedPeriods.length = 0;
    mergedPeriods.push(...nonSummaries, ...summaries);
  }

  const seriesKeyToCheckKind = (key: InvSeriesKey): InventoryCheckKind => {
    if (key.includes("LIFO") || key === "FIFO_INVENTORY") return "INV_LIFO_RESERVE_PROOF";
    if (key === "NRV" || key === "EST_SELLING_PRICE" || key === "COSTS_TO_COMPLETE" || key === "LCNRV_WRITEDOWN" || key === "INVENTORY_COST") {
      return "INV_LCNRV_CEILING_PROOF";
    }
    if (UNIT_COUNT_KEYS.has(key) || key === "UNIT_COST" || key === "COST_AVAILABLE") return "INV_UNIT_COST_PROOF";
    if (key === "RAW_MATERIALS" || key === "WIP" || key === "FINISHED_GOODS" || key === "MERCHANDISE_SUPPLIES" || key === "GROSS_INVENTORY" || key === "OBSOLESCENCE_RESERVE") {
      return "INV_COMPONENTS_SUM_PROOF";
    }
    return "INV_ROLLFORWARD_COGS_PROOF";
  };

  const fmtKeyVal = (key: InvSeriesKey, val: number): string =>
    UNIT_COUNT_KEYS.has(key) ? formatUnits(val) : formatMoney(val, primaryCurrency);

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

  const moneyTol = (mag: number, cells: Array<ExtractedInvCell | undefined>): number => {
    if (userMat !== undefined) return Math.max(userMat, 1e-9, Math.abs(mag) * 1e-12);
    let maxScale = 1;
    for (const c of cells) {
      if (c && c.scale > maxScale) maxScale = c.scale;
    }
    return Math.max(0.5, maxScale * 0.01, Math.abs(mag) * 1e-4);
  };

  const unitTol = (mag: number, cells: Array<ExtractedInvCell | undefined>): number => {
    if (userMat !== undefined) return Math.max(userMat, 1e-9, Math.abs(mag) * 1e-12);
    let maxScale = 1;
    for (const c of cells) {
      if (c && c.scale > maxScale) maxScale = c.scale;
    }
    return Math.max(0.5, maxScale * 0.01, Math.abs(mag) * 1e-4);
  };

  const collectRefs = (...cells: Array<ExtractedInvCell | undefined>): InventoryCellRef[] => {
    const out: InventoryCellRef[] = [];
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

  const hasSubAnnual = mergedPeriods.some((p) => p.granularity === "MONTH" || p.granularity === "QUARTER" || p.granularity === "HALF");
  const isSummaryRollup = (p: ExtractedInvPeriod): boolean => {
    if (isTotalHeader(p.period)) return true;
    if (hasSubAnnual && p.granularity === "YEAR") return true;
    return false;
  };
  const isSkuSchedule =
    compatibleSheets.some((s) => s.isCrossSectional) ||
    mergedPeriods.some((p) => !isSummaryRollup(p) && isSkuOrItemHeader(p.period));

  const hasAnyErrorKey = (pd: ExtractedInvPeriod, keys: InvSeriesKey[]) => keys.some((k) => pd.errorKeys.has(k));

  const schedule: InventoryPeriodSnapshot[] = [];
  let prevNonSummary: ExtractedInvPeriod | null = null;

  for (let idx = 0; idx < mergedPeriods.length; idx++) {
    const pd = mergedPeriods[idx]!;
    const c = pd.cells;
    const isTotalCol = isSummaryRollup(pd);
    const snapRefs = collectRefs(...Object.values(c));

    schedule.push({
      period: pd.period,
      periodIndex: idx,
      begInventory: c.BEG_INVENTORY?.value,
      purchases: c.PURCHASES?.value,
      directLabor: c.DIRECT_LABOR?.value,
      mfgOverhead: c.MFG_OVERHEAD?.value,
      acquisitionsInv: c.ACQUISITIONS_INV?.value,
      cogs: c.COGS?.value,
      writeDownObsolescence: c.WRITEDOWN_EXPENSE?.value,
      fxReclassInv: c.FX_RECLASS_INV?.value,
      endInventory: c.END_INVENTORY?.value,
      rawMaterials: c.RAW_MATERIALS?.value,
      workInProcess: c.WIP?.value,
      finishedGoods: c.FINISHED_GOODS?.value,
      merchandiseSupplies: c.MERCHANDISE_SUPPLIES?.value,
      grossInventory: c.GROSS_INVENTORY?.value,
      obsolescenceReserve: c.OBSOLESCENCE_RESERVE?.value,
      fifoInventory: c.FIFO_INVENTORY?.value,
      begLifoReserve: c.BEG_LIFO_RESERVE?.value,
      lifoReserveChange: c.LIFO_RESERVE_CHANGE?.value,
      lifoReserve: c.LIFO_RESERVE?.value,
      lifoInventory: c.LIFO_INVENTORY?.value,
      inventoryCost: c.INVENTORY_COST?.value,
      estSellingPrice: c.EST_SELLING_PRICE?.value,
      costsToCompleteSell: c.COSTS_TO_COMPLETE?.value,
      nrv: c.NRV?.value,
      lcnrvWriteDown: c.LCNRV_WRITEDOWN?.value,
      begUnits: c.BEG_UNITS?.value,
      unitsPurchased: c.UNITS_PURCHASED?.value,
      unitsSold: c.UNITS_SOLD?.value,
      unitsScrapped: c.UNITS_SCRAPPED?.value,
      endUnits: c.END_UNITS?.value,
      costGoodsAvailable: c.COST_AVAILABLE?.value,
      unitsAvailable: c.UNITS_AVAILABLE?.value,
      unitCost: c.UNIT_COST?.value,
      refs: snapRefs,
    });

    // ── 1. Inventory & COGS Rollforward (ASC 330-10-30 / IAS 2.34) ──
    const rfKeys: InvSeriesKey[] = [
      "BEG_INVENTORY",
      "PURCHASES",
      "DIRECT_LABOR",
      "MFG_OVERHEAD",
      "ACQUISITIONS_INV",
      "COGS",
      "WRITEDOWN_EXPENSE",
      "LCNRV_WRITEDOWN",
      "FX_RECLASS_INV",
      "END_INVENTORY",
    ];
    if (
      !hasAnyErrorKey(pd, rfKeys) &&
      c.BEG_INVENTORY &&
      c.END_INVENTORY &&
      (c.PURCHASES || c.DIRECT_LABOR || c.MFG_OVERHEAD || c.COGS || c.WRITEDOWN_EXPENSE || c.LCNRV_WRITEDOWN || c.ACQUISITIONS_INV)
    ) {
      const additions =
        (c.PURCHASES?.value ?? 0) +
        (c.DIRECT_LABOR?.value ?? 0) +
        (c.MFG_OVERHEAD?.value ?? 0) +
        (c.ACQUISITIONS_INV?.value ?? 0);
      const cogsAbs = c.COGS ? Math.abs(c.COGS.value) : 0;
      // RT30-09: Include LCNRV_WRITEDOWN alongside WRITEDOWN_EXPENSE in rollforward (avoiding double-count if equal)!
      const wd1 = c.WRITEDOWN_EXPENSE ? Math.abs(c.WRITEDOWN_EXPENSE.value) : 0;
      const wd2 = c.LCNRV_WRITEDOWN ? Math.abs(c.LCNRV_WRITEDOWN.value) : 0;
      const wdAbs = wd1 > 0 && wd2 > 0 && Math.abs(wd1 - wd2) < 1e-4 ? wd1 : wd1 + wd2;
      const fx = c.FX_RECLASS_INV?.value ?? 0;
      const expectedEnd = c.BEG_INVENTORY.value + additions - cogsAbs - wdAbs + fx;
      const tol = moneyTol(Math.max(Math.abs(expectedEnd), Math.abs(c.END_INVENTORY.value)), [
        c.BEG_INVENTORY,
        c.PURCHASES,
        c.DIRECT_LABOR,
        c.MFG_OVERHEAD,
        c.ACQUISITIONS_INV,
        c.COGS,
        c.WRITEDOWN_EXPENSE,
        c.LCNRV_WRITEDOWN,
        c.FX_RECLASS_INV,
        c.END_INVENTORY,
      ]);
      const diff = c.END_INVENTORY.value - expectedEnd;
      const ok = Math.abs(diff) <= tol && c.BEG_INVENTORY.value >= -tol && c.END_INVENTORY.value >= -tol;
      const [fmtExp, fmtAct] = formatMoneyPair(expectedEnd, c.END_INVENTORY.value, primaryCurrency, !ok);
      pushCheck({
        kind: "INV_ROLLFORWARD_COGS_PROOF",
        sheet: c.END_INVENTORY.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Inventory & COGS Rollforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: expectedEnd,
        actualValue: c.END_INVENTORY.value,
        formattedExpected: fmtExp,
        formattedActual: fmtAct,
        detail: ok
          ? `Ending Inventory (${fmtAct}) reconciles exactly: Beg ${formatMoney(c.BEG_INVENTORY.value, primaryCurrency)} + Additions ${formatMoney(additions, primaryCurrency)} - COGS ${formatMoney(cogsAbs, primaryCurrency)}${wdAbs > 0 ? ` - Write-Down ${formatMoney(wdAbs, primaryCurrency)}` : ""}.`
          : `Inventory rollforward break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
        refs: collectRefs(
          c.BEG_INVENTORY,
          c.PURCHASES,
          c.DIRECT_LABOR,
          c.MFG_OVERHEAD,
          c.ACQUISITIONS_INV,
          c.COGS,
          c.WRITEDOWN_EXPENSE,
          c.LCNRV_WRITEDOWN,
          c.FX_RECLASS_INV,
          c.END_INVENTORY,
        ),
      });
    }

    // RT30-12: Domain non-negativity checks on Purchases, Direct Labor, Mfg Overhead & Acquisitions
    for (const [cell, label] of [
      [c.PURCHASES, "Inventory Purchases"],
      [c.DIRECT_LABOR, "Direct Labor"],
      [c.MFG_OVERHEAD, "Manufacturing Overhead"],
      [c.ACQUISITIONS_INV, "Acquired Inventory"],
    ] as const) {
      if (cell && cell.value < -moneyTol(Math.abs(cell.value), [cell])) {
        pushCheck({
          kind: "INV_ROLLFORWARD_COGS_PROOF",
          sheet: cell.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Negative ${label}`,
          status: "FAIL",
          severity: "RED",
          expectedValue: 0,
          actualValue: cell.value,
          formattedExpected: `>= ${formatMoney(0, primaryCurrency)}`,
          formattedActual: formatMoneyExact(cell.value, primaryCurrency),
          detail: `${label} (${formatMoneyExact(cell.value, primaryCurrency)}) is negative — returns or write-downs must be presented separately.`,
          refs: collectRefs(cell),
        });
      }
    }

    // Inter-period Inventory carryforward
    if (!isSkuSchedule && !isTotalCol && prevNonSummary?.cells.END_INVENTORY && c.BEG_INVENTORY) {
      const prevEnd = prevNonSummary.cells.END_INVENTORY;
      const tol = moneyTol(Math.max(Math.abs(prevEnd.value), Math.abs(c.BEG_INVENTORY.value)), [prevEnd, c.BEG_INVENTORY]);
      const diff = c.BEG_INVENTORY.value - prevEnd.value;
      const ok = Math.abs(diff) <= tol;
      const [fmtExp, fmtAct] = formatMoneyPair(prevEnd.value, c.BEG_INVENTORY.value, primaryCurrency, !ok);
      pushCheck({
        kind: "INV_ROLLFORWARD_COGS_PROOF",
        sheet: c.BEG_INVENTORY.ref.sheet,
        period: pd.period,
        title: `${pd.period}: Inventory Opening Carryforward`,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: prevEnd.value,
        actualValue: c.BEG_INVENTORY.value,
        formattedExpected: fmtExp,
        formattedActual: fmtAct,
        detail: ok
          ? `Beginning Inventory (${fmtAct}) ties to prior ${prevNonSummary.period} Ending Inventory.`
          : `Inventory opening carryforward break of ${formatMoneyExact(diff, primaryCurrency)}: ${pd.period} Beg (${fmtAct}) != ${prevNonSummary.period} End (${fmtExp}).`,
        refs: collectRefs(prevEnd, c.BEG_INVENTORY),
      });
    }

    // ── 2. Inventory Components & Obsolescence Reserve Tie-Out (ASC 330-10-50-1) ──
    const compCells = [c.RAW_MATERIALS, c.WIP, c.FINISHED_GOODS, c.MERCHANDISE_SUPPLIES].filter(Boolean) as ExtractedInvCell[];
    if (!hasAnyErrorKey(pd, ["RAW_MATERIALS", "WIP", "FINISHED_GOODS", "MERCHANDISE_SUPPLIES", "GROSS_INVENTORY", "OBSOLESCENCE_RESERVE", "END_INVENTORY"])) {
      if (compCells.length >= 2) {
        const compSum = compCells.reduce((acc, x) => acc + x.value, 0);
        if (c.GROSS_INVENTORY) {
          const tol = moneyTol(Math.max(Math.abs(compSum), Math.abs(c.GROSS_INVENTORY.value)), [...compCells, c.GROSS_INVENTORY]);
          const diff = c.GROSS_INVENTORY.value - compSum;
          const ok = Math.abs(diff) <= tol;
          const [fmtExp, fmtAct] = formatMoneyPair(compSum, c.GROSS_INVENTORY.value, primaryCurrency, !ok);
          pushCheck({
            kind: "INV_COMPONENTS_SUM_PROOF",
            sheet: c.GROSS_INVENTORY.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Inventory Components Sum to Gross Inventory`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: compSum,
            actualValue: c.GROSS_INVENTORY.value,
            formattedExpected: fmtExp,
            formattedActual: fmtAct,
            detail: ok
              ? `Raw Materials + WIP + Finished Goods (${fmtExp}) ties exactly to Gross Inventory.`
              : `Inventory component breakdown break of ${formatMoneyExact(diff, primaryCurrency)} (component sum ${fmtExp} vs Gross Inventory ${fmtAct}).`,
            refs: collectRefs(...compCells, c.GROSS_INVENTORY),
          });
        } else if (c.END_INVENTORY) {
          const resAbs = c.OBSOLESCENCE_RESERVE ? Math.abs(c.OBSOLESCENCE_RESERVE.value) : 0;
          const expectedNet = compSum - resAbs;
          const tol = moneyTol(Math.max(Math.abs(expectedNet), Math.abs(c.END_INVENTORY.value)), [...compCells, c.OBSOLESCENCE_RESERVE, c.END_INVENTORY]);
          const diff = c.END_INVENTORY.value - expectedNet;
          const ok = Math.abs(diff) <= tol && resAbs <= compSum + tol;
          const [fmtExp, fmtAct] = formatMoneyPair(expectedNet, c.END_INVENTORY.value, primaryCurrency, !ok);
          pushCheck({
            kind: "INV_COMPONENTS_SUM_PROOF",
            sheet: c.END_INVENTORY.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Inventory Components Net of Reserve Tie-Out`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expectedNet,
            actualValue: c.END_INVENTORY.value,
            formattedExpected: fmtExp,
            formattedActual: fmtAct,
            detail: ok
              ? `Inventory components (${formatMoney(compSum, primaryCurrency)})${resAbs > 0 ? ` less Obsolescence Reserve (${formatMoney(resAbs, primaryCurrency)})` : ""} ties exactly to Ending Inventory.`
              : `Inventory components tie-out break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
            refs: collectRefs(...compCells, c.OBSOLESCENCE_RESERVE, c.END_INVENTORY),
          });
        }
      }

      if (c.GROSS_INVENTORY && c.OBSOLESCENCE_RESERVE && c.END_INVENTORY) {
        const resAbs = Math.abs(c.OBSOLESCENCE_RESERVE.value);
        const expectedNet = c.GROSS_INVENTORY.value - resAbs;
        const tol = moneyTol(Math.max(Math.abs(c.GROSS_INVENTORY.value), Math.abs(c.END_INVENTORY.value)), [c.GROSS_INVENTORY, c.OBSOLESCENCE_RESERVE, c.END_INVENTORY]);
        const diff = c.END_INVENTORY.value - expectedNet;
        const ok = Math.abs(diff) <= tol && resAbs <= c.GROSS_INVENTORY.value + tol && c.END_INVENTORY.value >= -tol;
        const [fmtExp, fmtAct] = formatMoneyPair(expectedNet, c.END_INVENTORY.value, primaryCurrency, !ok);
        pushCheck({
          kind: "INV_COMPONENTS_SUM_PROOF",
          sheet: c.END_INVENTORY.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Gross Inventory Less Obsolescence Reserve`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedNet,
          actualValue: c.END_INVENTORY.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `Net Inventory (${fmtAct}) equals Gross Inventory (${formatMoney(c.GROSS_INVENTORY.value, primaryCurrency)}) - Obsolescence Reserve (${formatMoney(resAbs, primaryCurrency)}).`
            : `Net Inventory reserve bridge break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
          refs: collectRefs(c.GROSS_INVENTORY, c.OBSOLESCENCE_RESERVE, c.END_INVENTORY),
        });
      }
    }

    // ── 3. LIFO Reserve & FIFO-to-LIFO Bridge (ASC 330-10-50 / SEC Reg S-X 5-02.6(c)) ──
    const isContraLifoLabel = (cell?: ExtractedInvCell) =>
      Boolean(cell && /^\s*(?:\(?\s*less\s*\)?[:\s-]|minus\b)/i.test(cell.label));

    if (!hasAnyErrorKey(pd, ["FIFO_INVENTORY", "LIFO_RESERVE", "LIFO_INVENTORY", "BEG_LIFO_RESERVE", "LIFO_RESERVE_CHANGE"])) {
      if (c.FIFO_INVENTORY && c.LIFO_RESERVE && c.LIFO_INVENTORY) {
        // RT30-07: Honor explicit contra labels ("Less: LIFO Reserve = -1800") while still allowing debit/deflationary reserves!
        const contra = isContraLifoLabel(c.LIFO_RESERVE) && c.LIFO_RESERVE.value < 0;
        const effectiveReserve = contra ? Math.abs(c.LIFO_RESERVE.value) : c.LIFO_RESERVE.value;
        const expectedLifo = c.FIFO_INVENTORY.value - effectiveReserve;
        const tol = moneyTol(Math.max(Math.abs(c.FIFO_INVENTORY.value), Math.abs(c.LIFO_INVENTORY.value)), [c.FIFO_INVENTORY, c.LIFO_RESERVE, c.LIFO_INVENTORY]);
        const diff = c.LIFO_INVENTORY.value - expectedLifo;
        const ok = Math.abs(diff) <= tol && c.LIFO_INVENTORY.value >= -tol;
        const [fmtExp, fmtAct] = formatMoneyPair(expectedLifo, c.LIFO_INVENTORY.value, primaryCurrency, !ok);
        pushCheck({
          kind: "INV_LIFO_RESERVE_PROOF",
          sheet: c.LIFO_INVENTORY.ref.sheet,
          period: pd.period,
          title: `${pd.period}: FIFO-to-LIFO Reserve Bridge`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedLifo,
          actualValue: c.LIFO_INVENTORY.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `LIFO Inventory (${fmtAct}) equals FIFO Inventory (${formatMoney(c.FIFO_INVENTORY.value, primaryCurrency)}) - LIFO Reserve (${formatMoney(effectiveReserve, primaryCurrency)}).`
            : `FIFO-to-LIFO bridge break of ${formatMoneyExact(diff, primaryCurrency)} (FIFO ${formatMoney(c.FIFO_INVENTORY.value, primaryCurrency)} - LIFO Reserve ${formatMoney(effectiveReserve, primaryCurrency)} = ${fmtExp}, reported ${fmtAct}).`,
          refs: collectRefs(c.FIFO_INVENTORY, c.LIFO_RESERVE, c.LIFO_INVENTORY),
        });
      }

      if (c.BEG_LIFO_RESERVE && c.LIFO_RESERVE && c.LIFO_RESERVE_CHANGE) {
        const endRes = isContraLifoLabel(c.LIFO_RESERVE) && c.LIFO_RESERVE.value < 0 ? Math.abs(c.LIFO_RESERVE.value) : c.LIFO_RESERVE.value;
        const begRes = isContraLifoLabel(c.BEG_LIFO_RESERVE) && c.BEG_LIFO_RESERVE.value < 0 ? Math.abs(c.BEG_LIFO_RESERVE.value) : c.BEG_LIFO_RESERVE.value;
        const expectedChg = endRes - begRes;
        const tol = moneyTol(Math.max(Math.abs(endRes), Math.abs(begRes)), [c.BEG_LIFO_RESERVE, c.LIFO_RESERVE, c.LIFO_RESERVE_CHANGE]);
        const diff = c.LIFO_RESERVE_CHANGE.value - expectedChg;
        const ok = Math.abs(diff) <= tol;
        const [fmtExp, fmtAct] = formatMoneyPair(expectedChg, c.LIFO_RESERVE_CHANGE.value, primaryCurrency, !ok);
        pushCheck({
          kind: "INV_LIFO_RESERVE_PROOF",
          sheet: c.LIFO_RESERVE_CHANGE.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Change in LIFO Reserve Proof`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedChg,
          actualValue: c.LIFO_RESERVE_CHANGE.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `Change in LIFO Reserve (${fmtAct}) equals End (${formatMoney(endRes, primaryCurrency)}) - Beg (${formatMoney(begRes, primaryCurrency)}).`
            : `Change in LIFO Reserve mismatch of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
          refs: collectRefs(c.BEG_LIFO_RESERVE, c.LIFO_RESERVE, c.LIFO_RESERVE_CHANGE),
        });
      }

      if (!isSkuSchedule && !isTotalCol && prevNonSummary?.cells.LIFO_RESERVE && c.BEG_LIFO_RESERVE) {
        const prevEnd = prevNonSummary.cells.LIFO_RESERVE;
        const prevVal = isContraLifoLabel(prevEnd) && prevEnd.value < 0 ? Math.abs(prevEnd.value) : prevEnd.value;
        const begVal = isContraLifoLabel(c.BEG_LIFO_RESERVE) && c.BEG_LIFO_RESERVE.value < 0 ? Math.abs(c.BEG_LIFO_RESERVE.value) : c.BEG_LIFO_RESERVE.value;
        const tol = moneyTol(Math.max(Math.abs(prevVal), Math.abs(begVal)), [prevEnd, c.BEG_LIFO_RESERVE]);
        const diff = begVal - prevVal;
        const ok = Math.abs(diff) <= tol;
        const [fmtExp, fmtAct] = formatMoneyPair(prevVal, begVal, primaryCurrency, !ok);
        pushCheck({
          kind: "INV_LIFO_RESERVE_PROOF",
          sheet: c.BEG_LIFO_RESERVE.ref.sheet,
          period: pd.period,
          title: `${pd.period}: LIFO Reserve Opening Carryforward`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevVal,
          actualValue: begVal,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `Beginning LIFO Reserve ties to prior ${prevNonSummary.period} Ending LIFO Reserve.`
            : `LIFO Reserve carryforward break of ${formatMoneyExact(diff, primaryCurrency)}.`,
          refs: collectRefs(prevEnd, c.BEG_LIFO_RESERVE),
        });
      }
    }

    // ── 4. Lower of Cost or NRV (LCNRV, ASC 330-10-35-1B / IAS 2.9) ──
    if (!hasAnyErrorKey(pd, ["EST_SELLING_PRICE", "COSTS_TO_COMPLETE", "NRV", "INVENTORY_COST", "GROSS_INVENTORY", "OBSOLESCENCE_RESERVE", "END_INVENTORY", "LCNRV_WRITEDOWN"])) {
      if (c.EST_SELLING_PRICE && c.COSTS_TO_COMPLETE && c.NRV) {
        const expectedNrv = c.EST_SELLING_PRICE.value - Math.abs(c.COSTS_TO_COMPLETE.value);
        const tol = moneyTol(Math.max(Math.abs(c.EST_SELLING_PRICE.value), Math.abs(c.NRV.value)), [c.EST_SELLING_PRICE, c.COSTS_TO_COMPLETE, c.NRV]);
        const diff = c.NRV.value - expectedNrv;
        const ok = Math.abs(diff) <= tol;
        const [fmtExp, fmtAct] = formatMoneyPair(expectedNrv, c.NRV.value, primaryCurrency, !ok);
        pushCheck({
          kind: "INV_LCNRV_CEILING_PROOF",
          sheet: c.NRV.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Net Realizable Value (NRV) Calculation`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedNrv,
          actualValue: c.NRV.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `NRV (${fmtAct}) equals Estimated Selling Price (${formatMoney(c.EST_SELLING_PRICE.value, primaryCurrency)}) - Costs to Complete & Sell (${formatMoney(Math.abs(c.COSTS_TO_COMPLETE.value), primaryCurrency)}).`
            : `NRV formula break of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
          refs: collectRefs(c.EST_SELLING_PRICE, c.COSTS_TO_COMPLETE, c.NRV),
        });
      }

      const costCell = c.INVENTORY_COST ?? c.GROSS_INVENTORY;
      if (costCell && c.NRV) {
        // RT30-08: When falling back to GROSS_INVENTORY alongside OBSOLESCENCE_RESERVE, net out the reserve!
        const netObs = !c.INVENTORY_COST && c.GROSS_INVENTORY && c.OBSOLESCENCE_RESERVE ? Math.abs(c.OBSOLESCENCE_RESERVE.value) : 0;
        const effectiveCost = Math.max(0, costCell.value - netObs);
        // RT30-16: Floor inventory carrying value at $0 (ASC 330 / IAS 2: negative NRV cannot produce negative inventory asset!)
        const flooredNrv = Math.max(0, c.NRV.value);
        const expectedCarrying = Math.max(0, Math.min(effectiveCost, flooredNrv));
        const expectedWd = Math.max(0, effectiveCost - flooredNrv);
        if (c.END_INVENTORY) {
          const tol = moneyTol(Math.max(Math.abs(effectiveCost), Math.abs(c.NRV.value)), [costCell, c.OBSOLESCENCE_RESERVE, c.NRV, c.END_INVENTORY]);
          const diff = c.END_INVENTORY.value - expectedCarrying;
          const ok = Math.abs(diff) <= tol;
          const [fmtExp, fmtAct] = formatMoneyPair(expectedCarrying, c.END_INVENTORY.value, primaryCurrency, !ok);
          pushCheck({
            kind: "INV_LCNRV_CEILING_PROOF",
            sheet: c.END_INVENTORY.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Lower of Cost or NRV (LCNRV) Valuation`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expectedCarrying,
            actualValue: c.END_INVENTORY.value,
            formattedExpected: fmtExp,
            formattedActual: fmtAct,
            detail: ok
              ? `Carrying Value (${fmtAct}) equals max(0, min(Cost ${formatMoney(effectiveCost, primaryCurrency)}, NRV ${formatMoney(c.NRV.value, primaryCurrency)})) per ASC 330 / IAS 2.9.`
              : `LCNRV ceiling breach of ${formatMoneyExact(diff, primaryCurrency)}: carrying value (${fmtAct}) != max(0, min(Cost ${formatMoney(effectiveCost, primaryCurrency)}, NRV ${formatMoney(c.NRV.value, primaryCurrency)})) = ${fmtExp}.`,
            refs: collectRefs(costCell, c.OBSOLESCENCE_RESERVE, c.NRV, c.END_INVENTORY),
          });
        }
        if (c.LCNRV_WRITEDOWN) {
          const actualWd = Math.abs(c.LCNRV_WRITEDOWN.value);
          const tol = moneyTol(Math.max(Math.abs(effectiveCost), Math.abs(c.NRV.value)), [costCell, c.OBSOLESCENCE_RESERVE, c.NRV, c.LCNRV_WRITEDOWN]);
          const diff = actualWd - expectedWd;
          const ok = Math.abs(diff) <= tol;
          const [fmtExp, fmtAct] = formatMoneyPair(expectedWd, actualWd, primaryCurrency, !ok);
          pushCheck({
            kind: "INV_LCNRV_CEILING_PROOF",
            sheet: c.LCNRV_WRITEDOWN.ref.sheet,
            period: pd.period,
            title: `${pd.period}: LCNRV Write-Down Proof`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expectedWd,
            actualValue: actualWd,
            formattedExpected: fmtExp,
            formattedActual: fmtAct,
            detail: ok
              ? `LCNRV Write-Down (${fmtAct}) equals max(0, Cost - max(0, NRV)).`
              : `LCNRV Write-Down mismatch of ${formatMoneyExact(diff, primaryCurrency)} (expected ${fmtExp}, reported ${fmtAct}).`,
            refs: collectRefs(costCell, c.OBSOLESCENCE_RESERVE, c.NRV, c.LCNRV_WRITEDOWN),
          });
        }
      }
    }

    // ── 5. Physical Unit Rollforward & Weighted-Average / Perpetual Unit Costing ──
    if (!hasAnyErrorKey(pd, ["BEG_UNITS", "UNITS_PURCHASED", "UNITS_SOLD", "UNITS_SCRAPPED", "END_UNITS", "COST_AVAILABLE", "UNITS_AVAILABLE", "UNIT_COST", "END_INVENTORY"])) {
      // RT30-12: Domain non-negativity on Beg Units & Units Purchased
      for (const [uCell, uLabel] of [
        [c.BEG_UNITS, "Beginning Units"],
        [c.UNITS_PURCHASED, "Units Purchased"],
      ] as const) {
        if (uCell && uCell.value < -unitTol(Math.abs(uCell.value), [uCell])) {
          pushCheck({
            kind: "INV_UNIT_COST_PROOF",
            sheet: uCell.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Negative ${uLabel}`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: uCell.value,
            formattedExpected: ">= 0 units",
            formattedActual: formatUnits(uCell.value),
            detail: `${uLabel} (${formatUnits(uCell.value)}) cannot be negative.`,
            refs: collectRefs(uCell),
          });
        }
      }

      if (c.BEG_UNITS && c.END_UNITS) {
        const purchU = c.UNITS_PURCHASED?.value ?? 0;
        const soldU = c.UNITS_SOLD ? Math.abs(c.UNITS_SOLD.value) : 0;
        const scrapU = c.UNITS_SCRAPPED ? Math.abs(c.UNITS_SCRAPPED.value) : 0;
        const expectedUnits = c.BEG_UNITS.value + purchU - soldU - scrapU;
        const tol = unitTol(Math.max(Math.abs(expectedUnits), Math.abs(c.END_UNITS.value)), [c.BEG_UNITS, c.UNITS_PURCHASED, c.UNITS_SOLD, c.UNITS_SCRAPPED, c.END_UNITS]);
        const diff = c.END_UNITS.value - expectedUnits;
        const ok = Math.abs(diff) <= tol && c.END_UNITS.value >= -tol;
        pushCheck({
          kind: "INV_UNIT_COST_PROOF",
          sheet: c.END_UNITS.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Physical Inventory Unit Rollforward`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedUnits,
          actualValue: c.END_UNITS.value,
          formattedExpected: formatUnits(expectedUnits),
          formattedActual: formatUnits(c.END_UNITS.value),
          detail: ok
            ? `Ending Units (${formatUnits(c.END_UNITS.value)}) reconciles exactly: Beg + Purchased - Sold${scrapU > 0 ? " - Scrapped" : ""}.`
            : `Physical unit rollforward break of ${formatUnits(diff)} (expected ${formatUnits(expectedUnits)}, reported ${formatUnits(c.END_UNITS.value)}).`,
          refs: collectRefs(c.BEG_UNITS, c.UNITS_PURCHASED, c.UNITS_SOLD, c.UNITS_SCRAPPED, c.END_UNITS),
        });
      }

      // RT30-12: Inter-period Physical Units Opening Carryforward!
      if (!isSkuSchedule && !isTotalCol && prevNonSummary?.cells.END_UNITS && c.BEG_UNITS) {
        const prevEnd = prevNonSummary.cells.END_UNITS;
        const tol = unitTol(Math.max(Math.abs(prevEnd.value), Math.abs(c.BEG_UNITS.value)), [prevEnd, c.BEG_UNITS]);
        const diff = c.BEG_UNITS.value - prevEnd.value;
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "INV_UNIT_COST_PROOF",
          sheet: c.BEG_UNITS.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Physical Units Opening Carryforward`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevEnd.value,
          actualValue: c.BEG_UNITS.value,
          formattedExpected: formatUnits(prevEnd.value),
          formattedActual: formatUnits(c.BEG_UNITS.value),
          detail: ok
            ? `Beginning Units (${formatUnits(c.BEG_UNITS.value)}) ties to prior ${prevNonSummary.period} Ending Units.`
            : `Physical units opening carryforward break of ${formatUnits(diff)} (${pd.period} Beg ${formatUnits(c.BEG_UNITS.value)} != ${prevNonSummary.period} End ${formatUnits(prevEnd.value)}).`,
          refs: collectRefs(prevEnd, c.BEG_UNITS),
        });
      }

      if (c.COST_AVAILABLE && c.UNITS_AVAILABLE && c.UNIT_COST) {
        if (c.UNITS_AVAILABLE.value <= 0) {
          pushCheck({
            kind: "INV_UNIT_COST_PROOF",
            sheet: c.UNITS_AVAILABLE.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Invalid Units Available Domain`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 1,
            actualValue: c.UNITS_AVAILABLE.value,
            formattedExpected: "> 0 units",
            formattedActual: formatUnits(c.UNITS_AVAILABLE.value),
            detail: `Units Available for Sale (${formatUnits(c.UNITS_AVAILABLE.value)}) must be positive to compute Weighted-Average Unit Cost.`,
            refs: collectRefs(c.UNITS_AVAILABLE),
          });
        } else {
          const expectedUc = c.COST_AVAILABLE.value / c.UNITS_AVAILABLE.value;
          // RT30-11: Honor explicit userMat (e.g. materiality=0) instead of hardcoded $0.01 floor!
          const ucTol =
            userMat !== undefined
              ? Math.max(userMat, 1e-9, Math.abs(expectedUc) * 1e-12)
              : Math.max(0.005, Math.abs(expectedUc) * 1e-3);
          const diff = c.UNIT_COST.value - expectedUc;
          const ok = Math.abs(diff) <= ucTol;
          pushCheck({
            kind: "INV_UNIT_COST_PROOF",
            sheet: c.UNIT_COST.ref.sheet,
            period: pd.period,
            title: `${pd.period}: Weighted-Average Unit Cost Proof`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expectedUc,
            actualValue: c.UNIT_COST.value,
            formattedExpected: `${currencySymbol(primaryCurrency)}${expectedUc.toFixed(4)}/unit`,
            formattedActual: `${currencySymbol(primaryCurrency)}${c.UNIT_COST.value.toFixed(4)}/unit`,
            detail: ok
              ? `Weighted-Average Unit Cost (${currencySymbol(primaryCurrency)}${c.UNIT_COST.value.toFixed(4)}) equals Cost Available (${formatMoney(c.COST_AVAILABLE.value, primaryCurrency)}) / Units Available (${formatUnits(c.UNITS_AVAILABLE.value)}).`
              : `Weighted-Average Unit Cost variance of ${currencySymbol(primaryCurrency)}${diff.toFixed(4)}/unit (expected ${currencySymbol(primaryCurrency)}${expectedUc.toFixed(4)}, reported ${currencySymbol(primaryCurrency)}${c.UNIT_COST.value.toFixed(4)}).`,
            refs: collectRefs(c.COST_AVAILABLE, c.UNITS_AVAILABLE, c.UNIT_COST),
          });
        }
      }

      if (c.END_UNITS && c.UNIT_COST && c.END_INVENTORY) {
        const expectedVal = c.END_UNITS.value * c.UNIT_COST.value;
        // RT30-11: Only apply cents rounding envelope when userMat is NOT explicitly specified!
        const roundingEnv = userMat !== undefined ? 0 : Math.abs(c.END_UNITS.value) * 0.005;
        const tol = Math.max(moneyTol(Math.max(Math.abs(expectedVal), Math.abs(c.END_INVENTORY.value)), [c.END_INVENTORY]), roundingEnv);
        const diff = c.END_INVENTORY.value - expectedVal;
        const ok = Math.abs(diff) <= tol && c.UNIT_COST.value >= 0;
        const [fmtExp, fmtAct] = formatMoneyPair(expectedVal, c.END_INVENTORY.value, primaryCurrency, !ok);
        pushCheck({
          kind: "INV_UNIT_COST_PROOF",
          sheet: c.END_INVENTORY.ref.sheet,
          period: pd.period,
          title: `${pd.period}: Ending Inventory = Ending Units × Unit Cost`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expectedVal,
          actualValue: c.END_INVENTORY.value,
          formattedExpected: fmtExp,
          formattedActual: fmtAct,
          detail: ok
            ? `Ending Inventory (${fmtAct}) ties to Ending Units (${formatUnits(c.END_UNITS.value)}) × Unit Cost (${formatMoney(c.UNIT_COST.value, primaryCurrency)}).`
            : `Ending Inventory valuation break of ${formatMoneyExact(diff, primaryCurrency)}: ${formatUnits(c.END_UNITS.value)} × ${formatMoney(c.UNIT_COST.value, primaryCurrency)} = ${fmtExp}, reported ${fmtAct}.`,
          refs: collectRefs(c.END_UNITS, c.UNIT_COST, c.END_INVENTORY),
        });
      }
    }

    if (!isTotalCol) prevNonSummary = pd;
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: InventoryAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let latestIdx = schedule.length - 1;
  for (let i = mergedPeriods.length - 1; i >= 0; i--) {
    if (!isSummaryRollup(mergedPeriods[i]!)) {
      latestIdx = i;
      break;
    }
  }
  const latest = latestIdx >= 0 ? schedule[latestIdx] : undefined;
  const latestGran = latestIdx >= 0 ? mergedPeriods[latestIdx]!.granularity : undefined;
  const annualizeFactor =
    latestGran === "MONTH" ? 12 : latestGran === "QUARTER" ? 4 : latestGran === "HALF" ? 2 : latestGran === "YEAR" ? 1 : undefined;
  const latestAvgInv =
    latest?.begInventory !== undefined && latest?.endInventory !== undefined
      ? 0.5 * (latest.begInventory + latest.endInventory)
      : latest?.endInventory;
  const latestTurnover =
    latest?.cogs !== undefined && latestAvgInv !== undefined && latestAvgInv > 0 && annualizeFactor !== undefined
      ? (Math.abs(latest.cogs) * annualizeFactor) / latestAvgInv
      : undefined;
  const latestDio = latestTurnover !== undefined && latestTurnover > 0 ? 365 / latestTurnover : undefined;

  const metrics: InventorySummaryMetrics = {
    standardLabel: "ASC 330 / IAS 2",
    periodCount: schedule.length,
    latestPeriod: latest?.period,
    latestEndingInventory: latest?.endInventory,
    latestCogs: latest?.cogs !== undefined ? Math.abs(latest.cogs) : undefined,
    latestObsolescenceReserve: latest?.obsolescenceReserve !== undefined ? Math.abs(latest.obsolescenceReserve) : undefined,
    latestLifoReserve: latest?.lifoReserve,
    latestLcnrvWriteDown: latest?.lcnrvWriteDown !== undefined ? Math.abs(latest.lcnrvWriteDown) : undefined,
    latestEndingUnits: latest?.endUnits,
    latestUnitCost: latest?.unitCost,
    latestInventoryTurnover: latestTurnover,
    latestDioDays: latestDio,
  };

  if (checks.length === 0) {
    warnings.push("Inventory labels detected, but insufficient paired components to execute ASC 330 / IAS 2 verification checks.");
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

/** Build Big 4 / Controllership ASC 330 / IAS 2 Inventory Valuation & COGS Rollforward Audit Memo Markdown! */
export function buildInventoryMemoMarkdown(
  report: InventoryAuditReport,
  engagement?: EngagementMetadata,
): string {
  const cur = report.currency;
  const m = report.metrics;
  const lines: string[] = [
    `# Crossfoot Institutional ASC 330 / IAS 2 Inventory Valuation & COGS Rollforward Audit Memo`,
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
    lines.push(`## Executive Inventory Summary (${mdEsc(m.latestPeriod ?? "Latest Period")})`, ``);
    if (m.latestEndingInventory !== undefined) lines.push(`- **Ending Inventory:** ${formatMoney(m.latestEndingInventory, cur)}`);
    if (m.latestCogs !== undefined) lines.push(`- **Cost of Goods Sold (COGS):** ${formatMoney(m.latestCogs, cur)}`);
    if (m.latestObsolescenceReserve !== undefined) lines.push(`- **Obsolescence Reserve:** ${formatMoney(m.latestObsolescenceReserve, cur)}`);
    if (m.latestLifoReserve !== undefined) lines.push(`- **LIFO Reserve:** ${formatMoney(m.latestLifoReserve, cur)}`);
    if (m.latestLcnrvWriteDown !== undefined) lines.push(`- **LCNRV Write-Down:** ${formatMoney(m.latestLcnrvWriteDown, cur)}`);
    if (m.latestInventoryTurnover !== undefined) {
      lines.push(
        `- **Inventory Turnover / DIO:** ${m.latestInventoryTurnover.toFixed(2)}×${
          m.latestDioDays !== undefined ? ` (${m.latestDioDays.toFixed(1)} days)` : ""
        }`,
      );
    }
    lines.push(``);
  }

  if (report.checks.length > 0) {
    lines.push(
      `## ASC 330 / IAS 2 Mathematical Verification Schedule`,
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
