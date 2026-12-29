/**
 * Crossfoot v4.5.0 — Institutional ASC 280 / IFRS 8 & ASU 2023-07 Segment Reporting,
 * Intersegment Eliminations, CODM Profit Measure Bridge, 75% Revenue Practical Limit,
 * 10% Quantitative Threshold & Geographic Disaggregation Audit Engine!
 *
 * Hardened against Round 35 Staff Red-Team Audit (RT35-01 .. RT35-15):
 *  - RT35-01: 75% External Revenue Practical Limit derives external revenue as `Total - Intersegment` when External row is absent, and emits WARNING (never false PASS!) when intersegment eliminations exist without external/intersegment separation!
 *  - RT35-02: Embedded Geographic Disaggregation emits `SEG_EVAL_ERROR` for every formula error across all columns!
 *  - RT35-03: CHECK 1C enforces Consolidated Intersegment Revenue === 0, catches missing/blank eliminations, and includes Consolidated column in error gating!
 *  - RT35-04: ASU 2023-07 CHECK 2A infers signed P&L vs expense-magnitude convention from Significant Segment Expenses, preserving net income/credits in Other Segment Items, and excludes expense subtotals!
 *  - RT35-06: Explicit SUBTOTAL role prevents double-counting "Total Reportable Segments", prioritizes ELIMINATION over CONSOLIDATED/CORPORATE, and recognizes Layout B "Total Revenue/Profit/Assets"!
 *  - RT35-07: Robust multi-period header detection (`9M/LTM/TTM/CY/Restated/YoY %`) prevents multi-year stacked tables from misclassifying as Layout A!
 *  - RT35-08: Vertical CODM Profit Bridge recognizes Corporate Expense/Overhead rows & infers expense sign properly!
 *  - RT35-09: Embedded Geographic table evaluates all columns, skips sub-headers, selects grand-total (ignoring regional subtotals), and uses sheet-local consolidated revenue!
 *  - RT35-10: Per-sheet `sheetConsolRev` isolation & primaryCurrency-locked summary metrics!
 *  - RT35-14/15: Layout B 10% Profit & Assets watches, all Major Customer rows with safe percent normalization, unit-subtitle preservation, `($ in M)` scale regex & aligned snapshots!
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export type SegmentCheckKind =
  | "SEG_REVENUE_ROLLUP_PROOF"
  | "SEG_PROFIT_BRIDGE_PROOF"
  | "SEG_ASSETS_CAPEX_DA_PROOF"
  | "SEG_75PCT_THRESHOLD_PROOF"
  | "SEG_10PCT_QUANTITATIVE_TEST"
  | "SEG_GEOGRAPHIC_DISAGGREGATION_PROOF"
  | "SEG_EVAL_ERROR";

export interface SegmentCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface SegmentAuditCheck {
  id: string;
  kind: SegmentCheckKind;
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
  refs: SegmentCellRef[];
}

export interface SegmentSnapshot {
  sheet: string;
  currency: string;
  name: string;
  role: "REPORTABLE" | "ALL_OTHER" | "CORPORATE" | "ELIMINATION" | "CONSOLIDATED" | "GEOGRAPHIC";
  period?: string;
  externalRevenue?: number;
  intersegmentRevenue?: number;
  totalRevenue?: number;
  significantExpenses?: number;
  otherSegmentItems?: number;
  segmentProfit?: number;
  pretaxIncome?: number;
  segmentAssets?: number;
  capex?: number;
  depreciationAmort?: number;
  longLivedAssets?: number;
  refs: SegmentCellRef[];
}

export interface SegmentAuditMetrics {
  standardLabel: string;
  reportableSegmentCount: number;
  geographicRegionCount: number;
  consolidatedRevenue?: number;
  reportableExternalRevCoveragePct?: number;
  consolidatedProfit?: number;
  consolidatedAssets?: number;
  intersegmentEliminationAmount?: number;
}

export interface SegmentAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: SegmentAuditMetrics;
  segments: SegmentSnapshot[];
  checks: SegmentAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface SegmentAuditOptions {
  materiality?: number;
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

// RT35-15: Support `($ in M)`, `(USD in M)`, `($ in K)`, `($ in B)`, `(€ in mn)`, `(£ in bn)`, `($000s)`!
function detectUnitScaleFromText(text: string): number {
  const l = text.toLowerCase();
  if (
    /\b(?:in|expressed\s+in|\$|€|£|¥)?\s*billions?\b|\(\s*(?:in\s+)?(?:usd|eur|gbp|cad|aud|chf|jpy|\$|€|£|¥)?\s*(?:in\s+)?bn?\s*\)/i.test(
      l,
    )
  ) {
    return 1e9;
  }
  if (
    /\b(?:in|expressed\s+in|\$|€|£|¥)?\s*millions?\b|\(\s*(?:in\s+)?(?:usd|eur|gbp|cad|aud|chf|jpy|\$|€|£|¥)?\s*(?:in\s+)?m(?:m|n)?\s*\)/i.test(
      l,
    )
  ) {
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

// RT35-07: Recognize 3M/6M/9M/LTM/TTM/CY, optional (Restated|Actual|Budget|Preliminary|Unaudited|Est) suffixes & YoY/QoQ variance columns!
function isPeriodComparisonHeader(text: string): boolean {
  const t = text.trim();
  return /^(?:yoy|qoq|mom|change|var(?:iance)?|delta|diff|%?\s*change|yoy\s*%?|qoq\s*%?|bps|\$\s*change|%\s*of\s+total)$/i.test(t);
}

function isPureFiscalPeriodHeader(text: string): boolean {
  const t = text
    .trim()
    .replace(/\(\s*(?:restated|actual|budget|preliminary|unaudited|audited|est\.?|projected|pro\s*forma|revised)\s*\)/gi, "")
    .replace(/\b(?:restated|actual|budget|preliminary|unaudited|audited|est\.?|projected)\b/gi, "")
    .trim();
  if (!t) return false;
  return /^(?:(?:fy|cy)\s*'?\d{2,4}[ae]?|\d{4}[ae]?|q[1-4][\s'-]*(?:fy\s*)?\d{2,4}[ae]?|\d{4}[\s'-]*q[1-4][ae]?|h[12][\s'-]*(?:fy\s*)?\d{2,4}[ae]?|(?:3m|6m|9m|12m|ytd|ltm|ttm)[\s'-]*\d{0,4}[ae]?|year\s*\d+)$/i.test(
    t,
  );
}

type ColumnRole = "REPORTABLE" | "ALL_OTHER" | "CORPORATE" | "ELIMINATION" | "CONSOLIDATED" | "SUBTOTAL";

// RT35-06: Explicit SUBTOTAL exclusion, ELIMINATION before CONSOLIDATED/CORPORATE, and Layout B row totals!
function classifySegmentColumnRole(header: string, isStackedRow = false): ColumnRole {
  const l = header.trim().toLowerCase().replace(/\s+/g, " ");
  // Explicit operating-segment subtotal (MUST NOT be double-counted as REPORTABLE or treated as CONSOLIDATED!)
  if (/\b(?:total\s+(?:reportable|operating)\s+segments?|subtotal(?:\s+segments?)?|reportable\s+segments?\s+total)\b/i.test(l)) {
    return "SUBTOTAL";
  }
  // Eliminations take precedence over Consolidated/Corporate ("Consolidated Eliminations", "Corporate & Eliminations", "Total Eliminations")
  if (/\b(?:eliminations?|intersegment\s+elim|intercompany\s+elim|elim\.?)\b/i.test(l)) {
    return "ELIMINATION";
  }
  if (
    /\b(?:consolidated|total\s+consolidated|consolidated\s+total|grand\s+total|total\s+company|total\s+group|^total$)\b/i.test(l) ||
    (isStackedRow &&
      /^total\s+(?:segment\s+|geographic\s+|consolidated\s+)?(?:revenues?|net\s+sales|sales|profit|operating\s+income|pre[\s-]*tax\s+income|income|assets?|long[\s-]*lived\s+assets?)$/i.test(
        l,
      ))
  ) {
    return "CONSOLIDATED";
  }
  if (/\b(?:all\s+other|other\s+segments?|non[\s-]*reportable|other\s+operations)\b/i.test(l)) {
    return "ALL_OTHER";
  }
  if (/\b(?:corporate|unallocated|headquarters|hq|reconciling|shared\s+services|corporate\s*(?:&|and)\s*other)\b/i.test(l)) {
    return "CORPORATE";
  }
  return "REPORTABLE";
}

type RowMetricKey =
  | "EXTERNAL_REV"
  | "INTERSEGMENT_REV"
  | "TOTAL_REV"
  | "SIGNIFICANT_EXP"
  | "SIGNIFICANT_EXP_SUBTOTAL"
  | "OTHER_SEG_ITEMS"
  | "SEG_PROFIT"
  | "INTEREST_OTHER_RECON"
  | "PRETAX_INCOME"
  | "SEG_ASSETS"
  | "CAPEX"
  | "DA"
  | "MAJOR_CUSTOMER_REV"
  | "MAJOR_CUSTOMER_PCT";

function classifyColumnarMetricRow(rawLabel: string): RowMetricKey | null {
  const l = rawLabel.trim().toLowerCase().replace(/\s+/g, " ");
  if (!l || l.length > 140) return null;
  if (/\b(?:goodwill|pbo|pension|lease\s+liability|cecl|derivative|hedge|aoci|inventory|lifo|deferred\s+revenue|unearned\s+revenue)\b/i.test(l)) {
    return null;
  }

  if (/\b(?:major\s+customer|top\s+customer|largest\s+customer|single[\s-]*customer|customer\s+[a-z0-9]+\s+concentration)\b/i.test(l)) {
    if (/%|\bpct\b|\bpercent\b|\bconcentration\b|\bshare\b/i.test(l)) return "MAJOR_CUSTOMER_PCT";
    return "MAJOR_CUSTOMER_REV";
  }
  if (/\b(?:intersegment\s+(?:revenue|sales)|inter[\s-]*segment\s+(?:revenue|sales)|intercompany\s+(?:revenue|sales))\b/i.test(l)) {
    return "INTERSEGMENT_REV";
  }
  if (/\b(?:external\s+(?:revenue|sales|customer\s+revenue)|revenue\s+from\s+external\s+customers|third[\s-]*party\s+revenue)\b/i.test(l)) {
    return "EXTERNAL_REV";
  }
  if (/\b(?:total\s+(?:segment\s+)?(?:revenues?|net\s+sales)|segment\s+(?:revenues?|net\s+sales)|net\s+(?:sales|revenues?)|^revenues?$)\b/i.test(l)) {
    return "TOTAL_REV";
  }
  // RT35-15: Distinguish "Total Significant Segment Expenses" subtotal from component expense lines!
  if (/\btotal\s+significant\s+segment\s+expenses?\b/i.test(l)) {
    return "SIGNIFICANT_EXP_SUBTOTAL";
  }
  if (/\b(?:significant\s+segment\s+expenses?|segment\s+(?:cost\s+of\s+(?:revenue|sales)|operating\s+expenses?|cogs|opex|r&d|sg&a))\b/i.test(l)) {
    return "SIGNIFICANT_EXP";
  }
  if (/\b(?:other\s+segment\s+items?|other\s+segment\s+expenses?)\b/i.test(l)) {
    return "OTHER_SEG_ITEMS";
  }
  if (/\b(?:income\s+before\s+(?:income\s+)?taxes?|pre[\s-]*tax\s+income|earnings\s+before\s+taxes?|ebt\b|consolidated\s+pre[\s-]*tax)\b/i.test(l)) {
    return "PRETAX_INCOME";
  }
  // RT35-08: Classify Unallocated Corporate / Corporate Expense / Interest reconciling rows BEFORE SEG_PROFIT!
  if (
    /\b(?:unallocated\s+(?:corporate|interest|other|expenses?)|corporate\s+(?:expense|overhead|costs?|items?|&\s*unallocated)|headquarters\s+(?:expense|costs?)|interest\s+(?:expense|income)|net\s+interest|other\s+(?:non[\s-]*operating|reconciling))\b/i.test(
      l,
    )
  ) {
    return "INTEREST_OTHER_RECON";
  }
  if (/\b(?:segment\s+(?:profit|operating\s+income|ebitda|adjusted\s+ebitda|ebit|income|margin\s*\$)|operating\s+income|adjusted\s+ebitda|codm\s+(?:profit|measure))\b/i.test(l)) {
    return "SEG_PROFIT";
  }
  if (/\b(?:segment\s+assets?|total\s+assets?|identifiable\s+assets?)\b/i.test(l)) {
    return "SEG_ASSETS";
  }
  if (/\b(?:capital\s+expenditures?|capex|additions\s+to\s+(?:pp&e|property|long[\s-]*lived))\b/i.test(l)) {
    return "CAPEX";
  }
  if (/\b(?:depreciation\s*(?:and|&)\s*amortization|d\s*&\s*a|segment\s+d&a)\b/i.test(l)) {
    return "DA";
  }
  return null;
}

type StackedSection = "NONE" | "SEG_REV" | "SEG_PROFIT" | "SEG_ASSETS" | "GEO_REV" | "GEO_LLA";

function detectStackedSection(label: string): StackedSection | null {
  const l = label.trim().toLowerCase().replace(/\s+/g, " ");
  if (!l) return null;
  if (/\b(?:geographic|geography|region|country|disaggregated)\b/i.test(l)) {
    if (/\b(?:long[\s-]*lived\s+assets?|pp&e|property|assets?)\b/i.test(l)) return "GEO_LLA";
    if (/\b(?:revenue|sales|disaggregation)\b/i.test(l)) return "GEO_REV";
  }
  if (/\b(?:segment\s+(?:revenue|net\s+sales)|revenue\s+by\s+(?:operating\s+)?segment|reportable\s+segment\s+revenue)\b/i.test(l)) {
    return "SEG_REV";
  }
  if (/\b(?:segment\s+(?:profit|operating\s+income|ebitda|adjusted\s+ebitda)|operating\s+income\s+by\s+segment|reconciliation\s+to\s+(?:consolidated\s+)?(?:pre[\s-]*tax|operating)\s+income)\b/i.test(l)) {
    return "SEG_PROFIT";
  }
  if (/\b(?:segment\s+assets?|assets?\s+by\s+segment|total\s+assets?\s+by\s+segment)\b/i.test(l)) {
    return "SEG_ASSETS";
  }
  return null;
}

function isUnitSubtitleOrColumnHint(label: string): boolean {
  const t = label.trim().toLowerCase();
  if (!t) return true;
  if (/^\(.*(?:millions?|thousands?|billions?|000s?|in\s+(?:\$|€|£|usd|eur|gbp|m|k|b)).*\)$/.test(t)) return true;
  if (/^(?:region|country|geography|segment|operating\s+segment|line\s+item|in\s+(?:millions?|thousands?|billions?))$/.test(t)) return true;
  return false;
}

function isSegmentSheetRelevant(bannerText: string): boolean {
  return /\b(?:asc\s*280|ifrs\s*8|asu\s*2023[\s-]*07|segment\s+report|operating\s+segments?|reportable\s+segments?|codm|intersegment|geographic\s+(?:revenue|disaggregation|long[\s-]*lived))\b/i.test(
    bannerText,
  );
}

/**
 * Run institutional ASC 280 / IFRS 8 & ASU 2023-07 Segment Reporting & Geographic Disaggregation Audit.
 */
export function runSegmentAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: SegmentAuditOptions = {},
): SegmentAuditReport {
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
      metrics: { standardLabel: "ASC 280 / IFRS 8", reportableSegmentCount: 0, geographicRegionCount: 0 },
      segments: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["Load an Excel (.xlsx/.csv) ASC 280 / IFRS 8 segment reporting or geographic disaggregation workbook."],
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

  const checks: SegmentAuditCheck[] = [];
  const warnings: string[] = [];
  const segments: SegmentSnapshot[] = [];
  let checkSeq = 0;

  const pushCheck = (c: Omit<SegmentAuditCheck, "id">) => {
    checkSeq += 1;
    checks.push({ id: `SEG-${checkSeq}`, ...c });
  };

  let primaryCurrency: string | null = null;
  const seenCurrencies = new Set<string>();
  let primaryStandard = "ASC 280 / IFRS 8";
  let anySheetMatched = false;

  // RT35-10: Primary-currency-locked summary metrics (never overwritten by secondary-currency sheets!)
  let metricConsolRev: number | undefined;
  let metricCoveragePct: number | undefined;
  let metricConsolProfit: number | undefined;
  let metricConsolAssets: number | undefined;
  let metricIntersegElim: number | undefined;
  const reportableNames = new Set<string>();
  const geoNames = new Set<string>();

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
      if (cell.row <= 5) {
        const s = getStringFromCell(cell);
        if (s) bannerText += s + " ";
      }
    }

    let rowLabelsJoined = "";
    for (let r = 1; r <= Math.min(maxRow, 120); r++) {
      const c1 = grid.get(`${r}:1`);
      if (c1) {
        const s = getStringFromCell(c1);
        if (s) rowLabelsJoined += s + " ";
      }
    }
    const fullContextText = bannerText + " " + rowLabelsJoined;
    if (!isSegmentSheetRelevant(fullContextText)) continue;

    const ccy = detectCurrency(bannerText) ?? wbCurrency;
    const detScale = detectUnitScaleFromText(bannerText);
    const sheetScale = detScale !== 1 ? detScale : wbScale;
    const moneyTol = hasExplicitMateriality
      ? Math.max(materiality, 1e-6 * sheetScale)
      : Math.max(1, sheetScale * 0.01);

    const mentionsIfrs8 = /\bifrs\s*8\b/i.test(fullContextText);
    const mentionsAsc280 = /\basc\s*280\b|\basu\s*2023[\s-]*07\b/i.test(fullContextText);
    const stdLbl =
      mentionsAsc280 && !mentionsIfrs8
        ? /\basu\s*2023[\s-]*07\b/i.test(fullContextText)
          ? "ASC 280 / ASU 2023-07"
          : "ASC 280"
        : mentionsIfrs8 && !mentionsAsc280
          ? "IFRS 8"
          : "ASC 280 / IFRS 8";

    // Detect table header row (rows 1..15)
    let headerRow = -1;
    let headers: Array<{ col: number; label: string }> = [];
    for (let r = 1; r <= Math.min(maxRow, 15); r++) {
      const cols: Array<{ col: number; label: string }> = [];
      for (let c = 2; c <= Math.min(maxCol, 30); c++) {
        const cell = grid.get(`${r}:${c}`);
        if (!cell) continue;
        const num = getNumericFromCell(cell);
        const str = getStringFromCell(cell);
        if (num !== null && Number.isInteger(num) && num >= 1990 && num <= 2099 && !str) {
          cols.push({ col: c, label: `FY ${num}` });
        } else if (str && str.length <= 60 && !/^(?:line\s*item|description|metric|segment|region|note|ref)$/i.test(str)) {
          cols.push({ col: c, label: str });
        }
      }
      if (cols.length >= 2 && cols.length > headers.length) {
        headers = cols;
        headerRow = r;
      }
    }
    if (headers.length === 0) continue;

    // RT35-07: Decide Layout A vs Layout B accurately (never misclassify multi-period stacked tables with YoY/Total/9M/LTM/Restated!)
    const periodHeaders = headers.filter((h) => isPureFiscalPeriodHeader(h.label));
    const comparisonHeaders = headers.filter((h) => isPeriodComparisonHeader(h.label));
    const nonPeriodHeaders = headers.filter((h) => !isPureFiscalPeriodHeader(h.label) && !isPeriodComparisonHeader(h.label));
    const hasConsolOrElimCol = nonPeriodHeaders.some((h) => {
      const role = classifySegmentColumnRole(h.label);
      return role === "CONSOLIDATED" || role === "ELIMINATION" || role === "CORPORATE" || role === "ALL_OTHER";
    });
    const isColumnarSegmentLayout =
      periodHeaders.length === 0 && (hasConsolOrElimCol || nonPeriodHeaders.length >= 3) && comparisonHeaders.length === 0;

    // RT35-10: Sheet-local consolidated metrics so intra-sheet checks NEVER read another sheet's currency/revenue!
    let sheetConsolRev: number | undefined;
    let sheetCoveragePct: number | undefined;
    let sheetConsolProfit: number | undefined;
    let sheetConsolAssets: number | undefined;
    let sheetIntersegElim: number | undefined;
    const sheetChecksBefore = checks.length;

    if (isColumnarSegmentLayout) {
      // ── LAYOUT A: Columnar Segment Table ──
      const colSpecs = headers.map((h) => ({
        col: h.col,
        label: h.label,
        role: classifySegmentColumnRole(h.label),
      }));

      const rowDataByMetric = new Map<
        RowMetricKey,
        Array<{
          label: string;
          isExplicitDeduction: boolean;
          values: Map<number, { value: number; raw: number; isPctFmt: boolean; ref: SegmentCellRef }>;
          errors: Map<number, { errCode: string; ref: SegmentCellRef }>;
        }>
      >();

      // RT35-02 & RT35-09: Multi-column embedded Geographic Disaggregation table!
      let geoSection: "NONE" | "GEO_REV" | "GEO_LLA" = "NONE";
      let geoJustEntered = false;
      const geoRowsByType: Record<
        "GEO_REV" | "GEO_LLA",
        Array<{
          label: string;
          isGrandTotal: boolean;
          isSubtotal: boolean;
          values: Map<number, { value: number; ref: SegmentCellRef }>;
          errors: Map<number, { errCode: string; ref: SegmentCellRef }>;
        }>
      > = { GEO_REV: [], GEO_LLA: [] };
      const geoColLabels = new Map<number, string>();

      for (let r = headerRow + 1; r <= Math.min(maxRow, 300); r++) {
        const c1 = grid.get(`${r}:1`);
        const label = c1 ? getStringFromCell(c1) : "";
        if (!label) continue;

        const stackedHint = detectStackedSection(label);
        const hasAnyDataInSheetCols = (() => {
          for (let c = 2; c <= Math.min(maxCol, 30); c++) {
            const cell = grid.get(`${r}:${c}`);
            if (cell && (getNumericFromCell(cell) !== null || getCellErrorString(cell) !== null)) return true;
          }
          return false;
        })();

        if ((stackedHint === "GEO_REV" || stackedHint === "GEO_LLA") && !hasAnyDataInSheetCols) {
          geoSection = stackedHint;
          geoJustEntered = true;
          continue;
        }
        if (geoSection !== "NONE") {
          // RT35-09: Skip a single sub-header row (e.g., ["Region", "FY 2024", "FY 2025"]) right under the geo section banner!
          if (!hasAnyDataInSheetCols) {
            if (geoJustEntered || isUnitSubtitleOrColumnHint(label)) {
              for (let c = 2; c <= Math.min(maxCol, 30); c++) {
                const cell = grid.get(`${r}:${c}`);
                const s = cell ? getStringFromCell(cell) : "";
                if (s) geoColLabels.set(c, s);
              }
              geoJustEntered = false;
              continue;
            }
            geoSection = "NONE";
            continue;
          }
          geoJustEntered = false;

          const vals = new Map<number, { value: number; ref: SegmentCellRef }>();
          const errs = new Map<number, { errCode: string; ref: SegmentCellRef }>();
          const rowSc = detectUnitScaleFromText(label);
          const effSc = rowSc !== 1 ? rowSc : sheetScale;

          for (let c = 2; c <= Math.min(maxCol, 30); c++) {
            const cell = grid.get(`${r}:${c}`);
            if (!cell) continue;
            const err = getCellErrorString(cell);
            if (err) {
              // RT35-02: Emit SEG_EVAL_ERROR immediately for embedded geographic formula errors!
              errs.set(c, { errCode: err, ref: { sheet: sheet.name, address: cell.address, label } });
              pushCheck({
                kind: "SEG_EVAL_ERROR",
                sheet: sheet.name,
                period: geoColLabels.get(c) ?? "Geographic",
                title: `Formula Error on ${label} (${geoColLabels.get(c) ?? "Geographic"})`,
                status: "FAIL",
                severity: "RED",
                formattedExpected: "Finite numeric value",
                formattedActual: err,
                detail: `Cell ${sheet.name}!${cell.address} ("${label}") evaluated to Excel error ${err}.`,
                refs: [{ sheet: sheet.name, address: cell.address, label }],
              });
              continue;
            }
            const num = getNumericFromCell(cell);
            if (num !== null) {
              vals.set(c, { value: num * effSc, ref: { sheet: sheet.name, address: cell.address, label } });
            }
          }

          const ll = label.trim().toLowerCase();
          const isGrandTotal = /\b(?:consolidated|grand\s+total|total\s+geographic|total\s+revenues?|total\s+long[\s-]*lived\s+assets?|^total$)\b/i.test(ll);
          const isSubtotal = !isGrandTotal && /\b(?:total|subtotal)\b/i.test(ll);
          geoRowsByType[geoSection].push({ label, isGrandTotal, isSubtotal, values: vals, errors: errs });
          continue;
        }

        const mKey = classifyColumnarMetricRow(label);
        if (!mKey) continue;

        const rowSc = detectUnitScaleFromText(label);
        const effSc = rowSc !== 1 ? rowSc : sheetScale;
        const isPctKey = mKey === "MAJOR_CUSTOMER_PCT";
        const isExplicitDeduction = /^(?:less\b[:\s-]*|\(\s*less\s*\)|deduct\b[:\s-]*)/i.test(label.trim());

        const vals = new Map<number, { value: number; raw: number; isPctFmt: boolean; ref: SegmentCellRef }>();
        const errs = new Map<number, { errCode: string; ref: SegmentCellRef }>();

        for (const cs of colSpecs) {
          const cell = grid.get(`${r}:${cs.col}`);
          if (!cell) continue;
          const errCode = getCellErrorString(cell);
          if (errCode) {
            errs.set(cs.col, { errCode, ref: { sheet: sheet.name, address: cell.address, label } });
            pushCheck({
              kind: "SEG_EVAL_ERROR",
              sheet: sheet.name,
              period: cs.label,
              title: `Formula Error on ${label} (${cs.label})`,
              status: "FAIL",
              severity: "RED",
              formattedExpected: "Finite numeric value",
              formattedActual: errCode,
              detail: `Cell ${sheet.name}!${cell.address} ("${label}" / "${cs.label}") evaluated to Excel error ${errCode}.`,
              refs: [{ sheet: sheet.name, address: cell.address, label }],
            });
            continue;
          }
          const num = getNumericFromCell(cell);
          if (num === null) continue;
          const pctFmt = isPercentFormatCode(cell.numFmt);
          vals.set(cs.col, {
            value: isPctKey ? num : num * effSc,
            raw: num,
            isPctFmt: pctFmt,
            ref: { sheet: sheet.name, address: cell.address, label },
          });
        }

        if (vals.size > 0 || errs.size > 0) {
          let list = rowDataByMetric.get(mKey);
          if (!list) {
            list = [];
            rowDataByMetric.set(mKey, list);
          }
          list.push({ label, isExplicitDeduction, values: vals, errors: errs });
        }
      }

      const firstRowOf = (k: RowMetricKey) => rowDataByMetric.get(k)?.[0];
      const consolCol = colSpecs.find((c) => c.role === "CONSOLIDATED");
      const elimCols = colSpecs.filter((c) => c.role === "ELIMINATION");
      const corpCols = colSpecs.filter((c) => c.role === "CORPORATE");
      const allOtherCols = colSpecs.filter((c) => c.role === "ALL_OTHER");
      const reportableCols = colSpecs.filter((c) => c.role === "REPORTABLE");
      // RT35-06: Exclude SUBTOTAL columns from horizontal roll-ups!
      const nonConsolCols = colSpecs.filter((c) => c.role !== "CONSOLIDATED" && c.role !== "SUBTOTAL");

      // RT35-14: Align SegmentSnapshot extraction with check semantics (firstRowOf for non-additive metrics, sum only for component expenses!)
      for (const cs of colSpecs) {
        if (cs.role === "SUBTOTAL") continue;
        if (cs.role === "REPORTABLE") reportableNames.add(cs.label);
        const snapRefs: SegmentCellRef[] = [];
        const getFirstVal = (k: RowMetricKey): number | undefined => {
          const cell = firstRowOf(k)?.values.get(cs.col);
          if (!cell) return undefined;
          snapRefs.push(cell.ref);
          return cell.value;
        };
        const getSumVal = (k: RowMetricKey): number | undefined => {
          const rows = rowDataByMetric.get(k);
          if (!rows || rows.length === 0) return undefined;
          let sum = 0;
          let found = false;
          for (const rr of rows) {
            const cell = rr.values.get(cs.col);
            if (cell) {
              sum += cell.value;
              snapRefs.push(cell.ref);
              found = true;
            }
          }
          return found ? sum : undefined;
        };
        const snap: SegmentSnapshot = {
          sheet: sheet.name,
          currency: ccy,
          name: cs.label,
          role: cs.role,
          externalRevenue: getFirstVal("EXTERNAL_REV"),
          intersegmentRevenue: getFirstVal("INTERSEGMENT_REV"),
          totalRevenue: getFirstVal("TOTAL_REV"),
          significantExpenses: getSumVal("SIGNIFICANT_EXP") ?? getFirstVal("SIGNIFICANT_EXP_SUBTOTAL"),
          otherSegmentItems: getSumVal("OTHER_SEG_ITEMS"),
          segmentProfit: getFirstVal("SEG_PROFIT"),
          pretaxIncome: getFirstVal("PRETAX_INCOME"),
          segmentAssets: getFirstVal("SEG_ASSETS"),
          capex: getFirstVal("CAPEX"),
          depreciationAmort: getFirstVal("DA"),
          refs: snapRefs,
        };
        if (snapRefs.length > 0) segments.push(snap);
      }

      const extRevRow = firstRowOf("EXTERNAL_REV");
      const interRevRow = firstRowOf("INTERSEGMENT_REV");
      const totRevRow = firstRowOf("TOTAL_REV");
      const segProfitRow = firstRowOf("SEG_PROFIT");
      const pretaxRow = firstRowOf("PRETAX_INCOME");
      const assetsRow = firstRowOf("SEG_ASSETS");
      const capexRow = firstRowOf("CAPEX");
      const daRow = firstRowOf("DA");

      // ── CHECK 1A: Per-Segment External + Intersegment = Total Revenue ──
      if (extRevRow && interRevRow && totRevRow) {
        for (const cs of colSpecs) {
          if (cs.role === "SUBTOTAL") continue;
          if (extRevRow.errors.has(cs.col) || interRevRow.errors.has(cs.col) || totRevRow.errors.has(cs.col)) continue;
          const eV = extRevRow.values.get(cs.col);
          const iV = interRevRow.values.get(cs.col);
          const tV = totRevRow.values.get(cs.col);
          if (eV && iV && tV) {
            const expTot = eV.value + iV.value;
            const diff = Math.abs(tV.value - expTot);
            pushCheck({
              kind: "SEG_REVENUE_ROLLUP_PROOF",
              sheet: sheet.name,
              period: cs.label,
              title:
                diff <= moneyTol
                  ? `Segment Revenue Composition (External + Intersegment = Total) (${cs.label})`
                  : `Segment Revenue Composition Break (${cs.label})`,
              status: diff <= moneyTol ? "PASS" : "FAIL",
              severity: diff <= moneyTol ? "GREEN" : "RED",
              expectedValue: expTot,
              actualValue: tV.value,
              formattedExpected: fmtCurrency(expTot, ccy),
              formattedActual: fmtCurrency(tV.value, ccy),
              detail:
                diff <= moneyTol
                  ? `${cs.label}: External (${fmtCurrency(eV.value, ccy)}) + Intersegment (${fmtCurrency(iV.value, ccy)}) ties to Total Revenue (${fmtCurrency(tV.value, ccy)}).`
                  : `${cs.label}: External + Intersegment = ${fmtCurrency(expTot, ccy)}, diverging from Total Revenue (${fmtCurrency(tV.value, ccy)}) by ${fmtCurrency(diff, ccy)}.`,
              refs: [eV.ref, iV.ref, tV.ref],
            });
          }
        }
      }

      // ── CHECK 1B: Horizontal Consolidated Revenue Roll-Up (ASC 280-10-50-30(a)) ──
      const revRollRow = totRevRow ?? extRevRow;
      if (revRollRow && consolCol && !revRollRow.errors.has(consolCol.col)) {
        const consCell = revRollRow.values.get(consolCol.col);
        const anyNonConsolErr = nonConsolCols.some((c) => revRollRow.errors.has(c.col));
        if (consCell && !anyNonConsolErr) {
          let sumParts = 0;
          const partRefs: SegmentCellRef[] = [];
          for (const cs of nonConsolCols) {
            const v = revRollRow.values.get(cs.col);
            if (v) {
              sumParts += v.value;
              partRefs.push(v.ref);
            }
          }
          if (partRefs.length >= 2) {
            sheetConsolRev = consCell.value;
            const diff = Math.abs(consCell.value - sumParts);
            pushCheck({
              kind: "SEG_REVENUE_ROLLUP_PROOF",
              sheet: sheet.name,
              period: consolCol.label,
              title:
                diff <= moneyTol
                  ? `Consolidated Segment Revenue Roll-Up Proof (ASC 280-10-50-30)`
                  : `Consolidated Segment Revenue Roll-Up Break (ASC 280-10-50-30)`,
              status: diff <= moneyTol ? "PASS" : "FAIL",
              severity: diff <= moneyTol ? "GREEN" : "RED",
              expectedValue: sumParts,
              actualValue: consCell.value,
              formattedExpected: fmtCurrency(sumParts, ccy),
              formattedActual: fmtCurrency(consCell.value, ccy),
              detail:
                diff <= moneyTol
                  ? `Sum of operating segments, other & eliminations (${fmtCurrency(sumParts, ccy)}) ties exactly to Consolidated Revenue (${fmtCurrency(consCell.value, ccy)}).`
                  : `Sum of segments & eliminations (${fmtCurrency(sumParts, ccy)}) diverges from Consolidated Revenue (${fmtCurrency(consCell.value, ccy)}) by ${fmtCurrency(diff, ccy)}.`,
              refs: [...partRefs, consCell.ref],
            });
          }
        }
      }

      // ── CHECK 1C: Intersegment Revenue Elimination Completeness Proof (RT35-03 hardened!) ──
      if (interRevRow) {
        const segInterCols = [...reportableCols, ...allOtherCols, ...corpCols];
        const allCheckedInterCols = [...segInterCols, ...elimCols, ...(consolCol ? [consolCol] : [])];
        const hasInterErr = allCheckedInterCols.some((c) => interRevRow.errors.has(c.col));
        if (!hasInterErr) {
          // Check Consolidated Intersegment Revenue MUST equal 0!
          const consolInter = consolCol ? interRevRow.values.get(consolCol.col) : undefined;
          if (consolInter && Math.abs(consolInter.value) > moneyTol) {
            pushCheck({
              kind: "SEG_REVENUE_ROLLUP_PROOF",
              sheet: sheet.name,
              period: consolCol!.label,
              title: `Uneliminated Consolidated Intersegment Revenue Break`,
              status: "FAIL",
              severity: "RED",
              expectedValue: 0,
              actualValue: consolInter.value,
              formattedExpected: fmtCurrency(0, ccy),
              formattedActual: fmtCurrency(consolInter.value, ccy),
              detail: `Consolidated Intersegment Revenue is ${fmtCurrency(consolInter.value, ccy)} instead of $0.00; all intersegment revenues must eliminate in consolidation under ASC 280-10-50-30.`,
              refs: [consolInter.ref],
            });
          }

          let sumSegInter = 0;
          const segInterRefs: SegmentCellRef[] = [];
          for (const cs of segInterCols) {
            const v = interRevRow.values.get(cs.col);
            if (v) {
              sumSegInter += v.value;
              segInterRefs.push(v.ref);
            }
          }
          let sumElim = 0;
          const elimRefs: SegmentCellRef[] = [];
          for (const ec of elimCols) {
            const v = interRevRow.values.get(ec.col) ?? totRevRow?.values.get(ec.col);
            if (v) {
              sumElim += v.value;
              elimRefs.push(v.ref);
            }
          }

          if (segInterRefs.length > 0 && Math.abs(sumSegInter) > moneyTol) {
            if (elimCols.length === 0 || elimRefs.length === 0) {
              // RT35-03: Never silently pass missing/blank eliminations when intersegment revenue is non-zero!
              pushCheck({
                kind: "SEG_REVENUE_ROLLUP_PROOF",
                sheet: sheet.name,
                period: "Eliminations",
                title: `Missing Intersegment Revenue Elimination Break`,
                status: "FAIL",
                severity: "RED",
                expectedValue: -sumSegInter,
                actualValue: 0,
                formattedExpected: fmtCurrency(-sumSegInter, ccy),
                formattedActual: fmtCurrency(0, ccy),
                detail: `Operating segments report ${fmtCurrency(sumSegInter, ccy)} of intersegment revenue, but no offsetting Intersegment Elimination amount was recorded.`,
                refs: segInterRefs,
              });
            } else {
              sheetIntersegElim = sumElim;
              const netInter = sumSegInter + sumElim;
              const diff = Math.abs(netInter);
              pushCheck({
                kind: "SEG_REVENUE_ROLLUP_PROOF",
                sheet: sheet.name,
                period: "Eliminations",
                title:
                  diff <= moneyTol
                    ? `Intersegment Revenue Elimination Completeness Proof`
                    : `Uneliminated Intersegment Revenue Break`,
                status: diff <= moneyTol ? "PASS" : "FAIL",
                severity: diff <= moneyTol ? "GREEN" : "RED",
                expectedValue: -sumSegInter,
                actualValue: sumElim,
                formattedExpected: fmtCurrency(-sumSegInter, ccy),
                formattedActual: fmtCurrency(sumElim, ccy),
                detail:
                  diff <= moneyTol
                    ? `Intersegment revenue eliminations (${fmtCurrency(sumElim, ccy)}) completely offset segment intersegment revenues (${fmtCurrency(sumSegInter, ccy)}) to $0.00.`
                    : `Segment intersegment revenues (${fmtCurrency(sumSegInter, ccy)}) + Eliminations (${fmtCurrency(sumElim, ccy)}) leave ${fmtCurrency(netInter, ccy)} uneliminated in consolidation!`,
                refs: [...segInterRefs, ...elimRefs],
              });
            }
          }
        }
      }

      // ── CHECK 2A: ASU 2023-07 Significant Segment Expenses Proof (RT35-04 sign-convention-aware!) ──
      const sigExpComponentRows = rowDataByMetric.get("SIGNIFICANT_EXP") ?? [];
      const sigExpSubtotalRows = rowDataByMetric.get("SIGNIFICANT_EXP_SUBTOTAL") ?? [];
      const sigExpRows = sigExpComponentRows.length > 0 ? sigExpComponentRows : sigExpSubtotalRows;
      const otherItemRows = rowDataByMetric.get("OTHER_SEG_ITEMS") ?? [];
      if (revRollRow && segProfitRow && sigExpRows.length > 0) {
        // Infer sign convention across Significant Segment Expenses on operating segments
        let negCount = 0;
        let posCount = 0;
        for (const er of sigExpRows) {
          for (const cs of [...reportableCols, ...allOtherCols]) {
            const ev = er.values.get(cs.col);
            if (!ev || Math.abs(ev.value) <= moneyTol) continue;
            if (ev.value < 0) negCount += 1;
            else posCount += 1;
          }
        }
        const usesSignedPlConvention = negCount >= posCount;

        for (const cs of [...reportableCols, ...allOtherCols]) {
          const allExpRows = [...sigExpRows, ...otherItemRows];
          if (
            revRollRow.errors.has(cs.col) ||
            segProfitRow.errors.has(cs.col) ||
            allExpRows.some((r) => r.errors.has(cs.col))
          ) {
            continue;
          }
          const rCell = revRollRow.values.get(cs.col);
          const pCell = segProfitRow.values.get(cs.col);
          if (!rCell || !pCell) continue;
          let expImpact = 0;
          const expRefs: SegmentCellRef[] = [];
          for (const er of allExpRows) {
            const ev = er.values.get(cs.col);
            if (!ev) continue;
            // RT35-04: In signed P&L convention, preserve raw sign (so +10 Other Segment Items = net gain/income!);
            // in positive-magnitude expense convention, subtract raw value (so -10 Other Segment Items = net credit reducing expenses -> +10!).
            expImpact += usesSignedPlConvention ? ev.value : -ev.value;
            expRefs.push(ev.ref);
          }
          if (expRefs.length > 0) {
            const expectedProfit = rCell.value + expImpact;
            const diff = Math.abs(pCell.value - expectedProfit);
            pushCheck({
              kind: "SEG_PROFIT_BRIDGE_PROOF",
              sheet: sheet.name,
              period: cs.label,
              title:
                diff <= moneyTol
                  ? `ASU 2023-07 Significant Segment Expenses to Profit Proof (${cs.label})`
                  : `ASU 2023-07 Significant Segment Expenses Break (${cs.label})`,
              status: diff <= moneyTol ? "PASS" : "FAIL",
              severity: diff <= moneyTol ? "GREEN" : "RED",
              expectedValue: expectedProfit,
              actualValue: pCell.value,
              formattedExpected: fmtCurrency(expectedProfit, ccy),
              formattedActual: fmtCurrency(pCell.value, ccy),
              detail:
                diff <= moneyTol
                  ? `${cs.label}: Segment Revenue (${fmtCurrency(rCell.value, ccy)}) + Net Segment Expenses/Items (${fmtCurrency(expImpact, ccy)}) ties to Segment Profit (${fmtCurrency(pCell.value, ccy)}).`
                  : `${cs.label}: Segment Revenue + Net Segment Expenses/Items = ${fmtCurrency(expectedProfit, ccy)}, diverging from reported Segment Profit (${fmtCurrency(pCell.value, ccy)}) by ${fmtCurrency(diff, ccy)}.`,
              refs: [rCell.ref, ...expRefs, pCell.ref],
            });
          }
        }
      }

      // ── CHECK 2B: Horizontal CODM Segment Profit Bridge (ASC 280-10-50-30(b)) ──
      if (segProfitRow && consolCol && !segProfitRow.errors.has(consolCol.col)) {
        const consProfitCell = segProfitRow.values.get(consolCol.col);
        const anyErr = nonConsolCols.some((c) => segProfitRow.errors.has(c.col));
        if (consProfitCell && !anyErr) {
          let sumProfitParts = 0;
          const pRefs: SegmentCellRef[] = [];
          for (const cs of nonConsolCols) {
            const v = segProfitRow.values.get(cs.col);
            if (v) {
              sumProfitParts += v.value;
              pRefs.push(v.ref);
            }
          }
          if (pRefs.length >= 2) {
            sheetConsolProfit = consProfitCell.value;
            const diff = Math.abs(consProfitCell.value - sumProfitParts);
            pushCheck({
              kind: "SEG_PROFIT_BRIDGE_PROOF",
              sheet: sheet.name,
              period: consolCol.label,
              title:
                diff <= moneyTol
                  ? `CODM Segment Profit to Consolidated Operating Income Proof (ASC 280-10-50-30)`
                  : `CODM Segment Profit Bridge Break (ASC 280-10-50-30)`,
              status: diff <= moneyTol ? "PASS" : "FAIL",
              severity: diff <= moneyTol ? "GREEN" : "RED",
              expectedValue: sumProfitParts,
              actualValue: consProfitCell.value,
              formattedExpected: fmtCurrency(sumProfitParts, ccy),
              formattedActual: fmtCurrency(consProfitCell.value, ccy),
              detail:
                diff <= moneyTol
                  ? `Sum of segment profits, corporate/unallocated & eliminations (${fmtCurrency(sumProfitParts, ccy)}) ties to Consolidated Operating Income (${fmtCurrency(consProfitCell.value, ccy)}).`
                  : `Sum of segment profits & corporate items (${fmtCurrency(sumProfitParts, ccy)}) diverges from Consolidated Operating Income (${fmtCurrency(consProfitCell.value, ccy)}) by ${fmtCurrency(diff, ccy)}.`,
              refs: [...pRefs, consProfitCell.ref],
            });
          }
        }
      }

      // ── CHECK 2C: Vertical Consolidated Operating Income -> Pretax Income Bridge (RT35-08 hardened!) ──
      const reconRows = rowDataByMetric.get("INTEREST_OTHER_RECON") ?? [];
      if (segProfitRow && pretaxRow && consolCol && reconRows.length > 0) {
        const hasErr =
          segProfitRow.errors.has(consolCol.col) ||
          pretaxRow.errors.has(consolCol.col) ||
          reconRows.some((r) => r.errors.has(consolCol.col));
        if (!hasErr) {
          const opIncCell = segProfitRow.values.get(consolCol.col);
          const ebtCell = pretaxRow.values.get(consolCol.col);
          if (opIncCell && ebtCell) {
            let reconSum = 0;
            const rRefs: SegmentCellRef[] = [opIncCell.ref];
            for (const rr of reconRows) {
              const rv = rr.values.get(consolCol.col);
              if (!rv) continue;
              const isExpenseOnlyLabel =
                /\b(?:expense|overhead|loss|cost)s?\b/i.test(rr.label) && !/\b(?:income|gain|benefit)\b/i.test(rr.label);
              const signedVal = (rr.isExplicitDeduction || isExpenseOnlyLabel) && rv.value > 0 ? -rv.value : rv.value;
              reconSum += signedVal;
              rRefs.push(rv.ref);
            }
            if (rRefs.length > 1) {
              const expPretax = opIncCell.value + reconSum;
              const diff = Math.abs(ebtCell.value - expPretax);
              pushCheck({
                kind: "SEG_PROFIT_BRIDGE_PROOF",
                sheet: sheet.name,
                period: consolCol.label,
                title:
                  diff <= moneyTol
                    ? `Consolidated Operating Income to Pretax Income Reconciliation (ASC 280-10-50-30)`
                    : `Consolidated Pretax Income Reconciliation Break (ASC 280-10-50-30)`,
                status: diff <= moneyTol ? "PASS" : "FAIL",
                severity: diff <= moneyTol ? "GREEN" : "RED",
                expectedValue: expPretax,
                actualValue: ebtCell.value,
                formattedExpected: fmtCurrency(expPretax, ccy),
                formattedActual: fmtCurrency(ebtCell.value, ccy),
                detail:
                  diff <= moneyTol
                    ? `Consolidated Operating Income (${fmtCurrency(opIncCell.value, ccy)}) + Reconciling Items (${fmtCurrency(reconSum, ccy)}) ties to Consolidated Pretax Income (${fmtCurrency(ebtCell.value, ccy)}).`
                    : `Expected Consolidated Pretax Income ${fmtCurrency(expPretax, ccy)}, but schedule reports ${fmtCurrency(ebtCell.value, ccy)} (variance ${fmtCurrency(diff, ccy)}).`,
                refs: [...rRefs, ebtCell.ref],
              });
            }
          }
        }
      }

      // ── CHECK 3: Segment Assets, CapEx & D&A Horizontal Roll-Up Proofs ──
      const checkHorizontalMetric = (
        row: ReturnType<typeof firstRowOf>,
        metricLabel: string,
        onConsol?: (v: number) => void,
      ) => {
        if (!row || !consolCol || row.errors.has(consolCol.col)) return;
        const consCell = row.values.get(consolCol.col);
        if (!consCell || nonConsolCols.some((c) => row.errors.has(c.col))) return;
        let sum = 0;
        const refs: SegmentCellRef[] = [];
        for (const cs of nonConsolCols) {
          const v = row.values.get(cs.col);
          if (v) {
            sum += v.value;
            refs.push(v.ref);
          }
        }
        if (refs.length < 2) return;
        if (onConsol) onConsol(consCell.value);
        const diff = Math.abs(consCell.value - sum);
        pushCheck({
          kind: "SEG_ASSETS_CAPEX_DA_PROOF",
          sheet: sheet.name,
          period: consolCol.label,
          title:
            diff <= moneyTol
              ? `Segment ${metricLabel} to Consolidated Roll-Up Proof`
              : `Segment ${metricLabel} Roll-Up Break`,
          status: diff <= moneyTol ? "PASS" : "FAIL",
          severity: diff <= moneyTol ? "GREEN" : "RED",
          expectedValue: sum,
          actualValue: consCell.value,
          formattedExpected: fmtCurrency(sum, ccy),
          formattedActual: fmtCurrency(consCell.value, ccy),
          detail:
            diff <= moneyTol
              ? `Sum of segment & corporate ${metricLabel} (${fmtCurrency(sum, ccy)}) ties to Consolidated ${metricLabel} (${fmtCurrency(consCell.value, ccy)}).`
              : `Sum of segment & corporate ${metricLabel} (${fmtCurrency(sum, ccy)}) diverges from Consolidated ${metricLabel} (${fmtCurrency(consCell.value, ccy)}) by ${fmtCurrency(diff, ccy)}.`,
          refs: [...refs, consCell.ref],
        });
      };

      checkHorizontalMetric(assetsRow, "Assets", (v) => {
        sheetConsolAssets = v;
      });
      checkHorizontalMetric(capexRow, "Capital Expenditures");
      checkHorizontalMetric(daRow, "Depreciation & Amortization");

      // ── CHECK 4: ASC 280-10-50-14 / IFRS 8.15 75% External Revenue Practical Limit Test (RT35-01 hardened!) ──
      const consRevCell = (extRevRow ?? totRevRow)?.values.get(consolCol?.col ?? -1);
      const consRevHasErr = consolCol ? Boolean((extRevRow ?? totRevRow)?.errors.has(consolCol.col)) : true;
      if (consolCol && reportableCols.length > 0 && consRevCell && consRevCell.value > moneyTol && !consRevHasErr) {
        const hasNonZeroElim = elimCols.some((ec) => {
          const ev = totRevRow?.values.get(ec.col) ?? interRevRow?.values.get(ec.col);
          return ev && Math.abs(ev.value) > moneyTol;
        });

        let canComputeExactExternal = false;
        let sumReportableExt = 0;
        const repRefs: SegmentCellRef[] = [];

        if (extRevRow && !reportableCols.some((c) => extRevRow.errors.has(c.col))) {
          for (const rc of reportableCols) {
            const v = extRevRow.values.get(rc.col);
            if (v) {
              sumReportableExt += v.value;
              repRefs.push(v.ref);
            }
          }
          canComputeExactExternal = repRefs.length > 0;
        } else if (totRevRow && interRevRow && !reportableCols.some((c) => totRevRow.errors.has(c.col) || interRevRow.errors.has(c.col))) {
          // RT35-01: Derive exact external revenue as `Total Segment Revenue - Intersegment Revenue`!
          for (const rc of reportableCols) {
            const tv = totRevRow.values.get(rc.col);
            const iv = interRevRow.values.get(rc.col);
            if (tv) {
              sumReportableExt += tv.value - (iv?.value ?? 0);
              repRefs.push(tv.ref);
              if (iv) repRefs.push(iv.ref);
            }
          }
          canComputeExactExternal = repRefs.length > 0;
        } else if (totRevRow && !hasNonZeroElim && !reportableCols.some((c) => totRevRow.errors.has(c.col))) {
          for (const rc of reportableCols) {
            const tv = totRevRow.values.get(rc.col);
            if (tv) {
              sumReportableExt += tv.value;
              repRefs.push(tv.ref);
            }
          }
          canComputeExactExternal = repRefs.length > 0 && sumReportableExt <= consRevCell.value + moneyTol;
        }

        if (!canComputeExactExternal && totRevRow && hasNonZeroElim) {
          // RT35-01: Intersegment eliminations exist without External/Intersegment separation -> emit WARNING (NEVER false PASS!)
          const grossRepSum = reportableCols.reduce((acc, rc) => acc + (totRevRow.values.get(rc.col)?.value ?? 0), 0);
          pushCheck({
            kind: "SEG_75PCT_THRESHOLD_PROOF",
            sheet: sheet.name,
            period: consolCol.label,
            title: `ASC 280 75% External Revenue Test Unverifiable (Intersegment Not Separated)`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.75,
            actualValue: grossRepSum / consRevCell.value,
            formattedExpected: "External Revenue per segment >= 75.00%",
            formattedActual: `Gross ${fmtPct(grossRepSum / consRevCell.value)} (includes intersegment)`,
            detail: `Intersegment eliminations exist without a separate External Revenue or Intersegment Revenue row; gross segment total (${fmtCurrency(grossRepSum, ccy)}) overstates external revenue coverage and cannot certify the ASC 280-10-50-14 75% threshold.`,
            refs: [...reportableCols.flatMap((rc) => (totRevRow.values.get(rc.col) ? [totRevRow.values.get(rc.col)!.ref] : [])), consRevCell.ref],
          });
        } else if (canComputeExactExternal) {
          const coverage = sumReportableExt / consRevCell.value;
          sheetCoveragePct = coverage;
          if (coverage < 0.75 - 1e-6) {
            pushCheck({
              kind: "SEG_75PCT_THRESHOLD_PROOF",
              sheet: sheet.name,
              period: consolCol.label,
              title: `ASC 280-10-50-14 / IFRS 8.15 75% External Revenue Threshold Failure`,
              status: "FAIL",
              severity: "RED",
              expectedValue: 0.75,
              actualValue: coverage,
              formattedExpected: ">= 75.00%",
              formattedActual: fmtPct(coverage),
              detail: `Reportable segments cover only ${fmtPct(coverage)} (${fmtCurrency(sumReportableExt, ccy)} / ${fmtCurrency(consRevCell.value, ccy)}) of consolidated external revenue, breaching the mandatory 75% practical limit; additional operating segments must be separately reported.`,
              refs: [...repRefs, consRevCell.ref],
            });
          } else if (coverage < 0.8) {
            pushCheck({
              kind: "SEG_75PCT_THRESHOLD_PROOF",
              sheet: sheet.name,
              period: consolCol.label,
              title: `ASC 280 75% Revenue Threshold Narrow Cushion Watch`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: 0.8,
              actualValue: coverage,
              formattedExpected: ">= 75.00% (80%+ comfortable)",
              formattedActual: fmtPct(coverage),
              detail: `Reportable segments cover ${fmtPct(coverage)} of consolidated external revenue — compliant (>=75%) but within 500 bps of triggering mandatory additional segment disclosure.`,
              refs: [...repRefs, consRevCell.ref],
            });
          } else {
            pushCheck({
              kind: "SEG_75PCT_THRESHOLD_PROOF",
              sheet: sheet.name,
              period: consolCol.label,
              title: `ASC 280-10-50-14 / IFRS 8.15 75% External Revenue Practical Limit`,
              status: "PASS",
              severity: "GREEN",
              expectedValue: 0.75,
              actualValue: coverage,
              formattedExpected: ">= 75.00%",
              formattedActual: fmtPct(coverage),
              detail: `Reportable segments cover ${fmtPct(coverage)} (${fmtCurrency(sumReportableExt, ccy)} / ${fmtCurrency(consRevCell.value, ccy)}) of consolidated external revenue (>= 75% requirement satisfied).`,
              refs: [...repRefs, consRevCell.ref],
            });
          }
        }
      }

      // ── CHECK 5A: ASC 280-10-50-12 10% Quantitative Threshold Watch on "All Other" ──
      if (allOtherCols.length > 0 && reportableCols.length > 0) {
        const opCols = [...reportableCols, ...allOtherCols];
        if (revRollRow && !opCols.some((c) => revRollRow.errors.has(c.col))) {
          let totalOpRev = 0;
          let allOtherRev = 0;
          const refs: SegmentCellRef[] = [];
          for (const oc of opCols) {
            const v = revRollRow.values.get(oc.col);
            if (!v) continue;
            totalOpRev += Math.abs(v.value);
            if (oc.role === "ALL_OTHER") {
              allOtherRev += Math.abs(v.value);
              refs.push(v.ref);
            }
          }
          if (totalOpRev > moneyTol && allOtherRev > 0 && allOtherRev / totalOpRev >= 0.1 - 1e-6) {
            const share = allOtherRev / totalOpRev;
            pushCheck({
              kind: "SEG_10PCT_QUANTITATIVE_TEST",
              sheet: sheet.name,
              period: "All Other",
              title: `ASC 280 10% Revenue Threshold Watch: "All Other" Exceeds 10%`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: 0.1,
              actualValue: share,
              formattedExpected: "< 10.00% of combined segment revenue",
              formattedActual: fmtPct(share),
              detail: `"All Other" accounts for ${fmtPct(share)} (${fmtCurrency(allOtherRev, ccy)} / ${fmtCurrency(totalOpRev, ccy)}) of combined segment revenue — verify no single non-reportable operating segment meets the ASC 280-10-50-12(a) 10% quantitative threshold.`,
              refs,
            });
          }
        }
        if (segProfitRow && !opCols.some((c) => segProfitRow.errors.has(c.col))) {
          let sumPos = 0;
          let sumNegAbs = 0;
          let allOtherAbs = 0;
          const refs: SegmentCellRef[] = [];
          for (const oc of opCols) {
            const v = segProfitRow.values.get(oc.col);
            if (!v) continue;
            if (v.value >= 0) sumPos += v.value;
            else sumNegAbs += Math.abs(v.value);
            if (oc.role === "ALL_OTHER") {
              allOtherAbs += Math.abs(v.value);
              refs.push(v.ref);
            }
          }
          const denom = Math.max(sumPos, sumNegAbs);
          if (denom > moneyTol && allOtherAbs > 0 && allOtherAbs / denom >= 0.1 - 1e-6) {
            const share = allOtherAbs / denom;
            pushCheck({
              kind: "SEG_10PCT_QUANTITATIVE_TEST",
              sheet: sheet.name,
              period: "All Other",
              title: `ASC 280 10% Profit/Loss Threshold Watch: "All Other" Exceeds 10%`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: 0.1,
              actualValue: share,
              formattedExpected: "< 10.00% of greater(|profit|, |loss|)",
              formattedActual: fmtPct(share),
              detail: `"All Other" absolute profit/loss (${fmtCurrency(allOtherAbs, ccy)}) is ${fmtPct(share)} of the ASC 280-10-50-12(b) greater-of-profit-or-loss benchmark (${fmtCurrency(denom, ccy)}).`,
              refs,
            });
          }
        }
        if (assetsRow && !opCols.some((c) => assetsRow.errors.has(c.col))) {
          let totalOpAssets = 0;
          let allOtherAssets = 0;
          const refs: SegmentCellRef[] = [];
          for (const oc of opCols) {
            const v = assetsRow.values.get(oc.col);
            if (!v) continue;
            totalOpAssets += Math.abs(v.value);
            if (oc.role === "ALL_OTHER") {
              allOtherAssets += Math.abs(v.value);
              refs.push(v.ref);
            }
          }
          if (totalOpAssets > moneyTol && allOtherAssets > 0 && allOtherAssets / totalOpAssets >= 0.1 - 1e-6) {
            const share = allOtherAssets / totalOpAssets;
            pushCheck({
              kind: "SEG_10PCT_QUANTITATIVE_TEST",
              sheet: sheet.name,
              period: "All Other",
              title: `ASC 280 10% Assets Threshold Watch: "All Other" Exceeds 10%`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: 0.1,
              actualValue: share,
              formattedExpected: "< 10.00% of combined segment assets",
              formattedActual: fmtPct(share),
              detail: `"All Other" assets (${fmtCurrency(allOtherAssets, ccy)}) equal ${fmtPct(share)} of combined operating segment assets (${fmtCurrency(totalOpAssets, ccy)}).`,
              refs,
            });
          }
        }
      }

      // ── CHECK 5B: Major Customer Concentration >= 10% (RT35-10 & RT35-14: ALL rows, sheet-local rev, no error fallback!) ──
      for (const majPctRow of rowDataByMetric.get("MAJOR_CUSTOMER_PCT") ?? []) {
        if (consolCol && majPctRow.errors.has(consolCol.col)) continue;
        const cell = consolCol ? majPctRow.values.get(consolCol.col) ?? [...majPctRow.values.values()][0] : [...majPctRow.values.values()][0];
        if (!cell) continue;
        // RT35-14: Unformatted value > 1 represents whole percentage points (e.g., 1.2 -> 1.2%, 18 -> 18%)!
        const pct = cell.isPctFmt ? cell.raw : Math.abs(cell.raw) > 1 ? cell.raw / 100 : cell.raw;
        if (pct >= 0.1 - 1e-6) {
          pushCheck({
            kind: "SEG_10PCT_QUANTITATIVE_TEST",
            sheet: sheet.name,
            period: majPctRow.label,
            title: `ASC 280-10-50-42 Major Customer Concentration (>=10%) Disclosure Required`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.1,
            actualValue: pct,
            formattedExpected: "< 10.00% single-customer threshold",
            formattedActual: fmtPct(pct),
            detail: `${majPctRow.label} represents ${fmtPct(pct)} of revenue (>=10% ASC 280-10-50-42 threshold); disclose total revenue from this customer and the segment(s) reporting it.`,
            refs: [cell.ref],
          });
        }
      }
      if (sheetConsolRev && sheetConsolRev > moneyTol) {
        for (const majRevRow of rowDataByMetric.get("MAJOR_CUSTOMER_REV") ?? []) {
          if (consolCol && majRevRow.errors.has(consolCol.col)) continue;
          const cell = consolCol ? majRevRow.values.get(consolCol.col) ?? [...majRevRow.values.values()][0] : [...majRevRow.values.values()][0];
          if (!cell) continue;
          const pct = cell.value / sheetConsolRev;
          if (pct >= 0.1 - 1e-6) {
            pushCheck({
              kind: "SEG_10PCT_QUANTITATIVE_TEST",
              sheet: sheet.name,
              period: majRevRow.label,
              title: `ASC 280-10-50-42 Major Customer Concentration (>=10%) Disclosure Required`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: 0.1,
              actualValue: pct,
              formattedExpected: "< 10.00% single-customer threshold",
              formattedActual: fmtPct(pct),
              detail: `${majRevRow.label} (${fmtCurrency(cell.value, ccy)}) equals ${fmtPct(pct)} of Consolidated Revenue (${fmtCurrency(sheetConsolRev, ccy)}), requiring ASC 280-10-50-42 disclosure.`,
              refs: [cell.ref],
            });
          }
        }
      }

      // ── CHECK 6: Embedded Geographic Disaggregation across ALL populated columns (RT35-09 & RT35-10!) ──
      for (const gType of ["GEO_REV", "GEO_LLA"] as const) {
        const rows = geoRowsByType[gType];
        if (rows.length < 2) continue;

        // Collect all columns that appear in this embedded geographic table
        const geoCols = new Set<number>();
        for (const r of rows) {
          for (const c of r.values.keys()) geoCols.add(c);
          for (const c of r.errors.keys()) geoCols.add(c);
        }

        // Select the LAST grand-total row (ignoring regional subtotals like "Total International")
        let totalRow: (typeof rows)[number] | undefined;
        for (let i = rows.length - 1; i >= 0; i--) {
          if (rows[i]!.isGrandTotal) {
            totalRow = rows[i]!;
            break;
          }
        }
        const regionRows = rows.filter((r) => r !== totalRow && !r.isSubtotal && !r.isGrandTotal);

        for (const gc of [...geoCols].sort((a, b) => a - b)) {
          if (rows.some((r) => r.errors.has(gc))) continue;
          const colLabel = geoColLabels.get(gc) ?? "Geographic";
          const populatedRegions = regionRows.filter((r) => r.values.has(gc));
          for (const rr of populatedRegions) {
            geoNames.add(rr.label);
            const v = rr.values.get(gc)!;
            segments.push({
              sheet: sheet.name,
              currency: ccy,
              name: rr.label,
              role: "GEOGRAPHIC",
              period: colLabel,
              externalRevenue: gType === "GEO_REV" ? v.value : undefined,
              longLivedAssets: gType === "GEO_LLA" ? v.value : undefined,
              refs: [v.ref],
            });
          }
          const totCell = totalRow?.values.get(gc);
          const targetTotal = totCell?.value ?? (gType === "GEO_REV" && geoCols.size === 1 ? sheetConsolRev : undefined);
          if (targetTotal !== undefined && populatedRegions.length >= 2) {
            const sumGeo = populatedRegions.reduce((acc, r) => acc + r.values.get(gc)!.value, 0);
            const diff = Math.abs(targetTotal - sumGeo);
            const refs = [...populatedRegions.map((r) => r.values.get(gc)!.ref), ...(totCell ? [totCell.ref] : [])];
            const lbl = gType === "GEO_REV" ? "Geographic Revenue" : "Geographic Long-Lived Assets";
            pushCheck({
              kind: "SEG_GEOGRAPHIC_DISAGGREGATION_PROOF",
              sheet: sheet.name,
              period: colLabel,
              title:
                diff <= moneyTol
                  ? `ASC 280-10-50-41 ${lbl} Disaggregation Proof (${colLabel})`
                  : `ASC 280-10-50-41 ${lbl} Disaggregation Break (${colLabel})`,
              status: diff <= moneyTol ? "PASS" : "FAIL",
              severity: diff <= moneyTol ? "GREEN" : "RED",
              expectedValue: sumGeo,
              actualValue: targetTotal,
              formattedExpected: fmtCurrency(sumGeo, ccy),
              formattedActual: fmtCurrency(targetTotal, ccy),
              detail:
                diff <= moneyTol
                  ? `Sum of ${populatedRegions.length} geographic regions (${fmtCurrency(sumGeo, ccy)}) ties to Consolidated ${lbl} (${fmtCurrency(targetTotal, ccy)}).`
                  : `Sum of ${populatedRegions.length} geographic regions (${fmtCurrency(sumGeo, ccy)}) diverges from Consolidated ${lbl} (${fmtCurrency(targetTotal, ccy)}) by ${fmtCurrency(diff, ccy)}.`,
              refs,
            });
          }
        }
      }
    } else {
      // ── LAYOUT B: Multi-Period Stacked Segment & Geographic Disaggregation Tables ──
      // RT35-07: Exclude period-comparison columns (`YoY %`, `Change`) from stacked roll-ups!
      const dataHeaders = headers.filter((h) => !isPeriodComparisonHeader(h.label));
      let currentSection: StackedSection = detectStackedSection(bannerText) ?? "NONE";
      const sectionRows = new Map<
        StackedSection,
        Array<{
          label: string;
          role: ColumnRole;
          values: Map<number, { value: number; ref: SegmentCellRef }>;
          errors: Map<number, { errCode: string; ref: SegmentCellRef }>;
        }>
      >();

      for (let r = headerRow + 1; r <= Math.min(maxRow, 300); r++) {
        const c1 = grid.get(`${r}:1`);
        const label = c1 ? getStringFromCell(c1) : "";
        if (!label) continue;

        const hasData = dataHeaders.some((h) => {
          const cell = grid.get(`${r}:${h.col}`);
          return cell && (getNumericFromCell(cell) !== null || getCellErrorString(cell) !== null);
        });
        const secHint = detectStackedSection(label);
        if (secHint && !hasData) {
          currentSection = secHint;
          continue;
        }
        if (currentSection === "NONE") continue;
        if (!hasData) {
          // RT35-15: Preserve currentSection on unit-subtitle rows like `($ in millions)`!
          if (!isUnitSubtitleOrColumnHint(label) && label.length <= 60) {
            currentSection = "NONE";
          }
          continue;
        }

        const rowSc = detectUnitScaleFromText(label);
        const effSc = rowSc !== 1 ? rowSc : sheetScale;
        const vals = new Map<number, { value: number; ref: SegmentCellRef }>();
        const errs = new Map<number, { errCode: string; ref: SegmentCellRef }>();

        for (const h of dataHeaders) {
          const cell = grid.get(`${r}:${h.col}`);
          if (!cell) continue;
          const errCode = getCellErrorString(cell);
          if (errCode) {
            errs.set(h.col, { errCode, ref: { sheet: sheet.name, address: cell.address, label } });
            pushCheck({
              kind: "SEG_EVAL_ERROR",
              sheet: sheet.name,
              period: h.label,
              title: `Formula Error on ${label} (${h.label})`,
              status: "FAIL",
              severity: "RED",
              formattedExpected: "Finite numeric value",
              formattedActual: errCode,
              detail: `Cell ${sheet.name}!${cell.address} ("${label}" / ${h.label}) evaluated to ${errCode}.`,
              refs: [{ sheet: sheet.name, address: cell.address, label }],
            });
            continue;
          }
          const num = getNumericFromCell(cell);
          if (num === null) continue;
          vals.set(h.col, {
            value: num * effSc,
            ref: { sheet: sheet.name, address: cell.address, label },
          });
        }

        if (vals.size > 0 || errs.size > 0) {
          let list = sectionRows.get(currentSection);
          if (!list) {
            list = [];
            sectionRows.set(currentSection, list);
          }
          const role = classifySegmentColumnRole(label, true);
          list.push({ label, role, values: vals, errors: errs });
        }
      }

      for (const [sec, rows] of sectionRows.entries()) {
        // Select LAST consolidated total row and exclude SUBTOTAL rows from component sum!
        let totalRow: (typeof rows)[number] | undefined;
        for (let i = rows.length - 1; i >= 0; i--) {
          if (rows[i]!.role === "CONSOLIDATED") {
            totalRow = rows[i]!;
            break;
          }
        }
        const componentRows = rows.filter((r) => r !== totalRow && r.role !== "CONSOLIDATED" && r.role !== "SUBTOTAL");
        if (!totalRow || componentRows.length < 2) continue;

        const reportableRows = componentRows.filter((r) => r.role === "REPORTABLE");
        const allOtherRows = componentRows.filter((r) => r.role === "ALL_OTHER");
        const elimRows = componentRows.filter((r) => r.role === "ELIMINATION");

        for (const cr of componentRows) {
          if (sec === "GEO_REV" || sec === "GEO_LLA") geoNames.add(cr.label);
          else if (cr.role === "REPORTABLE") reportableNames.add(cr.label);
        }

        for (const h of dataHeaders) {
          if (totalRow.errors.has(h.col) || componentRows.some((cr) => cr.errors.has(h.col))) continue;
          const totCell = totalRow.values.get(h.col);
          if (!totCell) continue;
          let sum = 0;
          const refs: SegmentCellRef[] = [];
          for (const cr of componentRows) {
            const v = cr.values.get(h.col);
            if (v) {
              sum += v.value;
              refs.push(v.ref);
              segments.push({
                sheet: sheet.name,
                currency: ccy,
                name: cr.label,
                role: sec === "GEO_REV" || sec === "GEO_LLA" ? "GEOGRAPHIC" : (cr.role as SegmentSnapshot["role"]),
                period: h.label,
                totalRevenue: sec === "SEG_REV" ? v.value : undefined,
                externalRevenue: sec === "GEO_REV" ? v.value : undefined,
                segmentProfit: sec === "SEG_PROFIT" ? v.value : undefined,
                segmentAssets: sec === "SEG_ASSETS" ? v.value : undefined,
                longLivedAssets: sec === "GEO_LLA" ? v.value : undefined,
                refs: [v.ref],
              });
            }
          }
          if (refs.length < 2) continue;
          const diff = Math.abs(totCell.value - sum);

          if (sec === "SEG_REV") {
            sheetConsolRev = totCell.value;
            pushCheck({
              kind: "SEG_REVENUE_ROLLUP_PROOF",
              sheet: sheet.name,
              period: h.label,
              title: diff <= moneyTol ? `Segment Revenue Roll-Up Proof (${h.label})` : `Segment Revenue Roll-Up Break (${h.label})`,
              status: diff <= moneyTol ? "PASS" : "FAIL",
              severity: diff <= moneyTol ? "GREEN" : "RED",
              expectedValue: sum,
              actualValue: totCell.value,
              formattedExpected: fmtCurrency(sum, ccy),
              formattedActual: fmtCurrency(totCell.value, ccy),
              detail:
                diff <= moneyTol
                  ? `${h.label}: Sum of segment revenues & eliminations (${fmtCurrency(sum, ccy)}) ties to Consolidated Revenue (${fmtCurrency(totCell.value, ccy)}).`
                  : `${h.label}: Segment revenues sum to ${fmtCurrency(sum, ccy)}, diverging from Consolidated Revenue (${fmtCurrency(totCell.value, ccy)}) by ${fmtCurrency(diff, ccy)}.`,
              refs: [...refs, totCell.ref],
            });

            // RT35-01: 75% practical limit test in Layout B — guard when non-zero eliminations mean segment revenues include intersegment sales!
            if (reportableRows.length > 0 && totCell.value > moneyTol) {
              const repSum = reportableRows.reduce((acc, rr) => acc + (rr.values.get(h.col)?.value ?? 0), 0);
              const elimSum = elimRows.reduce((acc, er) => acc + Math.abs(er.values.get(h.col)?.value ?? 0), 0);
              const cov = repSum / totCell.value;
              const repRefs = reportableRows.flatMap((rr) => (rr.values.get(h.col) ? [rr.values.get(h.col)!.ref] : []));
              if (elimSum > moneyTol || cov > 1.0 + 1e-6) {
                pushCheck({
                  kind: "SEG_75PCT_THRESHOLD_PROOF",
                  sheet: sheet.name,
                  period: h.label,
                  title: `ASC 280 75% External Revenue Test Unverifiable (${h.label} — Includes Intersegment)`,
                  status: "WARNING",
                  severity: "AMBER",
                  expectedValue: 0.75,
                  actualValue: cov,
                  formattedExpected: "External Revenue per segment >= 75.00%",
                  formattedActual: `Gross ${fmtPct(cov)} (intersegment elim ${fmtCurrency(elimSum, ccy)})`,
                  detail: `${h.label}: Stacked segment revenues include intersegment sales (eliminations ${fmtCurrency(elimSum, ccy)}); separate external revenue by segment to verify the ASC 280-10-50-14 75% external threshold.`,
                  refs: [...repRefs, totCell.ref],
                });
              } else {
                sheetCoveragePct = cov;
                if (cov < 0.75 - 1e-6) {
                  pushCheck({
                    kind: "SEG_75PCT_THRESHOLD_PROOF",
                    sheet: sheet.name,
                    period: h.label,
                    title: `ASC 280-10-50-14 75% External Revenue Threshold Failure (${h.label})`,
                    status: "FAIL",
                    severity: "RED",
                    expectedValue: 0.75,
                    actualValue: cov,
                    formattedExpected: ">= 75.00%",
                    formattedActual: fmtPct(cov),
                    detail: `${h.label}: Reportable segments cover only ${fmtPct(cov)} of consolidated revenue (< 75% mandatory threshold).`,
                    refs: [...repRefs, totCell.ref],
                  });
                } else if (cov < 0.8) {
                  pushCheck({
                    kind: "SEG_75PCT_THRESHOLD_PROOF",
                    sheet: sheet.name,
                    period: h.label,
                    title: `ASC 280 75% Revenue Threshold Narrow Cushion Watch (${h.label})`,
                    status: "WARNING",
                    severity: "AMBER",
                    expectedValue: 0.8,
                    actualValue: cov,
                    formattedExpected: ">= 75.00%",
                    formattedActual: fmtPct(cov),
                    detail: `${h.label}: Reportable segments cover ${fmtPct(cov)} of consolidated revenue (within 500 bps of 75% limit).`,
                    refs: [...repRefs, totCell.ref],
                  });
                } else {
                  pushCheck({
                    kind: "SEG_75PCT_THRESHOLD_PROOF",
                    sheet: sheet.name,
                    period: h.label,
                    title: `ASC 280-10-50-14 75% External Revenue Practical Limit (${h.label})`,
                    status: "PASS",
                    severity: "GREEN",
                    expectedValue: 0.75,
                    actualValue: cov,
                    formattedExpected: ">= 75.00%",
                    formattedActual: fmtPct(cov),
                    detail: `${h.label}: Reportable segments cover ${fmtPct(cov)} of consolidated revenue (>= 75%).`,
                    refs: [...repRefs, totCell.ref],
                  });
                }
              }
            }

            if (allOtherRows.length > 0 && totCell.value > moneyTol) {
              const opRev = [...reportableRows, ...allOtherRows].reduce((acc, rr) => acc + Math.abs(rr.values.get(h.col)?.value ?? 0), 0);
              const aoRev = allOtherRows.reduce((acc, rr) => acc + Math.abs(rr.values.get(h.col)?.value ?? 0), 0);
              if (opRev > moneyTol && aoRev / opRev >= 0.1 - 1e-6) {
                const aoRefs = allOtherRows.flatMap((rr) => (rr.values.get(h.col) ? [rr.values.get(h.col)!.ref] : []));
                pushCheck({
                  kind: "SEG_10PCT_QUANTITATIVE_TEST",
                  sheet: sheet.name,
                  period: h.label,
                  title: `ASC 280 10% Revenue Threshold Watch: "All Other" (${h.label})`,
                  status: "WARNING",
                  severity: "AMBER",
                  expectedValue: 0.1,
                  actualValue: aoRev / opRev,
                  formattedExpected: "< 10.00%",
                  formattedActual: fmtPct(aoRev / opRev),
                  detail: `${h.label}: "All Other" represents ${fmtPct(aoRev / opRev)} of combined segment revenue (>=10% threshold).`,
                  refs: aoRefs,
                });
              }
            }
          } else if (sec === "SEG_PROFIT") {
            sheetConsolProfit = totCell.value;
            pushCheck({
              kind: "SEG_PROFIT_BRIDGE_PROOF",
              sheet: sheet.name,
              period: h.label,
              title: diff <= moneyTol ? `CODM Segment Profit Bridge Proof (${h.label})` : `CODM Segment Profit Bridge Break (${h.label})`,
              status: diff <= moneyTol ? "PASS" : "FAIL",
              severity: diff <= moneyTol ? "GREEN" : "RED",
              expectedValue: sum,
              actualValue: totCell.value,
              formattedExpected: fmtCurrency(sum, ccy),
              formattedActual: fmtCurrency(totCell.value, ccy),
              detail:
                diff <= moneyTol
                  ? `${h.label}: Segment profits & reconciling items (${fmtCurrency(sum, ccy)}) tie to Consolidated Income (${fmtCurrency(totCell.value, ccy)}).`
                  : `${h.label}: Segment profits & reconciling items sum to ${fmtCurrency(sum, ccy)}, diverging from Consolidated Income (${fmtCurrency(totCell.value, ccy)}) by ${fmtCurrency(diff, ccy)}.`,
              refs: [...refs, totCell.ref],
            });

            // RT35-14: ASC 280-10-50-12(b) 10% Profit/Loss Threshold Watch in Layout B!
            if (allOtherRows.length > 0 && reportableRows.length > 0) {
              let sumPos = 0;
              let sumNegAbs = 0;
              let aoAbs = 0;
              const aoRefs: SegmentCellRef[] = [];
              for (const rr of [...reportableRows, ...allOtherRows]) {
                const v = rr.values.get(h.col);
                if (!v) continue;
                if (v.value >= 0) sumPos += v.value;
                else sumNegAbs += Math.abs(v.value);
                if (rr.role === "ALL_OTHER") {
                  aoAbs += Math.abs(v.value);
                  aoRefs.push(v.ref);
                }
              }
              const denom = Math.max(sumPos, sumNegAbs);
              if (denom > moneyTol && aoAbs > 0 && aoAbs / denom >= 0.1 - 1e-6) {
                pushCheck({
                  kind: "SEG_10PCT_QUANTITATIVE_TEST",
                  sheet: sheet.name,
                  period: h.label,
                  title: `ASC 280 10% Profit/Loss Threshold Watch: "All Other" (${h.label})`,
                  status: "WARNING",
                  severity: "AMBER",
                  expectedValue: 0.1,
                  actualValue: aoAbs / denom,
                  formattedExpected: "< 10.00% of greater(|profit|, |loss|)",
                  formattedActual: fmtPct(aoAbs / denom),
                  detail: `${h.label}: "All Other" profit/loss (${fmtCurrency(aoAbs, ccy)}) is ${fmtPct(aoAbs / denom)} of the ASC 280-10-50-12(b) benchmark (${fmtCurrency(denom, ccy)}).`,
                  refs: aoRefs,
                });
              }
            }
          } else if (sec === "SEG_ASSETS") {
            sheetConsolAssets = totCell.value;
            pushCheck({
              kind: "SEG_ASSETS_CAPEX_DA_PROOF",
              sheet: sheet.name,
              period: h.label,
              title: diff <= moneyTol ? `Segment Assets Roll-Up Proof (${h.label})` : `Segment Assets Roll-Up Break (${h.label})`,
              status: diff <= moneyTol ? "PASS" : "FAIL",
              severity: diff <= moneyTol ? "GREEN" : "RED",
              expectedValue: sum,
              actualValue: totCell.value,
              formattedExpected: fmtCurrency(sum, ccy),
              formattedActual: fmtCurrency(totCell.value, ccy),
              detail:
                diff <= moneyTol
                  ? `${h.label}: Segment & corporate assets (${fmtCurrency(sum, ccy)}) tie to Consolidated Assets (${fmtCurrency(totCell.value, ccy)}).`
                  : `${h.label}: Segment & corporate assets sum to ${fmtCurrency(sum, ccy)}, diverging from Consolidated Assets (${fmtCurrency(totCell.value, ccy)}) by ${fmtCurrency(diff, ccy)}.`,
              refs: [...refs, totCell.ref],
            });

            // RT35-14: ASC 280-10-50-12(c) 10% Assets Threshold Watch in Layout B!
            if (allOtherRows.length > 0 && reportableRows.length > 0) {
              const opAssets = [...reportableRows, ...allOtherRows].reduce((acc, rr) => acc + Math.abs(rr.values.get(h.col)?.value ?? 0), 0);
              const aoAssets = allOtherRows.reduce((acc, rr) => acc + Math.abs(rr.values.get(h.col)?.value ?? 0), 0);
              if (opAssets > moneyTol && aoAssets / opAssets >= 0.1 - 1e-6) {
                const aoRefs = allOtherRows.flatMap((rr) => (rr.values.get(h.col) ? [rr.values.get(h.col)!.ref] : []));
                pushCheck({
                  kind: "SEG_10PCT_QUANTITATIVE_TEST",
                  sheet: sheet.name,
                  period: h.label,
                  title: `ASC 280 10% Assets Threshold Watch: "All Other" (${h.label})`,
                  status: "WARNING",
                  severity: "AMBER",
                  expectedValue: 0.1,
                  actualValue: aoAssets / opAssets,
                  formattedExpected: "< 10.00% of combined segment assets",
                  formattedActual: fmtPct(aoAssets / opAssets),
                  detail: `${h.label}: "All Other" assets (${fmtCurrency(aoAssets, ccy)}) equal ${fmtPct(aoAssets / opAssets)} of combined operating segment assets.`,
                  refs: aoRefs,
                });
              }
            }
          } else if (sec === "GEO_REV" || sec === "GEO_LLA") {
            const lbl = sec === "GEO_REV" ? "Geographic Revenue" : "Geographic Long-Lived Assets";
            pushCheck({
              kind: "SEG_GEOGRAPHIC_DISAGGREGATION_PROOF",
              sheet: sheet.name,
              period: h.label,
              title: diff <= moneyTol ? `ASC 280-10-50-41 ${lbl} Proof (${h.label})` : `ASC 280-10-50-41 ${lbl} Break (${h.label})`,
              status: diff <= moneyTol ? "PASS" : "FAIL",
              severity: diff <= moneyTol ? "GREEN" : "RED",
              expectedValue: sum,
              actualValue: totCell.value,
              formattedExpected: fmtCurrency(sum, ccy),
              formattedActual: fmtCurrency(totCell.value, ccy),
              detail:
                diff <= moneyTol
                  ? `${h.label}: Sum of geographic regions (${fmtCurrency(sum, ccy)}) ties to Consolidated ${lbl} (${fmtCurrency(totCell.value, ccy)}).`
                  : `${h.label}: Sum of geographic regions (${fmtCurrency(sum, ccy)}) diverges from Consolidated ${lbl} (${fmtCurrency(totCell.value, ccy)}) by ${fmtCurrency(diff, ccy)}.`,
              refs: [...refs, totCell.ref],
            });
          }
        }
      }
    }

    if (checks.length > sheetChecksBefore) {
      anySheetMatched = true;
      if (primaryCurrency === null) primaryCurrency = ccy;
      seenCurrencies.add(ccy);
      if (primaryStandard === "ASC 280 / IFRS 8" && stdLbl !== "ASC 280 / IFRS 8") {
        primaryStandard = stdLbl;
      }
      // RT35-10: Only record summary metrics from sheets matching `primaryCurrency` (never let EUR sheet overwrite USD headline metrics!)
      if (ccy === primaryCurrency) {
        if (sheetConsolRev !== undefined) metricConsolRev = sheetConsolRev;
        if (sheetCoveragePct !== undefined) metricCoveragePct = sheetCoveragePct;
        if (sheetConsolProfit !== undefined) metricConsolProfit = sheetConsolProfit;
        if (sheetConsolAssets !== undefined) metricConsolAssets = sheetConsolAssets;
        if (sheetIntersegElim !== undefined) metricIntersegElim = sheetIntersegElim;
      }
    }
  }

  const finalCurrency = primaryCurrency ?? wbCurrency;
  if (seenCurrencies.size > 1) {
    warnings.push(
      `Multiple reporting currencies detected across segment schedules (${[...seenCurrencies].join(", ")}); summary metrics display ${finalCurrency}.`,
    );
  }

  if (!anySheetMatched || checks.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      currency: finalCurrency,
      overallStatus: "INCOMPLETE",
      metrics: {
        standardLabel: primaryStandard,
        reportableSegmentCount: reportableNames.size,
        geographicRegionCount: geoNames.size,
      },
      segments,
      checks,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: [
        "No ASC 280 / IFRS 8 operating segment roll-up, CODM profit bridge, or geographic disaggregation schedule detected.",
      ],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: SegmentAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  return {
    sourceName,
    evaluatedAtIso,
    currency: finalCurrency,
    overallStatus,
    metrics: {
      standardLabel: primaryStandard,
      reportableSegmentCount: reportableNames.size,
      geographicRegionCount: geoNames.size,
      consolidatedRevenue: metricConsolRev,
      reportableExternalRevCoveragePct: metricCoveragePct,
      consolidatedProfit: metricConsolProfit,
      consolidatedAssets: metricConsolAssets,
      intersegmentEliminationAmount: metricIntersegElim,
    },
    segments,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

/** Build an executive Markdown audit memo for the ASC 280 / IFRS 8 Segment Reporting Audit Engine. */
export function buildSegmentAuditMemoMarkdown(
  report: SegmentAuditReport,
  engagement?: EngagementMetadata,
): string {
  const ccy = report.currency;
  const lines: string[] = [
    `# Crossfoot ASC 280 / IFRS 8 Segment Reporting & Geographic Disaggregation Audit Memo`,
    ``,
    `- **Client / Source:** ${escapeMd(engagement?.clientName ?? report.sourceName)}`,
    `- **Standard:** ${escapeMd(report.metrics.standardLabel)}`,
    `- **Currency:** ${escapeMd(ccy)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Reportable Segments:** ${report.metrics.reportableSegmentCount} · **Geographic Regions:** ${report.metrics.geographicRegionCount}`,
  ];
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${escapeMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escapeMd(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escapeMd(engagement.reviewer)}`);
  lines.push(`- **Evaluated At:** ${report.evaluatedAtIso}`, ``);

  const kpis: string[] = [];
  if (report.metrics.consolidatedRevenue !== undefined) {
    kpis.push(`Consolidated Revenue: **${fmtCurrency(report.metrics.consolidatedRevenue, ccy)}**`);
  }
  if (report.metrics.reportableExternalRevCoveragePct !== undefined) {
    kpis.push(`Reportable External Revenue Coverage (75% Test): **${fmtPct(report.metrics.reportableExternalRevCoveragePct)}**`);
  }
  if (report.metrics.consolidatedProfit !== undefined) {
    kpis.push(`Consolidated Profit / Operating Income: **${fmtCurrency(report.metrics.consolidatedProfit, ccy)}**`);
  }
  if (report.metrics.consolidatedAssets !== undefined) {
    kpis.push(`Consolidated Assets: **${fmtCurrency(report.metrics.consolidatedAssets, ccy)}**`);
  }
  if (report.metrics.intersegmentEliminationAmount !== undefined) {
    kpis.push(`Intersegment Eliminations: **${fmtCurrency(report.metrics.intersegmentEliminationAmount, ccy)}**`);
  }
  if (kpis.length > 0) {
    lines.push(`## Key Segment & CODM Telemetry`, ...kpis.map((k) => `- ${k}`), ``);
  }

  lines.push(
    `## Verification Checks`,
    `| ID | Segment / Period | Check | Expected | Actual | Status | Cells |`,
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
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 280 / IFRS 8 audit)._`,
  );
  return lines.join("\n");
}
