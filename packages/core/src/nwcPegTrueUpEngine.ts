/**
 * Crossfoot v13.2.0 — Enterprise Platform Super-Engine #10:
 * Institutional Net Working Capital (NWC) Peg, Cash Conversion Cycle (DSO / DIO / DPO),
 * Debt-Like Items & Closing Purchase Price True-Up Audit Engine!
 *
 * Deterministically audits buy-side / sell-side M&A Quality of Earnings (QoE / FDD)
 * Working Capital Peg workbooks & closing statements (Excel .xlsx/.csv/.tsv & PDF decks):
 *  1. Cash-Free, Debt-Free NWC Footing (NWC-1):
 *     - Operating Current Assets (ex-Cash) === AR + Inventory + Prepaid/Other Operating CA
 *     - Operating Current Liabilities (ex-Debt) === AP + Accrued Expenses + ST Deferred Rev + Other Operating CL
 *     - Unadjusted NWC === Operating Current Assets − Operating Current Liabilities
 *     - Detects Cash improperly included inside NWC Assets or ST Debt/Revolver inside NWC Liabilities!
 *  2. QoE / FDD NWC Normalization Bridge (NWC-2):
 *     - Adjusted NWC === Unadjusted NWC + Normalization Adjustments
 *  3. Trailing NWC Peg & Seasonality Swing Proof (NWC-3):
 *     - Trailing period average across monthly/quarterly historical columns === Stated Target NWC Peg
 *     - Flags High Seasonality Swing ((Peak − Trough) > 35% of |Peg|) as AMBER revolver/collar Watch
 *  4. Closing Purchase Price True-Up & EV-to-Equity Bridge (NWC-4):
 *     - Closing NWC Adjustment === Closing NWC − Target NWC Peg (respecting symmetric --collar deadband!)
 *     - Adjusted Closing Equity Purchase Price === Headline EV + Closing Cash − Closing Debt − Debt-Like Items − Tx Expenses + Closing NWC Adjustment
 *  5. Debt-Like Items Footing & Reclassification Watch (NWC-5):
 *     - Sum of Debt-Like line items === Stated Total Debt-Like Items
 *  6. Cash Conversion Cycle (CCC) & Efficiency Proofs (NWC-6..NWC-9):
 *     - DSO = (AR ÷ Revenue) × DaysBasis (365 or 360) vs Reported DSO
 *     - DIO = (Inventory ÷ COGS) × DaysBasis vs Reported DIO
 *     - DPO = (AP ÷ COGS) × DaysBasis vs Reported DPO
 *     - CCC = DSO + DIO − DPO vs Reported CCC
 *     - NWC % of Revenue = NWC ÷ Revenue vs Reported NWC % of Revenue
 *  7. Closing Window-Dressing & Quality Watches (NWC-10..NWC-12):
 *     - AP Stretching Watch (Closing DPO spikes > +15 days vs prior/historical average, or Closing NWC shortfall > 15% of Peg)
 *     - AR Channel-Stuffing Watch (Closing DSO spikes > +15 days vs prior/historical average)
 *     - Negative NWC / Deferred Revenue Haircut Watch
 *  8. Fail-Closed Formula Error Scan (NWC-ERR) across all matched rows & columns!
 */

import { parseFinancialNumber } from "./decimal.ts";
import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export type NwcCheckKind =
  | "NWC_CFDF_FOOTING"
  | "NWC_NORMALIZATION_BRIDGE"
  | "NWC_PEG_SEASONALITY"
  | "NWC_CLOSING_TRUEUP"
  | "NWC_DEBT_LIKE_ITEMS"
  | "NWC_CCC_EFFICIENCY"
  | "NWC_WINDOW_DRESSING"
  | "NWC_EVAL_ERROR";

export type NwcCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface NwcCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface NwcAuditCheck {
  id: string;
  kind: NwcCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "DAYS";
  currency: string;
  status: NwcCheckStatus;
  severity: AuditSeverity;
  detail: string;
  refs: NwcCellRef[];
}

export interface NwcPeriodPoint {
  periodLabel: string;
  nwc: number;
  revenue?: number;
  dsoDays?: number;
  dioDays?: number;
  dpoDays?: number;
}

export interface NwcDebtLikeItem {
  label: string;
  amount: number;
  ref?: NwcCellRef;
}

export interface NwcPegTrueUpMetrics {
  currency: string;
  daysBasis: number;
  collarAmount: number;
  operatingCurrentAssets?: number;
  operatingCurrentLiabilities?: number;
  unadjustedNwc?: number;
  normalizationAdjustments?: number;
  adjustedNwc?: number;
  targetNwcPeg?: number;
  computedTrailingPeg?: number;
  closingNwc?: number;
  closingNwcAdjustment?: number;
  statedClosingAdjustment?: number;
  seasonalityPeak?: number;
  seasonalityTrough?: number;
  seasonalitySwing?: number;
  seasonalitySwingPct?: number;
  headlineEv?: number;
  closingCash?: number;
  closingDebt?: number;
  totalDebtLikeItems?: number;
  transactionExpenses?: number;
  impliedClosingEquityPrice?: number;
  statedClosingEquityPrice?: number;
  revenue?: number;
  cogs?: number;
  accountsReceivable?: number;
  inventory?: number;
  accountsPayable?: number;
  deferredRevenue?: number;
  computedDsoDays?: number;
  reportedDsoDays?: number;
  computedDioDays?: number;
  reportedDioDays?: number;
  computedDpoDays?: number;
  reportedDpoDays?: number;
  computedCccDays?: number;
  reportedCccDays?: number;
  nwcPctOfRevenue?: number;
  reportedNwcPctOfRevenue?: number;
  nwcScore: number;
  nwcGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface NwcPegTrueUpReport {
  engine: "Crossfoot NWC Peg, CCC & Closing Purchase Price True-Up Engine";
  version: string;
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: NwcPegTrueUpMetrics;
  periods: NwcPeriodPoint[];
  debtLikeItems: NwcDebtLikeItem[];
  checks: NwcAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface NwcPegTrueUpInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface NwcPegTrueUpOptions {
  currency?: string;
  materiality?: number;
  targetPeg?: number;
  collar?: number;
  daysBasis?: number;
}

const ZERO_DEC_CCY = new Set(["JPY", "KRW", "VND", "CLP", "IDR", "HUF", "ISK", "TWD"]);
const CCY_SYMBOLS: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  JPY: "¥",
  CNY: "¥",
  CAD: "C$",
  AUD: "A$",
  NZD: "NZ$",
  HKD: "HK$",
  SGD: "S$",
  CHF: "CHF ",
  SEK: "SEK ",
  NOK: "NOK ",
  DKK: "DKK ",
  INR: "₹",
  BRL: "R$",
  MXN: "MX$",
  KRW: "₩",
  ZAR: "R",
  PLN: "PLN ",
  AED: "AED ",
  SAR: "SAR ",
  TWD: "NT$",
};

export function formatNwcMoney(value: number, currency = "USD"): string {
  if (!Number.isFinite(value)) return "—";
  const ccy = currency.toUpperCase();
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const neg = value < 0;
  const abs = Math.abs(value);
  const zeroDec = ZERO_DEC_CCY.has(ccy);
  let body: string;
  if (abs >= 1e9) body = `${(abs / 1e9).toFixed(2)}B`;
  else if (abs >= 1e6) body = `${(abs / 1e6).toFixed(2)}M`;
  else if (abs >= 1e3 && !zeroDec) body = `${(abs / 1e3).toFixed(2)}K`;
  else body = zeroDec ? Math.round(abs).toLocaleString("en-US") : abs.toFixed(2);
  return neg ? `-${sym}${body}` : `${sym}${body}`;
}

function cleanText(raw: string): string {
  return raw
    .replace(/[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

function escMd(raw: string): string {
  return cleanText(raw)
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/\[/g, "\\[")
    .replace(/\]/g, "\\]")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function colToLetters(col: number): string {
  let n = col;
  let out = "";
  while (n > 0) {
    const r = (n - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || "A";
}

function detectCurrencyFromText(text: string): string | undefined {
  const t = text;
  if (/(?:€|\bEUR\b)/i.test(t)) return "EUR";
  if (/(?:£|\bGBP\b)/i.test(t)) return "GBP";
  if (/(?:¥|\bJPY\b)/i.test(t) && !/\bCNY\b|\bRMB\b/i.test(t)) return "JPY";
  if (/\b(?:CNY|RMB)\b/i.test(t)) return "CNY";
  if (/(?:C\$|\bCAD\b)/i.test(t)) return "CAD";
  if (/(?:A\$|\bAUD\b)/i.test(t)) return "AUD";
  if (/\bCHF\b/i.test(t)) return "CHF";
  if (/\bSEK\b/i.test(t)) return "SEK";
  if (/\bNOK\b/i.test(t)) return "NOK";
  if (/\bDKK\b/i.test(t)) return "DKK";
  if (/(?:₹|\bINR\b)/i.test(t)) return "INR";
  if (/(?:R\$|\bBRL\b)/i.test(t)) return "BRL";
  if (/(?:₩|\bKRW\b)/i.test(t)) return "KRW";
  if (/(?:\$|\bUSD\b)/i.test(t)) return "USD";
  return undefined;
}

function detectBannerScale(text: string): number {
  const t = text.toLowerCase();
  // RT122-02: Require explicit currency symbol/code, `in`, or `000` context so footnote markers `(b)`, `(m)`, `(k)` NEVER rescale the sheet!
  if (
    /\b(?:in|expressed in)\s+(?:us\$|c\$|a\$|€|£|\$|usd|eur|gbp|cad|aud|chf|jpy|sek|nok|dkk|inr|brl|krw)?\s*billions?\b|\(\s*(?:us\$|c\$|a\$|€|£|\$|usd|eur|gbp|cad|aud|chf|jpy)\s*(?:bn?|billions?)\s*\)/i.test(
      t,
    )
  ) {
    return 1e9;
  }
  if (
    /\b(?:in|expressed in)\s+(?:us\$|c\$|a\$|€|£|\$|usd|eur|gbp|cad|aud|chf|jpy|sek|nok|dkk|inr|brl|krw)?\s*millions?\b|\(\s*(?:us\$|c\$|a\$|€|£|\$|usd|eur|gbp|cad|aud|chf|jpy)\s*(?:mm?|millions?)\s*\)/i.test(
      t,
    )
  ) {
    return 1e6;
  }
  if (
    /\b(?:in|expressed in)\s+(?:us\$|c\$|a\$|€|£|\$|usd|eur|gbp|cad|aud|chf|jpy|sek|nok|dkk|inr|brl|krw)?\s*thousands?\b|\(\s*(?:us\$|c\$|a\$|€|£|\$|usd|eur|gbp|cad|aud|chf|jpy)\s*(?:k|thousands?)\s*\)|\(\s*(?:[$€£¥]?\s*)?000s?\s*\)/i.test(
      t,
    )
  ) {
    return 1e3;
  }
  return 1;
}

function isErrorCode(v: unknown): string | undefined {
  if (typeof v !== "string") return undefined;
  const s = v.trim().toUpperCase();
  if (/^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA)$/.test(s)) return s;
  return undefined;
}

function parseCellNumeric(
  cell: XlsxCellModel | undefined,
  kind: "MONEY" | "PCT" | "DAYS",
  bannerScale: number,
): { value: number; hadExplicitSuffix: boolean; hadPercent: boolean } | undefined {
  if (!cell) return undefined;
  const rawVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (rawVal === undefined || rawVal === null || typeof rawVal === "boolean") return undefined;
  if (typeof rawVal === "number") {
    if (!Number.isFinite(rawVal)) return undefined;
    if (kind === "PCT") {
      const fmt = (cell.numFmt ?? "").toLowerCase();
      const isPctFmt = cell.isPercentFmt || fmt.includes("%");
      if (isPctFmt) return { value: rawVal * 100, hadExplicitSuffix: false, hadPercent: true };
      // RT122-19: Only treat unformatted decimal strictly inside (-1, 1) as fractional % (never turn plain 1.2% into 120%!)
      if (Math.abs(rawVal) < 1 && rawVal !== 0) return { value: rawVal * 100, hadExplicitSuffix: false, hadPercent: false };
      return { value: rawVal, hadExplicitSuffix: false, hadPercent: false };
    }
    if (kind === "DAYS") {
      return { value: rawVal, hadExplicitSuffix: false, hadPercent: false };
    }
    return { value: rawVal * bannerScale, hadExplicitSuffix: false, hadPercent: false };
  }
  if (typeof rawVal === "string") {
    if (isErrorCode(rawVal)) return undefined;
    const s = cleanText(rawVal);
    if (!s || /^[-–—]+$/.test(s)) return undefined;
    const isParenNeg = /^\(.*\)$/.test(s);
    let inner = isParenNeg ? s.slice(1, -1).trim() : s;
    const isLeadingNeg = inner.startsWith("-") || inner.startsWith("−");
    if (isLeadingNeg) inner = inner.slice(1).trim();
    const neg = isParenNeg !== isLeadingNeg;

    const hadPercent = /%$/.test(inner);
    if (hadPercent) inner = inner.slice(0, -1).trim();
    inner = inner.replace(/\s*(?:days?|d)$/i, "").trim();
    inner = inner.replace(/^(?:US\$|C\$|A\$|NZ\$|HK\$|S\$|R\$|MX\$|NT\$|CHF|EUR|GBP|USD|JPY|CAD|AUD|SEK|NOK|DKK|INR|KRW|PLN|AED|SAR|[$€£¥₹₩])\s*/i, "");

    let suffixMult = 1;
    let hadExplicitSuffix = false;
    const sufMatch = inner.match(/(BN|MM|[BMK])$/i);
    if (sufMatch && kind === "MONEY") {
      const suf = sufMatch[1]!.toUpperCase();
      inner = inner.slice(0, inner.length - suf.length).trim();
      hadExplicitSuffix = true;
      if (suf === "B" || suf === "BN") suffixMult = 1e9;
      else if (suf === "M" || suf === "MM") suffixMult = 1e6;
      else if (suf === "K") suffixMult = 1e3;
    }

    // RT122-04: Delegate to locale-aware parseFinancialNumber so EU decimals ("1.234,56" / "45,1") parse accurately!
    const pfn = parseFinancialNumber(inner, { locale: "AUTO", bannerScale: 1n });
    if (!pfn) return undefined;
    const parsed = Number(pfn.valueMicro) / 1_000_000;
    if (!Number.isFinite(parsed)) return undefined;
    const signed = neg ? -Math.abs(parsed) : Math.abs(parsed);

    if (kind === "PCT") {
      if (hadPercent) return { value: signed, hadExplicitSuffix: false, hadPercent: true };
      if (Math.abs(signed) < 1 && signed !== 0) return { value: signed * 100, hadExplicitSuffix: false, hadPercent: false };
      return { value: signed, hadExplicitSuffix: false, hadPercent: false };
    }
    if (kind === "DAYS") {
      return { value: signed, hadExplicitSuffix: false, hadPercent: false };
    }
    return {
      value: signed * (hadExplicitSuffix ? suffixMult : bannerScale),
      hadExplicitSuffix,
      hadPercent: false,
    };
  }
  return undefined;
}

interface ExtractedRow {
  rowNum: number;
  label: string;
  labelLower: string;
  sheet: string;
  cellsByCol: Map<number, XlsxCellModel>;
}

interface ParsedNwcSheet {
  sheetName: string;
  currency: string;
  bannerScale: number;
  score: number;
  explicitNwcSignals: number;
  rows: ExtractedRow[];
  headerRow?: number;
  colHeaders: Map<number, string>;
  errorRefs: Array<{ ref: NwcCellRef; code: string }>;
  // Key extracted metrics (RT122-21: support additive multi-line AR & Inventory components!)
  arItems: Array<{ label: string; val: number; ref: NwcCellRef }>;
  inventoryItems: Array<{ label: string; val: number; ref: NwcCellRef }>;
  prepaidsOtherCa?: Array<{ label: string; val: number; ref: NwcCellRef }>;
  cashInAssetsWarning?: { val: number; ref: NwcCellRef };
  statedOperatingCa?: { val: number; ref: NwcCellRef };
  ap?: { val: number; ref: NwcCellRef };
  accruedExpenses?: Array<{ label: string; val: number; ref: NwcCellRef }>;
  deferredRevenue?: { val: number; ref: NwcCellRef };
  otherOperatingCl?: Array<{ label: string; val: number; ref: NwcCellRef }>;
  debtInLiabWarning?: { val: number; ref: NwcCellRef };
  statedOperatingCl?: { val: number; ref: NwcCellRef };
  statedUnadjustedNwc?: { val: number; ref: NwcCellRef };
  normalizationAdjustments: Array<{ label: string; val: number; ref: NwcCellRef }>;
  statedTotalNormalization?: { val: number; ref: NwcCellRef };
  statedAdjustedNwc?: { val: number; ref: NwcCellRef };
  targetPeg?: { val: number; ref: NwcCellRef };
  pegFromDedicatedRow?: boolean;
  closingNwc?: { val: number; ref: NwcCellRef };
  closingFromDedicatedRow?: boolean;
  statedClosingAdj?: { val: number; ref: NwcCellRef };
  periodPoints: NwcPeriodPoint[];
  // Purchase price bridge & debt-like items
  headlineEv?: { val: number; ref: NwcCellRef };
  closingCash?: { val: number; ref: NwcCellRef };
  closingCashExplicit?: boolean;
  closingDebt?: { val: number; ref: NwcCellRef };
  transactionExpenses?: { val: number; ref: NwcCellRef };
  debtLikeItems: NwcDebtLikeItem[];
  statedTotalDebtLike?: { val: number; ref: NwcCellRef };
  statedClosingEquityPrice?: { val: number; ref: NwcCellRef };
  // Efficiency / CCC
  revenue?: { val: number; ref: NwcCellRef };
  cogs?: { val: number; ref: NwcCellRef };
  reportedDso?: { val: number; ref: NwcCellRef };
  reportedDio?: { val: number; ref: NwcCellRef };
  reportedDpo?: { val: number; ref: NwcCellRef };
  reportedCcc?: { val: number; ref: NwcCellRef };
  reportedNwcPctRev?: { val: number; ref: NwcCellRef };
  historicalDsoSeries: number[];
  historicalDpoSeries: number[];
}

function isHistoricalColHeader(h: string): boolean {
  const s = h.trim().toLowerCase();
  if (!s) return false;
  // RT122-06: Exclude peg/closing/forecast/budget columns; accept 2-digit years (Jan-25, FY25, FY25A) & LTM/T12M!
  if (/\b(?:peg|target|closing|est\.?\s*clos|actual\s*clos|true[\s-]*up|adjustment|variance|diff|avg|average|mean|min|max|peak|trough|notes?|comment|metric|item|description|budget|plan|forecast|proj|projected|guidance)\b/i.test(s)) {
    return false;
  }
  if (/[0-9][epf]$/i.test(s)) return false; // Exclude forecast columns like FY25E / 2026E / 2026P / FY26F from trailing historical peg!
  return /^(?:(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)(?:[\s\-']*(?:20)?\d{2})?|q[1-4][\s\-']*(?:20)?\d{2}a?|(?:fy|cy)?\s*(?:20)?\d{2}a?|m(?:0?[1-9]|1[0-2])|month\s*\d+|t12m|ltm(?:\s*m\d+)?)$/i.test(s);
}

function isClosingColHeader(h: string): boolean {
  // RT122-17: Never match "Closing Variance" / "Closing Adjustment" / "Closing vs Peg" as the Closing balance column!
  if (/\b(?:var|variance|diff|difference|adjustment|adj|true[\s-]*up|vs\.?|peg|delta|change|notes?|comment)\b/i.test(h)) {
    return false;
  }
  return /\b(?:closing|est\.?\s*clos|actual\s*clos|at\s*close|close\s*date|final\s*clos|pro\s*forma\s*clos)\b/i.test(h);
}

function isPegColHeader(h: string): boolean {
  return /\b(?:target\s*(?:nwc\s*)?peg|nwc\s*peg|target\s*nwc|peg|ltm\s*avg|12m\s*avg|trailing\s*avg|average)\b/i.test(h);
}

function extractSheetNwc(
  sheet: XlsxSheetModel,
  forcedCurrency?: string,
  opts?: { disableBannerScale?: boolean },
): ParsedNwcSheet {
  const byRow = new Map<number, Map<number, XlsxCellModel>>();
  let maxRow = 0;
  let maxCol = 0;
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    let rm = byRow.get(cell.row);
    if (!rm) {
      rm = new Map();
      byRow.set(cell.row, rm);
    }
    rm.set(cell.col, cell);
  }

  const rows: ExtractedRow[] = [];
  for (let r = 1; r <= maxRow; r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    let label = "";
    for (let c = 1; c <= Math.min(maxCol, 3); c++) {
      const cell = rm.get(c);
      if (!cell) continue;
      const v = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof v === "string" && !isErrorCode(v) && cleanText(v).length > 0) {
        if (!label && !/^[\d$€£¥₹₩().,%\-+]+$/.test(cleanText(v))) {
          label = cleanText(v);
          break;
        }
      }
    }
    rows.push({
      rowNum: r,
      label,
      labelLower: label.toLowerCase(),
      sheet: sheet.name,
      cellsByCol: rm,
    });
  }

  // Detect header row FIRST so bannerText scans only title/header rows above data (RT122-02)!
  let headerRow: number | undefined;
  const colHeaders = new Map<number, string>();
  let bestHeaderScore = 0;
  for (const row of rows.slice(0, 12)) {
    let hScore = 0;
    const temp = new Map<number, string>();
    for (const [col, cell] of row.cellsByCol.entries()) {
      if (col === 1) continue;
      const v = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof v === "string") {
        const txt = cleanText(v);
        if (!txt) continue;
        temp.set(col, txt);
        if (isHistoricalColHeader(txt) || isClosingColHeader(txt) || isPegColHeader(txt) || /\b(?:actual|amount|value|ltm|fy|closing|peg|balance)\b/i.test(txt)) {
          hScore += 2;
        }
      }
    }
    if (hScore > bestHeaderScore) {
      bestHeaderScore = hScore;
      headerRow = row.rowNum;
      colHeaders.clear();
      for (const [k, v] of temp.entries()) colHeaders.set(k, v);
    }
  }

  let bannerText = sheet.name + " ";
  const bannerMaxRow = headerRow !== undefined ? headerRow : Math.min(maxRow, 3);
  for (let r = 1; r <= bannerMaxRow; r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    for (const c of rm.values()) {
      const v = c.evaluatedValue ?? c.cachedValue;
      if (typeof v === "string") bannerText += v + " ";
    }
  }
  const currency = (forcedCurrency || detectCurrencyFromText(bannerText) || "USD").toUpperCase();
  const bannerScale = opts?.disableBannerScale ? 1 : detectBannerScale(bannerText);

  // Determine primary value column (Closing > Latest Historical > LTM/Actual > Col 2)
  const histCols: number[] = [];
  let closingCol: number | undefined;
  let pegCol: number | undefined;
  for (const [col, hdr] of [...colHeaders.entries()].sort((a, b) => a[0] - b[0])) {
    if (isClosingColHeader(hdr)) closingCol = col;
    else if (isPegColHeader(hdr)) pegCol = col;
    else if (isHistoricalColHeader(hdr)) histCols.push(col);
  }

  const pickVal = (
    row: ExtractedRow,
    kind: "MONEY" | "PCT" | "DAYS",
    preferCol?: number,
  ): { val: number; ref: NwcCellRef; col: number } | undefined => {
    const tryCol = (c: number) => {
      const cell = row.cellsByCol.get(c);
      const parsed = parseCellNumeric(cell, kind, bannerScale);
      if (parsed === undefined) return undefined;
      return {
        val: parsed.value,
        ref: { sheet: sheet.name, address: `${colToLetters(c)}${row.rowNum}`, label: row.label },
        col: c,
      };
    };
    if (preferCol !== undefined) {
      const r = tryCol(preferCol);
      if (r) return r;
    }
    if (closingCol !== undefined) {
      const r = tryCol(closingCol);
      if (r) return r;
    }
    if (histCols.length > 0) {
      for (let i = histCols.length - 1; i >= 0; i--) {
        const r = tryCol(histCols[i]!);
        if (r) return r;
      }
    }
    // Fallback: first numeric cell in columns >= 2
    for (let c = 2; c <= maxCol; c++) {
      const r = tryCol(c);
      if (r) return r;
    }
    return undefined;
  };

  const out: ParsedNwcSheet = {
    sheetName: sheet.name,
    currency,
    bannerScale,
    score: 0,
    explicitNwcSignals: 0,
    rows,
    headerRow,
    colHeaders,
    errorRefs: [],
    arItems: [],
    inventoryItems: [],
    prepaidsOtherCa: [],
    accruedExpenses: [],
    otherOperatingCl: [],
    normalizationAdjustments: [],
    periodPoints: [],
    debtLikeItems: [],
    historicalDsoSeries: [],
    historicalDpoSeries: [],
  };

  // Context gate: require explicit NWC / Peg / True-Up / CCC / Debt-Like / QoE signal (RT122-05!)
  let domainSignals = 0;
  let explicitNwcSignals = 0;
  if (/\b(?:nwc|working\s*capital|peg|true[\s-]*up|cash\s*conversion|ccc|debt[\s-]*like|cfdf)\b/i.test(bannerText)) {
    domainSignals += 3;
    explicitNwcSignals += 1;
  }

  let inAssetsSection = false;
  let inLiabSection = false;
  let inNormSection = false;
  let inDebtLikeSection = false;
  let inBridgeSection = false;

  const scanRowErrors = (row: ExtractedRow) => {
    for (const [col, cell] of row.cellsByCol.entries()) {
      const e1 = isErrorCode(cell.evaluatedValue);
      const e2 = isErrorCode(cell.cachedValue);
      const code = e1 || e2;
      if (code) {
        out.errorRefs.push({
          ref: { sheet: sheet.name, address: `${colToLetters(col)}${row.rowNum}`, label: row.label },
          code,
        });
      }
    }
  };

  // RT122-20: Scan ALL rows on the sheet (including <= headerRow and memo rows) for formula errors!
  for (const row of rows) {
    scanRowErrors(row);
  }

  for (const row of rows) {
    if (headerRow !== undefined && row.rowNum <= headerRow) continue;
    const lbl = row.label;
    const low = row.labelLower;
    if (!lbl) continue;

    // Section header transitions
    const hasNumeric = pickVal(row, "MONEY") !== undefined;
    if (!hasNumeric) {
      if (/\b(?:operating\s+current\s+assets|working\s+capital\s+assets|current\s+assets)\b/i.test(low)) {
        inAssetsSection = true;
        inLiabSection = false;
        inNormSection = false;
        inDebtLikeSection = false;
        inBridgeSection = false;
        continue;
      }
      if (/\b(?:operating\s+current\s+liabilities|working\s+capital\s+liabilities|current\s+liabilities)\b/i.test(low)) {
        inAssetsSection = false;
        inLiabSection = true;
        inNormSection = false;
        inDebtLikeSection = false;
        inBridgeSection = false;
        continue;
      }
      if (/\b(?:qoe|fdd|nwc)?\s*normalization\s+adjustments?\b|\bworking\s+capital\s+adjustments?\b/i.test(low)) {
        inAssetsSection = false;
        inLiabSection = false;
        inNormSection = true;
        inDebtLikeSection = false;
        inBridgeSection = false;
        domainSignals += 2;
        explicitNwcSignals += 1;
        continue;
      }
      if (/\bdebt[\s-]*like\s+items?\b/i.test(low)) {
        inAssetsSection = false;
        inLiabSection = false;
        inNormSection = false;
        inDebtLikeSection = true;
        inBridgeSection = false;
        domainSignals += 2;
        explicitNwcSignals += 1;
        continue;
      }
      if (/\b(?:purchase\s+price\s+(?:bridge|true[\s-]*up|adjustment)|ev[\s-]*to[\s-]*equity|closing\s+consideration)\b/i.test(low)) {
        inAssetsSection = false;
        inLiabSection = false;
        inNormSection = false;
        inDebtLikeSection = false;
        inBridgeSection = true;
        domainSignals += 2;
        explicitNwcSignals += 1;
        continue;
      }
    }

    // 1. Target NWC Peg
    if (/\b(?:target\s*(?:net\s*)?(?:working\s*capital|nwc)\s*peg|(?:net\s*)?(?:working\s*capital|nwc)\s*peg|target\s*nwc|reference\s*nwc|peg\s*target)\b/i.test(low) && !/\b(?:variance|diff|adjustment|true[\s-]*up|excess|shortfall|%|pct|ratio)\b/i.test(low)) {
      const v = pickVal(row, "MONEY", pegCol);
      if (v && !out.pegFromDedicatedRow) {
        out.targetPeg = { val: v.val, ref: v.ref };
        out.pegFromDedicatedRow = true;
        domainSignals += 3;
        explicitNwcSignals += 1;
      }
      inNormSection = false;
      inDebtLikeSection = false;
    }
    // 2. Closing NWC Adjustment / True-Up
    else if (/\b(?:closing\s*(?:nwc|working\s*capital)\s*(?:adjustment|true[\s-]*up)|(?:nwc|working\s*capital)\s*(?:true[\s-]*up|adjustment\s*(?:to\s*purchase\s*price|vs\.?\s*peg)?)|excess\s*\/\s*\(shortfall\)\s*(?:vs\.?\s*peg)?)\b/i.test(low) && !inNormSection) {
      const v = pickVal(row, "MONEY");
      if (v && !out.statedClosingAdj) {
        out.statedClosingAdj = { val: v.val, ref: v.ref };
        domainSignals += 3;
        explicitNwcSignals += 1;
      }
      inDebtLikeSection = false;
    }
    // 3. Closing / Estimated Closing NWC
    else if (/\b(?:(?:estimated|actual|final)?\s*closing\s*(?:net\s*)?(?:working\s*capital|nwc))\b/i.test(low) && !/\b(?:adjustment|true[\s-]*up|peg|%|pct|revenue|equity|cash|debt)\b/i.test(low)) {
      const v = pickVal(row, "MONEY", closingCol);
      if (v && !out.closingFromDedicatedRow) {
        out.closingNwc = { val: v.val, ref: v.ref };
        out.closingFromDedicatedRow = true;
        domainSignals += 3;
        explicitNwcSignals += 1;
      }
      inNormSection = false;
      inDebtLikeSection = false;
    }
    // 4. NWC % of Revenue
    else if (/\b(?:(?:adjusted\s*)?(?:net\s*working\s*capital|nwc)\s*(?:%|pct|as\s*a?\s*%|\/\s*(?:ltm\s*)?rev))/i.test(low)) {
      const v = pickVal(row, "PCT");
      if (v && !out.reportedNwcPctRev) {
        out.reportedNwcPctRev = { val: v.val, ref: v.ref };
        domainSignals += 2;
        explicitNwcSignals += 1;
      }
      inNormSection = false;
      inDebtLikeSection = false;
    }
    // 5. Adjusted NWC (supersedes Unadjusted NWC for peg series, closing NWC & peg unless dedicated summary rows already set!)
    else if (/\b(?:adjusted|normalized|qoe[\s-]*adjusted|pro\s*forma)\s*(?:net\s*working\s*capital|nwc)\b/i.test(low) && !/\b(?:peg|target|%|pct|revenue|adjustment|true[\s-]*up)\b/i.test(low)) {
      const v = pickVal(row, "MONEY");
      if (v && !out.statedAdjustedNwc) {
        out.statedAdjustedNwc = { val: v.val, ref: v.ref };
        domainSignals += 3;
        explicitNwcSignals += 1;
      }
      if (histCols.length >= 2) {
        const adjPoints: NwcPeriodPoint[] = [];
        for (const hc of histCols) {
          const pv = parseCellNumeric(row.cellsByCol.get(hc), "MONEY", bannerScale);
          if (pv !== undefined) {
            adjPoints.push({ periodLabel: colHeaders.get(hc) || `Col ${hc}`, nwc: pv.value });
          }
        }
        if (adjPoints.length >= 2) out.periodPoints = adjPoints;
      }
      if (closingCol !== undefined && !out.closingFromDedicatedRow) {
        const cv = parseCellNumeric(row.cellsByCol.get(closingCol), "MONEY", bannerScale);
        if (cv !== undefined) {
          out.closingNwc = { val: cv.value, ref: { sheet: sheet.name, address: `${colToLetters(closingCol)}${row.rowNum}`, label: row.label } };
        }
      }
      if (pegCol !== undefined && !out.pegFromDedicatedRow) {
        const pv = parseCellNumeric(row.cellsByCol.get(pegCol), "MONEY", bannerScale);
        if (pv !== undefined) {
          out.targetPeg = { val: pv.value, ref: { sheet: sheet.name, address: `${colToLetters(pegCol)}${row.rowNum}`, label: row.label } };
        }
      }
      inNormSection = false;
      inDebtLikeSection = false;
    }
    // 6. Unadjusted / Reported Net Working Capital
    else if (/^(?:unadjusted\s+|reported\s+|operating\s+|cash[\s-]*free[\s,]*debt[\s-]*free\s+)?(?:net\s*working\s*capital|nwc)\b/i.test(low) && !/\b(?:peg|target|%|pct|revenue|adjustment|true[\s-]*up|change|delta|assets|liabilities)\b/i.test(low)) {
      const v = pickVal(row, "MONEY");
      if (v && !out.statedUnadjustedNwc) {
        out.statedUnadjustedNwc = { val: v.val, ref: v.ref };
        domainSignals += 3;
        explicitNwcSignals += 1;
      }
      if (histCols.length >= 2 && out.periodPoints.length === 0) {
        for (const hc of histCols) {
          const pv = parseCellNumeric(row.cellsByCol.get(hc), "MONEY", bannerScale);
          if (pv !== undefined) {
            out.periodPoints.push({ periodLabel: colHeaders.get(hc) || `Col ${hc}`, nwc: pv.value });
          }
        }
      }
      if (closingCol !== undefined && !out.closingNwc) {
        const cv = parseCellNumeric(row.cellsByCol.get(closingCol), "MONEY", bannerScale);
        if (cv !== undefined) {
          out.closingNwc = { val: cv.value, ref: { sheet: sheet.name, address: `${colToLetters(closingCol)}${row.rowNum}`, label: row.label } };
        }
      }
      if (pegCol !== undefined && !out.targetPeg) {
        const pv = parseCellNumeric(row.cellsByCol.get(pegCol), "MONEY", bannerScale);
        if (pv !== undefined) {
          out.targetPeg = { val: pv.value, ref: { sheet: sheet.name, address: `${colToLetters(pegCol)}${row.rowNum}`, label: row.label } };
        }
      }
      inAssetsSection = false;
      inLiabSection = false;
    }
    // 7. Total Operating Current Assets / Working Capital Assets
    else if (/\b(?:total\s*)?(?:operating|adjusted|nwc|working\s*capital)?\s*current\s*assets(?:\s*\(?ex[\s-]*cash\)?)?\b|\btotal\s*working\s*capital\s*assets\b/i.test(low)) {
      const v = pickVal(row, "MONEY");
      if (v && !out.statedOperatingCa) {
        out.statedOperatingCa = { val: v.val, ref: v.ref };
        domainSignals += 1;
        if (/\b(?:operating|nwc|working\s*capital|ex[\s-]*cash)\b/i.test(low)) explicitNwcSignals += 1;
      }
      inAssetsSection = false;
    }
    // 8. Total Operating Current Liabilities / Working Capital Liabilities
    else if (/\b(?:total\s*)?(?:operating|adjusted|nwc|working\s*capital)?\s*current\s*liabilities(?:\s*\(?ex[\s-]*debt\)?)?\b|\btotal\s*working\s*capital\s*liabilities\b/i.test(low)) {
      const v = pickVal(row, "MONEY");
      if (v && !out.statedOperatingCl) {
        out.statedOperatingCl = { val: v.val, ref: v.ref };
        domainSignals += 1;
        if (/\b(?:operating|nwc|working\s*capital|ex[\s-]*debt)\b/i.test(low)) explicitNwcSignals += 1;
      }
      inLiabSection = false;
    }
    // 9. Operating Current Asset components (RT122-21: support split AR & Inventory lines!)
    else if (/\b(?:accounts?\s*receivable|trade\s*receivables?|other\s*receivables?|a\/r)\b/i.test(low) && !/\b(?:days|dso|turnover|%|pct|write[\s-]*off|bad\s*debt|adjustment)\b/i.test(low) && !inNormSection && !inDebtLikeSection) {
      const v = pickVal(row, "MONEY");
      if (v) {
        out.arItems.push({ label: lbl, val: v.val, ref: v.ref });
        domainSignals += 1;
      }
    } else if (/\b(?:inventories|inventory|raw\s*materials?|work\s*in\s*process|\bwip\b|finished\s*goods)\b/i.test(low) && !/\b(?:days|dio|turnover|%|pct|obsolete|reserve|write[\s-]*down|adjustment)\b/i.test(low) && !inNormSection && !inDebtLikeSection) {
      const v = pickVal(row, "MONEY");
      if (v) {
        out.inventoryItems.push({ label: lbl, val: v.val, ref: v.ref });
        domainSignals += 1;
      }
    } else if (/\b(?:prepaid(?:\s*expenses?)?|other\s*(?:operating\s*)?current\s*assets)\b/i.test(low) && !inNormSection && !inDebtLikeSection) {
      const v = pickVal(row, "MONEY");
      if (v) {
        out.prepaidsOtherCa!.push({ label: lbl, val: v.val, ref: v.ref });
      }
    }
    // 10. Operating Current Liability components
    else if (/\b(?:accounts?\s*payable|trade\s*payables?|a\/p)\b/i.test(low) && !/\b(?:days|dpo|turnover|%|pct|stretch|adjustment)\b/i.test(low) && !inNormSection && !inDebtLikeSection) {
      const v = pickVal(row, "MONEY");
      if (v && !out.ap) {
        out.ap = { val: v.val, ref: v.ref };
        domainSignals += 1;
      }
    } else if (/\b(?:deferred\s*revenue|unearned\s*revenue|contract\s*liabilities?)\b/i.test(low) && !inDebtLikeSection && !inNormSection) {
      const v = pickVal(row, "MONEY");
      if (v && !out.deferredRevenue) {
        out.deferredRevenue = { val: v.val, ref: v.ref };
      }
    } else if (/\b(?:accrued\s*(?:expenses?|liabilities|payroll|compensation)|payroll\s*liabilities)\b/i.test(low) && !/\b(?:tax|income\s*tax|interest|bonus|transaction)\b/i.test(low) && !inDebtLikeSection && !inNormSection) {
      const v = pickVal(row, "MONEY");
      if (v) {
        out.accruedExpenses!.push({ label: lbl, val: v.val, ref: v.ref });
      }
    } else if (/\b(?:other\s*(?:operating\s*)?current\s*liabilities)\b/i.test(low) && !inDebtLikeSection && !inNormSection) {
      const v = pickVal(row, "MONEY");
      if (v) {
        out.otherOperatingCl!.push({ label: lbl, val: v.val, ref: v.ref });
      }
    }
    // 11. Cash inside Assets section warning vs Closing Cash in Bridge (RT122-15 & RT122-16!)
    else if (/\b(?:cash\s*(?:&|and)\s*cash\s*equivalents?|closing\s*cash|unrestricted\s*cash|restricted\s*cash|(?:\(\+\)\s*)?cash)\b/i.test(low) && !/\b(?:conversion|cycle|ccc|flow|yield|tax|interest)\b/i.test(low)) {
      const v = pickVal(row, "MONEY");
      if (v) {
        if (inAssetsSection && !inBridgeSection) {
          if (!out.cashInAssetsWarning || Math.abs(v.val) > Math.abs(out.cashInAssetsWarning.val)) {
            out.cashInAssetsWarning = { val: v.val, ref: v.ref };
          }
        } else if (!/\brestricted\b/i.test(low)) {
          const isExplicit = /\b(?:closing\s*cash|unrestricted\s*cash)\b/i.test(low);
          if (!out.closingCash || (isExplicit && !out.closingCashExplicit)) {
            out.closingCash = { val: v.val, ref: v.ref };
            out.closingCashExplicit = isExplicit;
          }
          inNormSection = false;
          inDebtLikeSection = false;
        }
      }
    }
    // 12. ST Debt inside Liabilities section warning (RT122-15!)
    else if (/\b(?:short[\s-]*term\s*debt|current\s*portion\s*of\s*(?:long[\s-]*term\s*)?debt|revolver|revolving\s*credit)\b/i.test(low) && inLiabSection && !inBridgeSection) {
      const v = pickVal(row, "MONEY");
      if (v) {
        if (!out.debtInLiabWarning || Math.abs(v.val) > Math.abs(out.debtInLiabWarning.val)) {
          out.debtInLiabWarning = { val: v.val, ref: v.ref };
        }
      }
    }
    // 13. Canonical totals & Bridge / KPI rows BEFORE section catch-alls (RT122-07!)
    else if (/\b(?:total\s*)?(?:qoe|fdd|nwc)?\s*normalization\s*adjustments?\b/i.test(low)) {
      const v = pickVal(row, "MONEY");
      if (v && !out.statedTotalNormalization) {
        out.statedTotalNormalization = { val: v.val, ref: v.ref };
        domainSignals += 2;
        explicitNwcSignals += 1;
      }
      inNormSection = false;
    } else if (/\b(?:total\s*debt[\s-]*like\s*items?|(?:\(-\)\s*)?debt[\s-]*like\s*items?)\b/i.test(low)) {
      const v = pickVal(row, "MONEY");
      if (v && !out.statedTotalDebtLike) {
        out.statedTotalDebtLike = { val: v.val, ref: v.ref };
        domainSignals += 2;
        explicitNwcSignals += 1;
      }
      inNormSection = false;
      inDebtLikeSection = false;
    } else if (/\b(?:headline\s*(?:enterprise\s*value|ev)|purchase\s*enterprise\s*value|enterprise\s*value|headline\s*purchase\s*price)\b/i.test(low) && !/\b(?:equity|ebitda|multiple|\/)\b/i.test(low)) {
      const v = pickVal(row, "MONEY");
      if (v && !out.headlineEv) {
        out.headlineEv = { val: v.val, ref: v.ref };
      }
      inNormSection = false;
      inDebtLikeSection = false;
      inBridgeSection = true;
    } else if (/\b(?:(?:closing\s*|total\s*)?(?:indebtedness|funded\s*debt|total\s*debt)|(?:\(-\)\s*)?closing\s*debt)\b/i.test(low) && !/\b(?:like|ebitda|ratio|\/|equity)\b/i.test(low)) {
      const v = pickVal(row, "MONEY");
      if (v && !out.closingDebt) {
        out.closingDebt = { val: Math.abs(v.val), ref: v.ref };
      }
      inNormSection = false;
      inDebtLikeSection = false;
    } else if (/\b(?:seller\s*)?transaction\s*(?:expenses?|fees|costs)\b/i.test(low)) {
      const v = pickVal(row, "MONEY");
      if (v && !out.transactionExpenses) {
        out.transactionExpenses = { val: Math.abs(v.val), ref: v.ref };
      }
      inNormSection = false;
      inDebtLikeSection = false;
    } else if (/\b(?:adjusted\s*closing\s*equity\s*(?:purchase\s*)?price|closing\s*equity\s*(?:purchase\s*price|value|consideration)|net\s*closing\s*purchase\s*price|final\s*equity\s*purchase\s*price)\b/i.test(low)) {
      const v = pickVal(row, "MONEY");
      if (v && !out.statedClosingEquityPrice) {
        out.statedClosingEquityPrice = { val: v.val, ref: v.ref };
        domainSignals += 2;
        explicitNwcSignals += 1;
      }
      inNormSection = false;
      inDebtLikeSection = false;
    } else if (/\b(?:ltm\s*|total\s*|annual\s*|net\s*)?revenue\b|\bnet\s*sales\b/i.test(low) && !/\b(?:deferred|unearned|nwc|working\s*capital|%|pct|growth|per)\b/i.test(low)) {
      const v = pickVal(row, "MONEY");
      if (v && !out.revenue) {
        out.revenue = { val: v.val, ref: v.ref };
      }
      inNormSection = false;
      inDebtLikeSection = false;
    } else if (/\b(?:ltm\s*|total\s*|annual\s*)?(?:cogs|cost\s*of\s*goods\s*sold|cost\s*of\s*(?:revenue|sales))\b/i.test(low) && !/\b(?:%|pct|margin)\b/i.test(low)) {
      const v = pickVal(row, "MONEY");
      if (v && !out.cogs) {
        out.cogs = { val: Math.abs(v.val), ref: v.ref };
      }
      inNormSection = false;
      inDebtLikeSection = false;
    } else if (/\b(?:dso|days\s*sales\s*outstanding)\b/i.test(low)) {
      const v = pickVal(row, "DAYS");
      if (v && !out.reportedDso) {
        out.reportedDso = { val: v.val, ref: v.ref };
        domainSignals += 2;
        explicitNwcSignals += 1;
      }
      for (const hc of histCols) {
        const hv = parseCellNumeric(row.cellsByCol.get(hc), "DAYS", 1);
        if (hv !== undefined) out.historicalDsoSeries.push(hv.value);
      }
      inNormSection = false;
      inDebtLikeSection = false;
    } else if (/\b(?:dio|days\s*inventory\s*outstanding|dsi)\b/i.test(low)) {
      const v = pickVal(row, "DAYS");
      if (v && !out.reportedDio) {
        out.reportedDio = { val: v.val, ref: v.ref };
        domainSignals += 2;
        explicitNwcSignals += 1;
      }
      inNormSection = false;
      inDebtLikeSection = false;
    } else if (/\b(?:dpo|days\s*payables?\s*outstanding)\b/i.test(low)) {
      const v = pickVal(row, "DAYS");
      if (v && !out.reportedDpo) {
        out.reportedDpo = { val: v.val, ref: v.ref };
        domainSignals += 2;
        explicitNwcSignals += 1;
      }
      for (const hc of histCols) {
        const hv = parseCellNumeric(row.cellsByCol.get(hc), "DAYS", 1);
        if (hv !== undefined) out.historicalDpoSeries.push(hv.value);
      }
      inNormSection = false;
      inDebtLikeSection = false;
    } else if (/\b(?:cash\s*conversion\s*cycle|ccc)\b/i.test(low)) {
      const v = pickVal(row, "DAYS");
      if (v && !out.reportedCcc) {
        out.reportedCcc = { val: v.val, ref: v.ref };
        domainSignals += 2;
        explicitNwcSignals += 1;
      }
      inNormSection = false;
      inDebtLikeSection = false;
    }
    // 14. Section catch-alls (only AFTER explicit canonical rows!)
    else if (inNormSection) {
      const v = pickVal(row, "MONEY");
      if (v) {
        out.normalizationAdjustments.push({ label: lbl, val: v.val, ref: v.ref });
      }
    } else if (inDebtLikeSection) {
      const v = pickVal(row, "MONEY");
      if (v) {
        // RT122-18: Preserve relative sign on Debt-Like items so offsetting credits net properly!
        out.debtLikeItems.push({ label: lbl, amount: v.val, ref: v.ref });
      }
    }
  }

  out.score = domainSignals;
  out.explicitNwcSignals = explicitNwcSignals;
  return out;
}

function extractPdfNwc(pdfDoc: PdfExtractionResult, forcedCurrency?: string): ParsedNwcSheet | undefined {
  let best: ParsedNwcSheet | undefined;
  for (const tbl of pdfDoc.tables) {
    const bannerText = `${tbl.title} ${tbl.bannerText ?? ""} ${tbl.headers.join(" ")}`;
    const currency = (forcedCurrency || detectCurrencyFromText(bannerText) || "USD").toUpperCase();

    // Build synthetic XlsxSheetModel from PDF table so all extraction & validation rules share 100% parity!
    const sheetName = `Page_${tbl.page}`;
    const cells = new Map<string, XlsxCellModel>();
    const addCell = (r: number, c: number, val: number | string) => {
      const addr = `${colToLetters(c)}${r}`;
      cells.set(addr, {
        sheet: sheetName,
        address: addr,
        row: r,
        col: c,
        rawType: typeof val === "number" ? "number" : "string",
        cachedValue: val,
        evaluatedValue: val,
        numFmtScale: 1n,
        isPercentFmt: false,
        staleCheckStatus: "N/A",
      });
    };
    addCell(1, 1, tbl.title || "Table");
    tbl.headers.forEach((h, idx) => addCell(2, idx + 1, h));
    tbl.rows.forEach((row, rIdx) => {
      const rNum = rIdx + 3;
      addCell(rNum, 1, row.label);
      row.cells.forEach((c) => {
        const valNum = Number(c.parsed.valueMicro) / 1_000_000;
        const textVal = c.parsed.isPercent ? `${valNum}%` : valNum;
        addCell(rNum, c.colIndex + 2, textVal);
      });
    });

    const synthSheet: XlsxSheetModel = {
      name: sheetName,
      hidden: false,
      rowCount: tbl.rows.length + 2,
      colCount: Math.max(2, tbl.headers.length + 1),
      cells,
      headersByCol: new Map(),
      labelsByRow: new Map(),
    };
    // RT122-01: Disable banner scale re-multiplication on PDF tables (PDF parsed.valueMicro already applied bannerScale!) and NEVER fabricate "NWC Schedule"!
    const parsed = extractSheetNwc(synthSheet, currency, { disableBannerScale: true });
    if (!best || parsed.score > best.score) best = parsed;
  }
  return best;
}

export function runNwcPegTrueUpAudit(
  input: NwcPegTrueUpInput,
  options?: NwcPegTrueUpOptions,
): NwcPegTrueUpReport {
  const evaluatedAtIso = new Date().toISOString();
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "workbook";
  const daysBasis = options?.daysBasis && (options.daysBasis === 360 || options.daysBasis === 365) ? options.daysBasis : 365;
  const collar = options?.collar !== undefined && Number.isFinite(options.collar) && options.collar >= 0 ? options.collar : 0;

  let best: ParsedNwcSheet | undefined;
  if (input.xlsxModel) {
    for (const s of input.xlsxModel.sheets) {
      const candidate = extractSheetNwc(s, options?.currency);
      if (!best || candidate.score > best.score) best = candidate;
    }
  } else if (input.pdfDoc) {
    best = extractPdfNwc(input.pdfDoc, options?.currency);
  }

  const baseMetrics: NwcPegTrueUpMetrics = {
    currency: (options?.currency || best?.currency || "USD").toUpperCase(),
    daysBasis,
    collarAmount: collar,
    nwcScore: 0,
    nwcGrade: "N/A",
  };

  if (!best || best.explicitNwcSignals < 1 || best.score < 3) {
    return {
      engine: "Crossfoot NWC Peg, CCC & Closing Purchase Price True-Up Engine",
      version: CROSSFOOT_VERSION,
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      metrics: baseMetrics,
      periods: [],
      debtLikeItems: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No Institutional Net Working Capital (NWC) Peg, Cash Conversion Cycle, or Closing Purchase Price True-Up schedule detected."],
    };
  }

  const ccy = baseMetrics.currency;
  const checks: NwcAuditCheck[] = [];
  const warnings: string[] = [];
  let seq = 1;
  const nextId = () => `NWC-${seq++}`;

  const scaleRef = Math.max(
    Math.abs(best.statedOperatingCa?.val ?? 0),
    Math.abs(best.statedUnadjustedNwc?.val ?? 0),
    Math.abs(best.statedAdjustedNwc?.val ?? 0),
    Math.abs(best.targetPeg?.val ?? 0),
    Math.abs(best.headlineEv?.val ?? 0),
    Math.abs(best.revenue?.val ?? 0),
    1,
  );
  const moneyTol =
    options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? Math.max(options.materiality, 1e-6)
      : Math.max(scaleRef * 0.0025, 1); // 0.25% or $1 rounding tolerance
  const daysTol = 0.35; // 0.35 day rounding tolerance
  const pctTol = 0.25; // 0.25 pp rounding tolerance

  // 0. Fail-Closed Formula Error Scan
  if (best.errorRefs.length > 0) {
    const uniq = best.errorRefs.slice(0, 12);
    checks.push({
      id: nextId(),
      kind: "NWC_EVAL_ERROR",
      sheetName: best.sheetName,
      category: "Formula Integrity",
      title: `Spreadsheet Formula Errors Detected on NWC Schedule (${best.errorRefs.length})`,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Fail-closed gate: ${uniq.map((e) => `${e.ref.sheet}!${e.ref.address} (${e.code})`).join(", ")}.`,
      refs: uniq.map((e) => e.ref),
    });
  }

  // 1. Cash-Free, Debt-Free Operating Current Assets & Liabilities Footing
  const caParts: Array<{ val: number; ref: NwcCellRef }> = [];
  for (const a of best.arItems) caParts.push({ val: a.val, ref: a.ref });
  for (const inv of best.inventoryItems) caParts.push({ val: inv.val, ref: inv.ref });
  for (const p of best.prepaidsOtherCa ?? []) caParts.push({ val: p.val, ref: p.ref });
  const totalArVal = best.arItems.length > 0 ? best.arItems.reduce((a, b) => a + b.val, 0) : undefined;
  const totalInvVal = best.inventoryItems.length > 0 ? best.inventoryItems.reduce((a, b) => a + b.val, 0) : undefined;

  const computedOpCa = caParts.length > 0 ? caParts.reduce((a, b) => a + b.val, 0) : undefined;
  const effectiveOpCa = best.statedOperatingCa?.val ?? computedOpCa;
  baseMetrics.operatingCurrentAssets = effectiveOpCa;

  if (best.cashInAssetsWarning && Math.abs(best.cashInAssetsWarning.val) > moneyTol) {
    checks.push({
      id: nextId(),
      kind: "NWC_CFDF_FOOTING",
      sheetName: best.sheetName,
      category: "Cash-Free / Debt-Free",
      title: "Cash Included Inside Working Capital Assets Section",
      expectedValue: 0,
      actualValue: best.cashInAssetsWarning.val,
      variance: best.cashInAssetsWarning.val,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Cash & Cash Equivalents (${formatNwcMoney(best.cashInAssetsWarning.val, ccy)}) appears inside Operating Current Assets; Cash-Free Debt-Free (CFDF) NWC must exclude cash.`,
      refs: [best.cashInAssetsWarning.ref],
    });
  }

  if (computedOpCa !== undefined && best.statedOperatingCa) {
    const diff = best.statedOperatingCa.val - computedOpCa;
    const ok = Math.abs(diff) <= moneyTol;
    checks.push({
      id: nextId(),
      kind: "NWC_CFDF_FOOTING",
      sheetName: best.sheetName,
      category: "Cash-Free / Debt-Free",
      title: "Operating Current Assets Footing (ex-Cash)",
      expectedValue: computedOpCa,
      actualValue: best.statedOperatingCa.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Sum of Operating CA components (${formatNwcMoney(computedOpCa, ccy)}) vs Stated Operating Current Assets (${formatNwcMoney(best.statedOperatingCa.val, ccy)}); variance ${formatNwcMoney(diff, ccy)}.`,
      refs: [...caParts.map((p) => p.ref), best.statedOperatingCa.ref],
    });
  }

  const clParts: Array<{ val: number; ref: NwcCellRef }> = [];
  if (best.ap) clParts.push(best.ap);
  for (const a of best.accruedExpenses ?? []) clParts.push({ val: a.val, ref: a.ref });
  if (best.deferredRevenue) clParts.push(best.deferredRevenue);
  for (const o of best.otherOperatingCl ?? []) clParts.push({ val: o.val, ref: o.ref });

  const computedOpCl = clParts.length > 0 ? clParts.reduce((a, b) => a + b.val, 0) : undefined;
  const effectiveOpCl = best.statedOperatingCl?.val ?? computedOpCl;
  baseMetrics.operatingCurrentLiabilities = effectiveOpCl;

  if (best.debtInLiabWarning && Math.abs(best.debtInLiabWarning.val) > moneyTol) {
    checks.push({
      id: nextId(),
      kind: "NWC_CFDF_FOOTING",
      sheetName: best.sheetName,
      category: "Cash-Free / Debt-Free",
      title: "Short-Term Debt / Revolver Included Inside Working Capital Liabilities",
      expectedValue: 0,
      actualValue: best.debtInLiabWarning.val,
      variance: best.debtInLiabWarning.val,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Short-Term Debt / Revolver (${formatNwcMoney(best.debtInLiabWarning.val, ccy)}) appears inside Operating Current Liabilities; CFDF NWC must exclude funded indebtedness.`,
      refs: [best.debtInLiabWarning.ref],
    });
  }

  if (computedOpCl !== undefined && best.statedOperatingCl) {
    const diff = best.statedOperatingCl.val - computedOpCl;
    const ok = Math.abs(diff) <= moneyTol;
    checks.push({
      id: nextId(),
      kind: "NWC_CFDF_FOOTING",
      sheetName: best.sheetName,
      category: "Cash-Free / Debt-Free",
      title: "Operating Current Liabilities Footing (ex-Debt)",
      expectedValue: computedOpCl,
      actualValue: best.statedOperatingCl.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Sum of Operating CL components (${formatNwcMoney(computedOpCl, ccy)}) vs Stated Operating Current Liabilities (${formatNwcMoney(best.statedOperatingCl.val, ccy)}); variance ${formatNwcMoney(diff, ccy)}.`,
      refs: [...clParts.map((p) => p.ref), best.statedOperatingCl.ref],
    });
  }

  // Unadjusted NWC = Operating CA - |Operating CL| (RT122-03: handles negative/outflow liability signs cleanly!)
  const opClMag = effectiveOpCl !== undefined ? Math.abs(effectiveOpCl) : undefined;
  const computedUnadjNwc = effectiveOpCa !== undefined && opClMag !== undefined ? effectiveOpCa - opClMag : undefined;
  const effectiveUnadjNwc = best.statedUnadjustedNwc?.val ?? computedUnadjNwc;
  baseMetrics.unadjustedNwc = effectiveUnadjNwc;

  if (computedUnadjNwc !== undefined && best.statedUnadjustedNwc) {
    const diff = best.statedUnadjustedNwc.val - computedUnadjNwc;
    const ok = Math.abs(diff) <= moneyTol;
    checks.push({
      id: nextId(),
      kind: "NWC_CFDF_FOOTING",
      sheetName: best.sheetName,
      category: "Cash-Free / Debt-Free",
      title: "Net Working Capital Identity (Operating CA − Operating CL)",
      expectedValue: computedUnadjNwc,
      actualValue: best.statedUnadjustedNwc.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Operating CA (${formatNwcMoney(effectiveOpCa!, ccy)}) − Operating CL (${formatNwcMoney(opClMag!, ccy)}) = ${formatNwcMoney(computedUnadjNwc, ccy)} vs Stated NWC ${formatNwcMoney(best.statedUnadjustedNwc.val, ccy)}.`,
      refs: [
        ...(best.statedOperatingCa ? [best.statedOperatingCa.ref] : caParts.map((p) => p.ref)),
        ...(best.statedOperatingCl ? [best.statedOperatingCl.ref] : clParts.map((p) => p.ref)),
        best.statedUnadjustedNwc.ref,
      ],
    });
  }

  // 2. QoE / FDD NWC Normalization Bridge
  const sumNormItems =
    best.normalizationAdjustments.length > 0
      ? best.normalizationAdjustments.reduce((a, b) => a + b.val, 0)
      : undefined;
  const effectiveNorm = best.statedTotalNormalization?.val ?? sumNormItems;
  baseMetrics.normalizationAdjustments = effectiveNorm;

  if (sumNormItems !== undefined && best.statedTotalNormalization) {
    const diff = best.statedTotalNormalization.val - sumNormItems;
    const ok = Math.abs(diff) <= moneyTol;
    checks.push({
      id: nextId(),
      kind: "NWC_NORMALIZATION_BRIDGE",
      sheetName: best.sheetName,
      category: "QoE Normalization",
      title: "QoE Normalization Adjustments Footing",
      expectedValue: sumNormItems,
      actualValue: best.statedTotalNormalization.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Sum of normalization lines (${formatNwcMoney(sumNormItems, ccy)}) vs Stated Total Normalization Adjustments (${formatNwcMoney(best.statedTotalNormalization.val, ccy)}).`,
      refs: [...best.normalizationAdjustments.map((n) => n.ref), best.statedTotalNormalization.ref],
    });
  }

  if (effectiveUnadjNwc !== undefined && effectiveNorm !== undefined && best.statedAdjustedNwc) {
    const expectedAdj = effectiveUnadjNwc + effectiveNorm;
    const diff = best.statedAdjustedNwc.val - expectedAdj;
    const ok = Math.abs(diff) <= moneyTol;
    checks.push({
      id: nextId(),
      kind: "NWC_NORMALIZATION_BRIDGE",
      sheetName: best.sheetName,
      category: "QoE Normalization",
      title: "Adjusted NWC Bridge (Unadjusted NWC + Normalization Adjustments)",
      expectedValue: expectedAdj,
      actualValue: best.statedAdjustedNwc.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `${formatNwcMoney(effectiveUnadjNwc, ccy)} + ${formatNwcMoney(effectiveNorm, ccy)} = ${formatNwcMoney(expectedAdj, ccy)} vs Stated Adjusted NWC ${formatNwcMoney(best.statedAdjustedNwc.val, ccy)}.`,
      refs: [
        ...(best.statedUnadjustedNwc ? [best.statedUnadjustedNwc.ref] : []),
        ...(best.statedTotalNormalization ? [best.statedTotalNormalization.ref] : best.normalizationAdjustments.map((n) => n.ref)),
        best.statedAdjustedNwc.ref,
      ],
    });
  }

  const effectiveAdjNwc = best.statedAdjustedNwc?.val ?? (effectiveUnadjNwc !== undefined ? effectiveUnadjNwc + (effectiveNorm ?? 0) : undefined);
  baseMetrics.adjustedNwc = effectiveAdjNwc;

  // 3. Trailing NWC Peg & Seasonality Swing Proof
  const effectiveTargetPeg = options?.targetPeg !== undefined ? options.targetPeg : best.targetPeg?.val;
  baseMetrics.targetNwcPeg = effectiveTargetPeg;

  if (best.periodPoints.length >= 2) {
    const vals = best.periodPoints.map((p) => p.nwc);
    const meanPeg = vals.reduce((a, b) => a + b, 0) / vals.length;
    const peak = Math.max(...vals);
    const trough = Math.min(...vals);
    const swing = peak - trough;
    const denom = Math.max(Math.abs(effectiveTargetPeg ?? meanPeg), 1);
    const swingPct = (swing / denom) * 100;

    baseMetrics.computedTrailingPeg = meanPeg;
    baseMetrics.seasonalityPeak = peak;
    baseMetrics.seasonalityTrough = trough;
    baseMetrics.seasonalitySwing = swing;
    baseMetrics.seasonalitySwingPct = swingPct;

    if (effectiveTargetPeg !== undefined) {
      const diff = effectiveTargetPeg - meanPeg;
      const ok = Math.abs(diff) <= moneyTol;
      checks.push({
        id: nextId(),
        kind: "NWC_PEG_SEASONALITY",
        sheetName: best.sheetName,
        category: "NWC Peg & Seasonality",
        title: `Trailing ${best.periodPoints.length}-Period Average NWC Peg Reconciliation`,
        expectedValue: meanPeg,
        actualValue: effectiveTargetPeg,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${best.periodPoints.length}-period trailing average NWC (${formatNwcMoney(meanPeg, ccy)}) vs Stated Target Peg (${formatNwcMoney(effectiveTargetPeg, ccy)}); variance ${formatNwcMoney(diff, ccy)}.`,
        refs: best.targetPeg ? [best.targetPeg.ref] : [],
      });
    }

    if (swingPct > 35) {
      checks.push({
        id: nextId(),
        kind: "NWC_PEG_SEASONALITY",
        sheetName: best.sheetName,
        category: "NWC Peg & Seasonality",
        title: `High Intra-Year NWC Seasonality Swing (${swingPct.toFixed(1)}% of Peg)`,
        expectedValue: 35,
        actualValue: swingPct,
        variance: swingPct - 35,
        unit: "PCT",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `Peak NWC (${formatNwcMoney(peak, ccy)}) − Trough NWC (${formatNwcMoney(trough, ccy)}) = ${formatNwcMoney(swing, ccy)} (${swingPct.toFixed(1)}% of Peg) — evaluate seasonal closing peg or revolver liquidity cushion.`,
        refs: best.targetPeg ? [best.targetPeg.ref] : [],
      });
    }
  }

  // 4. Closing Purchase Price True-Up & EV-to-Equity Bridge
  const effectiveClosingNwc = best.closingNwc?.val ?? effectiveAdjNwc;
  baseMetrics.closingNwc = effectiveClosingNwc;

  let computedClosingAdj: number | undefined;
  if (effectiveClosingNwc !== undefined && effectiveTargetPeg !== undefined) {
    const rawDiff = effectiveClosingNwc - effectiveTargetPeg;
    computedClosingAdj = Math.abs(rawDiff) <= collar ? 0 : rawDiff;
    baseMetrics.closingNwcAdjustment = computedClosingAdj;
    baseMetrics.statedClosingAdjustment = best.statedClosingAdj?.val;

    if (best.statedClosingAdj) {
      const diff = best.statedClosingAdj.val - computedClosingAdj;
      const ok = Math.abs(diff) <= moneyTol;
      checks.push({
        id: nextId(),
        kind: "NWC_CLOSING_TRUEUP",
        sheetName: best.sheetName,
        category: "Closing True-Up",
        title: collar > 0 ? `Closing NWC Purchase Price Adjustment (±${formatNwcMoney(collar, ccy)} Collar)` : "Closing NWC Purchase Price Adjustment (Closing NWC − Peg)",
        expectedValue: computedClosingAdj,
        actualValue: best.statedClosingAdj.val,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Closing NWC (${formatNwcMoney(effectiveClosingNwc, ccy)}) − Target Peg (${formatNwcMoney(effectiveTargetPeg, ccy)}) = ${formatNwcMoney(computedClosingAdj, ccy)} vs Stated Adjustment ${formatNwcMoney(best.statedClosingAdj.val, ccy)}.`,
        refs: [
          ...(best.closingNwc ? [best.closingNwc.ref] : best.statedAdjustedNwc ? [best.statedAdjustedNwc.ref] : []),
          ...(best.targetPeg ? [best.targetPeg.ref] : []),
          best.statedClosingAdj.ref,
        ],
      });
    }
  }

  // 5. Debt-Like Items Footing (RT122-18: preserve signed offsets; normalize uniform negative outflow convention cleanly!)
  const sumDebtLikeRaw = best.debtLikeItems.length > 0 ? best.debtLikeItems.reduce((a, b) => a + b.amount, 0) : undefined;
  const statedDlRaw = best.statedTotalDebtLike?.val;
  const statedDlMag = statedDlRaw !== undefined ? Math.abs(statedDlRaw) : undefined;
  const sumDebtLikeMag =
    sumDebtLikeRaw !== undefined
      ? statedDlRaw !== undefined && statedDlRaw < 0 && sumDebtLikeRaw < 0
        ? Math.abs(sumDebtLikeRaw)
        : statedDlRaw !== undefined && statedDlRaw >= 0 && sumDebtLikeRaw < 0 && best.debtLikeItems.every((d) => d.amount <= 0)
          ? Math.abs(sumDebtLikeRaw)
          : sumDebtLikeRaw
      : undefined;
  const effectiveDebtLike = statedDlMag ?? (sumDebtLikeMag !== undefined ? Math.abs(sumDebtLikeMag) : undefined);
  baseMetrics.totalDebtLikeItems = effectiveDebtLike;

  if (sumDebtLikeMag !== undefined && best.statedTotalDebtLike && statedDlMag !== undefined) {
    const diff = statedDlMag - sumDebtLikeMag;
    const ok = Math.abs(diff) <= moneyTol;
    checks.push({
      id: nextId(),
      kind: "NWC_DEBT_LIKE_ITEMS",
      sheetName: best.sheetName,
      category: "Debt-Like Items",
      title: "Debt-Like Items Schedule Footing",
      expectedValue: sumDebtLikeMag,
      actualValue: statedDlMag,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Sum of ${best.debtLikeItems.length} debt-like items (${formatNwcMoney(sumDebtLikeMag, ccy)}) vs Stated Total Debt-Like Items (${formatNwcMoney(statedDlMag, ccy)}).`,
      refs: [...best.debtLikeItems.filter((d) => d.ref).map((d) => d.ref!), best.statedTotalDebtLike.ref],
    });
  }

  // EV-to-Equity Closing Purchase Price Reconciliation
  baseMetrics.headlineEv = best.headlineEv?.val;
  baseMetrics.closingCash = best.closingCash?.val;
  baseMetrics.closingDebt = best.closingDebt?.val;
  baseMetrics.transactionExpenses = best.transactionExpenses?.val;
  baseMetrics.statedClosingEquityPrice = best.statedClosingEquityPrice?.val;

  if (best.headlineEv && best.statedClosingEquityPrice) {
    const adjForBridge = computedClosingAdj ?? best.statedClosingAdj?.val ?? 0;
    const impliedEq =
      best.headlineEv.val +
      (best.closingCash?.val ?? 0) -
      (best.closingDebt?.val ?? 0) -
      (effectiveDebtLike ?? 0) -
      (best.transactionExpenses?.val ?? 0) +
      adjForBridge;
    baseMetrics.impliedClosingEquityPrice = impliedEq;
    const diff = best.statedClosingEquityPrice.val - impliedEq;
    const ok = Math.abs(diff) <= moneyTol;
    checks.push({
      id: nextId(),
      kind: "NWC_CLOSING_TRUEUP",
      sheetName: best.sheetName,
      category: "Closing True-Up",
      title: "Adjusted Closing Equity Purchase Price Bridge (EV + Cash − Debt − Debt-Like − TxExp + NWC Adj)",
      expectedValue: impliedEq,
      actualValue: best.statedClosingEquityPrice.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `EV (${formatNwcMoney(best.headlineEv.val, ccy)}) + Cash (${formatNwcMoney(best.closingCash?.val ?? 0, ccy)}) − Debt (${formatNwcMoney(best.closingDebt?.val ?? 0, ccy)}) − Debt-Like (${formatNwcMoney(effectiveDebtLike ?? 0, ccy)}) − TxExp (${formatNwcMoney(best.transactionExpenses?.val ?? 0, ccy)}) + NWC Adj (${formatNwcMoney(adjForBridge, ccy)}) = ${formatNwcMoney(impliedEq, ccy)} vs Stated ${formatNwcMoney(best.statedClosingEquityPrice.val, ccy)}.`,
      refs: [
        best.headlineEv.ref,
        ...(best.closingCash ? [best.closingCash.ref] : []),
        ...(best.closingDebt ? [best.closingDebt.ref] : []),
        ...(best.statedTotalDebtLike ? [best.statedTotalDebtLike.ref] : []),
        ...(best.transactionExpenses ? [best.transactionExpenses.ref] : []),
        ...(best.statedClosingAdj ? [best.statedClosingAdj.ref] : []),
        best.statedClosingEquityPrice.ref,
      ],
    });

    if (effectiveDebtLike !== undefined && best.headlineEv.val > 0 && effectiveDebtLike / best.headlineEv.val > 0.1) {
      const dlPct = (effectiveDebtLike / best.headlineEv.val) * 100;
      checks.push({
        id: nextId(),
        kind: "NWC_DEBT_LIKE_ITEMS",
        sheetName: best.sheetName,
        category: "Debt-Like Items",
        title: `Elevated Debt-Like Items Concentration (${dlPct.toFixed(1)}% of Headline EV)`,
        expectedValue: 10,
        actualValue: dlPct,
        variance: dlPct - 10,
        unit: "PCT",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `Debt-Like Items (${formatNwcMoney(effectiveDebtLike, ccy)}) exceed 10% of Headline EV (${formatNwcMoney(best.headlineEv.val, ccy)}) — verify SPA definitions and no NWC double-count.`,
        refs: [best.headlineEv.ref, ...(best.statedTotalDebtLike ? [best.statedTotalDebtLike.ref] : [])],
      });
    }
  }

  // 6. Cash Conversion Cycle (DSO / DIO / DPO / CCC) & NWC % Revenue Proofs
  baseMetrics.revenue = best.revenue?.val;
  baseMetrics.cogs = best.cogs?.val;
  baseMetrics.accountsReceivable = totalArVal;
  baseMetrics.inventory = totalInvVal;
  baseMetrics.accountsPayable = best.ap ? Math.abs(best.ap.val) : undefined;
  baseMetrics.deferredRevenue = best.deferredRevenue ? Math.abs(best.deferredRevenue.val) : undefined;
  baseMetrics.reportedDsoDays = best.reportedDso?.val;
  baseMetrics.reportedDioDays = best.reportedDio?.val;
  baseMetrics.reportedDpoDays = best.reportedDpo?.val;
  baseMetrics.reportedCccDays = best.reportedCcc?.val;
  baseMetrics.reportedNwcPctOfRevenue = best.reportedNwcPctRev?.val;

  const computedDso = totalArVal !== undefined && best.revenue && best.revenue.val > 0 ? (totalArVal / best.revenue.val) * daysBasis : undefined;
  const computedDio = totalInvVal !== undefined && best.cogs && best.cogs.val > 0 ? (totalInvVal / best.cogs.val) * daysBasis : undefined;
  const computedDpo = best.ap && best.cogs && best.cogs.val > 0 ? (Math.abs(best.ap.val) / best.cogs.val) * daysBasis : undefined;
  baseMetrics.computedDsoDays = computedDso;
  baseMetrics.computedDioDays = computedDio;
  baseMetrics.computedDpoDays = computedDpo;

  if (computedDso !== undefined && best.reportedDso) {
    const diff = best.reportedDso.val - computedDso;
    const ok = Math.abs(diff) <= daysTol;
    checks.push({
      id: nextId(),
      kind: "NWC_CCC_EFFICIENCY",
      sheetName: best.sheetName,
      category: "Cash Conversion Cycle",
      title: `Days Sales Outstanding (DSO = AR ÷ Revenue × ${daysBasis})`,
      expectedValue: computedDso,
      actualValue: best.reportedDso.val,
      variance: diff,
      unit: "DAYS",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Computed DSO = ${computedDso.toFixed(1)}d vs Reported ${best.reportedDso.val.toFixed(1)}d (var ${diff >= 0 ? "+" : ""}${diff.toFixed(1)}d).`,
      refs: [...best.arItems.map((a) => a.ref), best.revenue!.ref, best.reportedDso.ref],
    });
  }

  if (computedDio !== undefined && best.reportedDio) {
    const diff = best.reportedDio.val - computedDio;
    const ok = Math.abs(diff) <= daysTol;
    checks.push({
      id: nextId(),
      kind: "NWC_CCC_EFFICIENCY",
      sheetName: best.sheetName,
      category: "Cash Conversion Cycle",
      title: `Days Inventory Outstanding (DIO = Inventory ÷ COGS × ${daysBasis})`,
      expectedValue: computedDio,
      actualValue: best.reportedDio.val,
      variance: diff,
      unit: "DAYS",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Computed DIO = ${computedDio.toFixed(1)}d vs Reported ${best.reportedDio.val.toFixed(1)}d (var ${diff >= 0 ? "+" : ""}${diff.toFixed(1)}d).`,
      refs: [...best.inventoryItems.map((i) => i.ref), best.cogs!.ref, best.reportedDio.ref],
    });
  }

  if (computedDpo !== undefined && best.reportedDpo) {
    const diff = best.reportedDpo.val - computedDpo;
    const ok = Math.abs(diff) <= daysTol;
    checks.push({
      id: nextId(),
      kind: "NWC_CCC_EFFICIENCY",
      sheetName: best.sheetName,
      category: "Cash Conversion Cycle",
      title: `Days Payables Outstanding (DPO = AP ÷ COGS × ${daysBasis})`,
      expectedValue: computedDpo,
      actualValue: best.reportedDpo.val,
      variance: diff,
      unit: "DAYS",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Computed DPO = ${computedDpo.toFixed(1)}d vs Reported ${best.reportedDpo.val.toFixed(1)}d (var ${diff >= 0 ? "+" : ""}${diff.toFixed(1)}d).`,
      refs: [best.ap!.ref, best.cogs!.ref, best.reportedDpo.ref],
    });
  }

  const effDso = computedDso ?? best.reportedDso?.val;
  const effDio = computedDio ?? best.reportedDio?.val ?? 0;
  const effDpo = computedDpo ?? best.reportedDpo?.val;
  if (effDso !== undefined && effDpo !== undefined) {
    const computedCcc = effDso + effDio - effDpo;
    baseMetrics.computedCccDays = computedCcc;
    if (best.reportedCcc) {
      const diff = best.reportedCcc.val - computedCcc;
      const ok = Math.abs(diff) <= daysTol;
      checks.push({
        id: nextId(),
        kind: "NWC_CCC_EFFICIENCY",
        sheetName: best.sheetName,
        category: "Cash Conversion Cycle",
        title: "Cash Conversion Cycle Proof (CCC = DSO + DIO − DPO)",
        expectedValue: computedCcc,
        actualValue: best.reportedCcc.val,
        variance: diff,
        unit: "DAYS",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${effDso.toFixed(1)}d + ${effDio.toFixed(1)}d − ${effDpo.toFixed(1)}d = ${computedCcc.toFixed(1)}d vs Reported CCC ${best.reportedCcc.val.toFixed(1)}d.`,
        refs: [
          ...(best.reportedDso ? [best.reportedDso.ref] : []),
          ...(best.reportedDio ? [best.reportedDio.ref] : []),
          ...(best.reportedDpo ? [best.reportedDpo.ref] : []),
          best.reportedCcc.ref,
        ],
      });
    }
  }

  const nwcForRev = effectiveAdjNwc ?? effectiveUnadjNwc;
  if (nwcForRev !== undefined && best.revenue && best.revenue.val > 0) {
    const nwcPct = (nwcForRev / best.revenue.val) * 100;
    baseMetrics.nwcPctOfRevenue = nwcPct;
    if (best.reportedNwcPctRev) {
      const diff = best.reportedNwcPctRev.val - nwcPct;
      const ok = Math.abs(diff) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "NWC_CCC_EFFICIENCY",
        sheetName: best.sheetName,
        category: "Cash Conversion Cycle",
        title: "Net Working Capital % of Revenue Proof",
        expectedValue: nwcPct,
        actualValue: best.reportedNwcPctRev.val,
        variance: diff,
        unit: "PCT",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Computed NWC / Revenue = ${nwcPct.toFixed(2)}% vs Reported ${best.reportedNwcPctRev.val.toFixed(2)}% (var ${diff >= 0 ? "+" : ""}${diff.toFixed(2)} pp).`,
        refs: [
          ...(best.statedAdjustedNwc ? [best.statedAdjustedNwc.ref] : best.statedUnadjustedNwc ? [best.statedUnadjustedNwc.ref] : []),
          best.revenue.ref,
          best.reportedNwcPctRev.ref,
        ],
      });
    }
  }

  // 7. Window-Dressing & Quality Watches
  if (best.historicalDpoSeries.length >= 2 && best.reportedDpo) {
    const histAvgDpo = best.historicalDpoSeries.reduce((a, b) => a + b, 0) / best.historicalDpoSeries.length;
    const spike = best.reportedDpo.val - histAvgDpo;
    if (spike > 15) {
      checks.push({
        id: nextId(),
        kind: "NWC_WINDOW_DRESSING",
        sheetName: best.sheetName,
        category: "Window-Dressing Risk",
        title: `AP Stretching Watch (Closing DPO +${spike.toFixed(1)}d Above Historical Avg)`,
        expectedValue: histAvgDpo,
        actualValue: best.reportedDpo.val,
        variance: spike,
        unit: "DAYS",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `Closing DPO (${best.reportedDpo.val.toFixed(1)}d) exceeds historical average (${histAvgDpo.toFixed(1)}d) by +${spike.toFixed(1)} days — inspect vendor aging for pre-close payables stretching.`,
        refs: [best.reportedDpo.ref],
      });
    }
  }

  if (best.historicalDsoSeries.length >= 2 && best.reportedDso) {
    const histAvgDso = best.historicalDsoSeries.reduce((a, b) => a + b, 0) / best.historicalDsoSeries.length;
    const spike = best.reportedDso.val - histAvgDso;
    if (spike > 15) {
      checks.push({
        id: nextId(),
        kind: "NWC_WINDOW_DRESSING",
        sheetName: best.sheetName,
        category: "Window-Dressing Risk",
        title: `AR Channel-Stuffing / Aging Watch (Closing DSO +${spike.toFixed(1)}d Above Historical Avg)`,
        expectedValue: histAvgDso,
        actualValue: best.reportedDso.val,
        variance: spike,
        unit: "DAYS",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `Closing DSO (${best.reportedDso.val.toFixed(1)}d) exceeds historical average (${histAvgDso.toFixed(1)}d) by +${spike.toFixed(1)} days — review >90-day receivables aging and bad debt reserves.`,
        refs: [best.reportedDso.ref],
      });
    }
  }

  // RT122-24: Support shortfall watch for BOTH positive pegs and negative-peg SaaS/retail models!
  if (effectiveClosingNwc !== undefined && effectiveTargetPeg !== undefined && effectiveTargetPeg !== 0) {
    const shortfallPct = ((effectiveTargetPeg - effectiveClosingNwc) / Math.abs(effectiveTargetPeg)) * 100;
    if (shortfallPct > 15) {
      checks.push({
        id: nextId(),
        kind: "NWC_WINDOW_DRESSING",
        sheetName: best.sheetName,
        category: "Window-Dressing Risk",
        title: `Material Closing NWC Shortfall (${shortfallPct.toFixed(1)}% Below Target Peg)`,
        expectedValue: effectiveTargetPeg,
        actualValue: effectiveClosingNwc,
        variance: effectiveClosingNwc - effectiveTargetPeg,
        unit: "MONEY",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `Closing NWC (${formatNwcMoney(effectiveClosingNwc, ccy)}) is ${shortfallPct.toFixed(1)}% below Target Peg (${formatNwcMoney(effectiveTargetPeg, ccy)}) — verify pre-close cash sweep / working capital drain.`,
        refs: [...(best.closingNwc ? [best.closingNwc.ref] : []), ...(best.targetPeg ? [best.targetPeg.ref] : [])],
      });
    }
  }

  if (nwcForRev !== undefined && nwcForRev < 0 && best.deferredRevenue && Math.abs(best.deferredRevenue.val) > 0) {
    checks.push({
      id: nextId(),
      kind: "NWC_DEBT_LIKE_ITEMS",
      sheetName: best.sheetName,
      category: "Debt-Like Items",
      title: "Negative Working Capital / Deferred Revenue Debt-Like Scrutiny Watch",
      expectedValue: 0,
      actualValue: nwcForRev,
      variance: nwcForRev,
      unit: "MONEY",
      currency: ccy,
      status: "WARNING",
      severity: "AMBER",
      detail: `Negative NWC (${formatNwcMoney(nwcForRev, ccy)}) driven by Deferred Revenue (${formatNwcMoney(best.deferredRevenue.val, ccy)}) — confirm whether SPA treats cost-to-fulfill deferred revenue as a debt-like item vs negative peg.`,
      refs: [best.deferredRevenue.ref],
    });
  }

  if (checks.length === 0) {
    return {
      engine: "Crossfoot NWC Peg, CCC & Closing Purchase Price True-Up Engine",
      version: CROSSFOOT_VERSION,
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      metrics: baseMetrics,
      periods: best.periodPoints,
      debtLikeItems: best.debtLikeItems,
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No Institutional Net Working Capital (NWC) Peg, Cash Conversion Cycle, or Closing Purchase Price True-Up checks could be proven."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: NwcPegTrueUpReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  const rawScore = Math.max(0, Math.min(100, Math.round(100 - failCount * 22 - warningCount * 7)));
  const nwcGrade: NwcPegTrueUpMetrics["nwcGrade"] =
    rawScore >= 97 ? "A+" : rawScore >= 90 ? "A" : rawScore >= 80 ? "B" : rawScore >= 70 ? "C" : rawScore >= 60 ? "D" : "F";
  baseMetrics.nwcScore = rawScore;
  baseMetrics.nwcGrade = nwcGrade;

  return {
    engine: "Crossfoot NWC Peg, CCC & Closing Purchase Price True-Up Engine",
    version: CROSSFOOT_VERSION,
    sourceName,
    evaluatedAtIso,
    overallStatus,
    metrics: baseMetrics,
    periods: best.periodPoints,
    debtLikeItems: best.debtLikeItems,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

export function renderNwcPegTrueUpMarkdown(
  report: NwcPegTrueUpReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency;
  const lines: string[] = [];
  lines.push("# Crossfoot Institutional Net Working Capital (NWC) Peg & Closing True-Up Audit Memo");
  lines.push("");
  lines.push(`- **Target / Deal:** ${escMd(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period / Closing Date:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy || engagement?.reviewer) {
    lines.push(`- **Prepared By / Reviewer:** ${escMd(engagement?.preparedBy ?? "—")} / ${escMd(engagement?.reviewer ?? "—")}`);
  }
  lines.push(`- **NWC Audit Score:** **${m.nwcScore}/100 (Grade ${m.nwcGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`);
  lines.push(
    `- **Key Peg & CCC Metrics:** Target Peg ${m.targetNwcPeg !== undefined ? formatNwcMoney(m.targetNwcPeg, ccy) : "—"} · Closing NWC ${m.closingNwc !== undefined ? formatNwcMoney(m.closingNwc, ccy) : "—"} · Closing Adjustment ${m.closingNwcAdjustment !== undefined ? `${m.closingNwcAdjustment >= 0 ? "+" : ""}${formatNwcMoney(m.closingNwcAdjustment, ccy)}` : "—"} · CCC ${m.computedCccDays !== undefined ? `${m.computedCccDays.toFixed(1)}d` : "—"}`,
  );
  lines.push("");

  if (report.checks.length > 0) {
    lines.push("## NWC Peg, Cash Conversion Cycle & Closing True-Up Checks");
    lines.push("| ID | Category | Check | Expected | Actual | Variance | Status | Detail |");
    lines.push("| --- | --- | --- | ---: | ---: | ---: | :---: | --- |");
    const fmt = (v: number | undefined, u: NwcAuditCheck["unit"], c: string, isVar: boolean) => {
      if (v === undefined || !Number.isFinite(v)) return "—";
      const sgn = isVar && v > 0 ? "+" : "";
      if (u === "PCT") return isVar ? `${sgn}${v.toFixed(2)} pp` : `${v.toFixed(2)}%`;
      if (u === "DAYS") return `${sgn}${v.toFixed(1)}d`;
      return `${sgn}${formatNwcMoney(v, c)}`;
    };
    for (const c of report.checks) {
      lines.push(
        `| ${escMd(c.id)} | ${escMd(c.category)} | ${escMd(c.title)} | ${escMd(fmt(c.expectedValue, c.unit, c.currency, false))} | ${escMd(fmt(c.actualValue, c.unit, c.currency, false))} | ${escMd(fmt(c.variance, c.unit, c.currency, true))} | **${c.status === "WARNING" ? "WATCH" : c.status}** | ${escMd(c.detail)} |`,
      );
    }
    lines.push("");
  }

  if (report.periods.length > 0) {
    lines.push("## Historical Trailing NWC Peg Series");
    lines.push("| Period | Net Working Capital |");
    lines.push("| --- | ---: |");
    for (const p of report.periods) {
      lines.push(`| ${escMd(p.periodLabel)} | ${escMd(formatNwcMoney(p.nwc, ccy))} |`);
    }
    lines.push("");
  }

  if (report.debtLikeItems.length > 0) {
    lines.push("## Debt-Like Items Schedule");
    lines.push("| Debt-Like Item | Amount |");
    lines.push("| --- | ---: |");
    for (const d of report.debtLikeItems) {
      lines.push(`| ${escMd(d.label)} | ${escMd(formatNwcMoney(d.amount, ccy))} |`);
    }
    lines.push("");
  }

  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic NWC Peg, CCC & Closing Purchase Price True-Up verifier)._`);
  return lines.join("\n");
}
