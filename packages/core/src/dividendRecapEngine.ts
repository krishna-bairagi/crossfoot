/**
 * Crossfoot v13.7.0 — Enterprise Platform Super-Engine #15:
 * Institutional Dividend Recapitalization, HoldCo PIK Toggle & Sponsor Cash-Out Refinancing Audit Engine
 *
 * Deterministic, zero-upload verification of PE / Leveraged Finance Dividend Recap models:
 *  1. Sources & Uses Balance Proof (New OpCo Debt + HoldCo PIK + Cash Used === Sponsor Dividend + Refinanced Debt + Call Premium + Fees)
 *  2. Sponsor Cash-Out Realized DPI, Cash-Out % of Equity & Residual Sponsor Equity Value Proof
 *  3. Pro Forma OpCo / Consolidated Gross & Net Leverage + Cash & Total Interest Coverage Proofs
 *  4. Multi-Period HoldCo PIK Toggle Accrual & Compounding Roll-Forward Proof
 *  5. §548 / UFCA Fraudulent Conveyance Solvency Cushion & Restricted Payments (RP) Basket Capacity Proof
 *  6. Fail-Closed Formula Error Gate, Multi-Sheet Complementary Merging & Native PDF Table Parity
 */

import { detectRowScaleOverride, parseFinancialNumber } from "./decimal.ts";
import {
  CROSSFOOT_VERSION,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export interface DivRecapCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type DivRecapCheckKind =
  | "DR_EVAL_ERROR"
  | "DR_SOURCES_USES"
  | "DR_SPONSOR_RETURNS"
  | "DR_LEVERAGE_COVERAGE"
  | "DR_PIK_SCHEDULE"
  | "DR_SOLVENCY_RP";

export interface DivRecapAuditCheck {
  id: string;
  kind: DivRecapCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "YEARS";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: DivRecapCellRef[];
}

export interface DivRecapPikPeriod {
  periodLabel: string;
  col: number;
  openingBalance?: number;
  pikInterest?: number;
  endingBalance?: number;
  pikRatePct?: number;
}

export interface DivRecapMetrics {
  currency: string;
  sponsorDividend?: number;
  priorDividends?: number;
  originalSponsorEquity?: number;
  realizedDpiX?: number;
  cashOutPctOfEquity?: number;
  newOpcoDebt?: number;
  holdcoPikNotes?: number;
  revolverDraw?: number;
  existingDebtRefinanced?: number;
  refinancingFees?: number;
  callPremium?: number;
  cashUsed?: number;
  totalSources?: number;
  totalUses?: number;
  ltmEbitda?: number;
  enterpriseValue?: number;
  preRecapGrossLeverageX?: number;
  pfOpcoDebt?: number;
  pfTotalDebt?: number;
  pfCash?: number;
  pfNetDebt?: number;
  pfOpcoLeverageX?: number;
  pfGrossLeverageX?: number;
  pfNetLeverageX?: number;
  leverageStepUpX?: number;
  pfCashInterest?: number;
  pfPikInterestYr1?: number;
  pfCashInterestCovX?: number;
  pfTotalInterestCovX?: number;
  pikRatePct?: number;
  pikTenorYears?: number;
  endingPikBalance?: number;
  solvencySurplus?: number;
  equityCushionPct?: number;
  rpBasketCapacity?: number;
  rpBasketHeadroom?: number;
  maxLeverageThresholdX: number;
  minCashCovThresholdX: number;
  divRecapScore: number;
  divRecapGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface DividendRecapInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface DividendRecapOptions {
  maxLeverageX?: number;
  minCashCoverageX?: number;
  materiality?: number;
  currency?: string;
}

export interface DividendRecapReport {
  engine: string;
  version: string;
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: DivRecapMetrics;
  pikSchedule: DivRecapPikPeriod[];
  checks: DivRecapAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

const CCY_SYMBOLS: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  JPY: "¥",
  CNY: "¥",
  RMB: "¥",
  CAD: "C$",
  AUD: "A$",
  CHF: "CHF ",
  INR: "₹",
  KRW: "₩",
  SEK: "SEK ",
  NOK: "NOK ",
  DKK: "DKK ",
  HKD: "HK$",
  SGD: "S$",
  ZAR: "R",
  BRL: "R$",
  MXN: "MX$",
  TWD: "NT$",
  PLN: "PLN ",
  AED: "AED ",
  SAR: "SAR ",
};

export function formatDivRecapMoney(val: number, currency = "USD"): string {
  if (!Number.isFinite(val)) return "—";
  const sym = CCY_SYMBOLS[currency.toUpperCase()] ?? `${currency.toUpperCase()} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function cleanText(s: string): string {
  return s.replace(/[\u00A0\u2009\u202F\u200B\uFEFF]/g, " ").replace(/\s+/g, " ").trim();
}

function escMd(s: string): string {
  return s
    .replace(/[\u202A-\u202E\u2066-\u2069\u200E\u200F]/g, "")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/\[/g, "\\[")
    .replace(/\]/g, "\\]")
    .replace(/\r?\n/g, " ")
    .trim();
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
  const s = cleanText(text);
  // RT127-13: Detect explicit non-USD dollar prefixes (C$, A$, HK$, S$, NZ$, MX$, NT$) and ISO codes BEFORE generic "$"!
  if (/(?:^|[\s(])C\$(?![A-Za-z0-9])/i.test(s)) return "CAD";
  if (/(?:^|[\s(])A\$(?![A-Za-z0-9])/i.test(s)) return "AUD";
  if (/(?:^|[\s(])HK\$(?![A-Za-z0-9])/i.test(s)) return "HKD";
  if (/(?:^|[\s(])S\$(?![A-Za-z0-9])/i.test(s)) return "SGD";
  if (/(?:^|[\s(])NZ\$(?![A-Za-z0-9])/i.test(s)) return "NZD";
  if (/(?:^|[\s(])MX\$(?![A-Za-z0-9])/i.test(s)) return "MXN";
  if (/(?:^|[\s(])NT\$(?![A-Za-z0-9])/i.test(s)) return "TWD";
  if (/(?:^|[\s(])R\$(?![A-Za-z0-9])/i.test(s)) return "BRL";
  const m = s.match(/\b(USD|EUR|GBP|JPY|CAD|AUD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|RMB|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\b/i);
  if (m) return m[1]!.toUpperCase();
  if (/€/.test(s)) return "EUR";
  if (/£/.test(s)) return "GBP";
  if (/¥/.test(s)) return "JPY";
  if (/₹/.test(s)) return "INR";
  if (/₩/.test(s)) return "KRW";
  if (/US\$|\$/i.test(s)) return "USD";
  return undefined;
}

function detectBannerMoneyScale(text: string): number {
  const s = cleanText(text)
    .replace(/\bshares?\s*\(\s*in\s+(?:thousands?|millions?|billions?)\s*\)/gi, "")
    .toLowerCase();
  // RT127-04: Require currency marker or explicit "bn"/"billions" word so tranche "(B)" NEVER triggers 1e9!
  if (/\b(?:in\s+)?billions?\b|\(\s*(?:us\$|c\$|a\$|[$€£¥₹₩]|usd|eur|gbp)\s*(?:bn|b)\s*\)|\(\s*bn\s*\)/i.test(s)) return 1e9;
  if (/\b(?:in\s+)?millions?\b|\(\s*(?:us\$|c\$|a\$|[$€£¥₹₩]|usd|eur|gbp)?\s*(?:mm|mn)\s*\)|\(\s*(?:us\$|c\$|a\$|[$€£¥₹₩]|usd|eur|gbp)\s*m\s*\)/i.test(s)) return 1e6;
  if (/\b(?:in\s+)?thousands?\b|\(\s*(?:us\$|c\$|a\$|[$€£¥₹₩]|usd|eur|gbp)?\s*000s?\s*\)|\(\s*(?:us\$|c\$|a\$|[$€£¥₹₩]|usd|eur|gbp)\s*k\s*\)/i.test(s)) return 1e3;
  return 1;
}

function isErrorCode(v: unknown): string | undefined {
  if (typeof v !== "string") return undefined;
  const s = v.trim().toUpperCase();
  if (/^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA)$/.test(s)) return s;
  return undefined;
}

function parseDrCell(
  cell: XlsxCellModel | undefined,
  kind: "MONEY" | "PCT" | "MULTIPLE" | "YEARS",
  moneyScale: number,
  sheetLocale: "AUTO" | "US" | "EU",
  sheetPctDecimalMode: boolean,
  rowLabel = "",
  disableRowScale = false,
): number | undefined {
  if (!cell) return undefined;
  const rawVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (rawVal === undefined || rawVal === null || typeof rawVal === "boolean") return undefined;

  // RT127-05 & RT127-25: Keep sheet moneyScale for bare "($)" labels (matching decimal.ts!), only overriding on explicit row scale or "($ actual)" / detectRowScaleOverride!
  let effScale = moneyScale;
  if (kind === "MONEY" && rowLabel && !disableRowScale) {
    const rowScale = detectBannerMoneyScale(rowLabel);
    if (rowScale !== 1) {
      effScale = rowScale;
    } else if (/\(\s*(?:actual|exact)\s*(?:us\$|[$€£¥₹₩]|usd|eur|gbp)?\s*\)|\(\s*(?:us\$|[$€£¥₹₩]|usd|eur|gbp)\s*(?:actual|exact)\s*\)/i.test(rowLabel)) {
      effScale = 1;
    } else if (detectRowScaleOverride(rowLabel) === 1n && /\bper\s+share\b/i.test(rowLabel)) {
      effScale = 1;
    }
  }

  if (typeof rawVal === "number") {
    if (!Number.isFinite(rawVal)) return undefined;
    if (kind === "PCT") {
      const fmt = (cell.numFmt ?? "").toLowerCase();
      if (cell.isPercentFmt || fmt.includes("%")) return rawVal * 100;
      if (sheetPctDecimalMode && Math.abs(rawVal) <= 2.5 && rawVal !== 0) return rawVal * 100;
      return rawVal;
    }
    if (kind === "MULTIPLE" || kind === "YEARS") return rawVal;
    return rawVal * effScale;
  }

  if (typeof rawVal === "string") {
    if (isErrorCode(rawVal)) return undefined;
    const s = cleanText(rawVal);
    if (!s || /^[-–—]+$/.test(s)) return undefined;
    let inner = s;
    const hadPercent = /%\s*\)?$/.test(inner);
    if (hadPercent) {
      if (kind !== "PCT") return undefined;
      inner = inner.replace(/%(?=\s*\)?$)/, "").trim();
    }
    const hadMultiple = /[x×]\s*\)?$/i.test(inner);
    if (hadMultiple) {
      if (kind !== "MULTIPLE") return undefined;
      inner = inner.replace(/[x×](?=\s*\)?$)/i, "").trim();
    }
    const hadYears = /\b(?:yrs?|years?)\b\s*\)?$/i.test(inner);
    if (hadYears) {
      if (kind !== "YEARS") return undefined;
      inner = inner.replace(/\b(?:yrs?|years?)\b(?=\s*\)?$)/i, "").trim();
    }

    const ccyPrefixRe =
      /^(?:US\$|C\$|A\$|NZ\$|HK\$|S\$|R\$|MX\$|NT\$|CHF|EUR|GBP|USD|JPY|CAD|AUD|SEK|NOK|DKK|INR|KRW|PLN|AED|SAR|CNY|RMB|ZAR|[$€£¥₹₩])\s*/i;
    let neg = false;
    let hadCcy = false;
    if (inner.startsWith("-") || inner.startsWith("−")) {
      neg = !neg;
      inner = inner.slice(1).trim();
    } else if (inner.startsWith("+")) {
      inner = inner.slice(1).trim();
    }
    if (ccyPrefixRe.test(inner)) {
      hadCcy = true;
      inner = inner.replace(ccyPrefixRe, "").trim();
    }
    if (/^\(.*\)$/.test(inner)) {
      neg = !neg;
      inner = inner.slice(1, -1).trim();
    }
    if (inner.startsWith("-") || inner.startsWith("−")) {
      neg = !neg;
      inner = inner.slice(1).trim();
    } else if (inner.startsWith("+")) {
      inner = inner.slice(1).trim();
    }
    if (ccyPrefixRe.test(inner)) {
      hadCcy = true;
      inner = inner.replace(ccyPrefixRe, "").trim();
    }
    if (hadCcy && kind !== "MONEY") return undefined;

    let suffixMult = 1;
    let hadExplicitSuffix = false;
    const sufMatch = inner.match(/(BN|MM|MN|[BMK])$/i);
    if (sufMatch && kind === "MONEY") {
      const suf = sufMatch[1]!.toUpperCase();
      inner = inner.slice(0, inner.length - suf.length).trim();
      hadExplicitSuffix = true;
      if (suf === "B" || suf === "BN") suffixMult = 1e9;
      else if (suf === "M" || suf === "MM" || suf === "MN") suffixMult = 1e6;
      else if (suf === "K") suffixMult = 1e3;
    }

    const pfn = parseFinancialNumber(inner, { locale: sheetLocale, bannerScale: 1n, allowYearLikeNumber: true });
    if (!pfn) return undefined;
    const parsed = Number(pfn.valueMicro) / 1_000_000;
    if (!Number.isFinite(parsed)) return undefined;
    const signed = neg ? -Math.abs(parsed) : parsed;

    if (kind === "PCT") {
      if (hadPercent) return signed;
      if (sheetPctDecimalMode && Math.abs(signed) <= 2.5 && signed !== 0) return signed * 100;
      return signed;
    }
    if (kind === "MULTIPLE" || kind === "YEARS") return signed;
    return signed * (hadExplicitSuffix ? suffixMult : effScale);
  }

  return undefined;
}

interface DrScalarPoint {
  val: number;
  ref: DivRecapCellRef;
}

interface DrSeriesPoint {
  col: number;
  periodLabel: string;
  val: number;
  ref: DivRecapCellRef;
}

interface ParsedDrSheet {
  sheetName: string;
  currency: string;
  moneyScale: number;
  score: number;
  explicitDrSignals: number;
  hasCoreDrAnchor: boolean;
  errorRefs: Array<{ ref: DivRecapCellRef; code: string }>;
  periodCols: Array<{ col: number; label: string }>;
  // Multi-period HoldCo PIK Accrual Schedule
  pikOpenSeries: Map<number, DrSeriesPoint>;
  pikInterestSeries: Map<number, DrSeriesPoint>;
  pikEndSeries: Map<number, DrSeriesPoint>;
  pikRateSeries: Map<number, DrSeriesPoint>;
  // Sources & Uses
  newOpcoDebt?: DrScalarPoint;
  holdcoPikNotes?: DrScalarPoint;
  revolverDraw?: DrScalarPoint;
  cashUsed?: DrScalarPoint;
  totalSourcesReported?: DrScalarPoint;
  sponsorDividend?: DrScalarPoint;
  existingDebtRefinanced?: DrScalarPoint;
  callPremium?: DrScalarPoint;
  refinancingFees?: DrScalarPoint;
  totalUsesReported?: DrScalarPoint;
  // Sponsor Returns
  originalSponsorEquity?: DrScalarPoint;
  priorDividends?: DrScalarPoint;
  realizedDpiReported?: DrScalarPoint;
  cashOutPctReported?: DrScalarPoint;
  // Pro Forma Capitalization, Leverage & Coverage
  ltmEbitda?: DrScalarPoint;
  enterpriseValue?: DrScalarPoint;
  preRecapDebt?: DrScalarPoint;
  preRecapGrossLeverageReported?: DrScalarPoint;
  rolloverOpcoDebt?: DrScalarPoint;
  pfOpcoDebtReported?: DrScalarPoint;
  pfTotalDebtReported?: DrScalarPoint;
  pfCash?: DrScalarPoint;
  pfNetDebtReported?: DrScalarPoint;
  pfOpcoLeverageReported?: DrScalarPoint;
  pfGrossLeverageReported?: DrScalarPoint;
  pfNetLeverageReported?: DrScalarPoint;
  pfCashInterest?: DrScalarPoint;
  pfPikInterestYr1?: DrScalarPoint;
  pfCashInterestCovReported?: DrScalarPoint;
  pfTotalInterestCovReported?: DrScalarPoint;
  // PIK Scalar Parameters
  pikRatePct?: DrScalarPoint;
  pikTenorYears?: DrScalarPoint;
  pikMaturityBalanceReported?: DrScalarPoint;
  // Solvency & Restricted Payments Basket
  solvencySurplusReported?: DrScalarPoint;
  rpBasketCapacity?: DrScalarPoint;
}

function extractSheetDivRecap(
  sheet: XlsxSheetModel,
  forcedCurrency?: string,
  opts?: { disableBannerScale?: boolean; sourceKind?: "xlsx" | "pdf" },
): ParsedDrSheet {
  const sourceKind = opts?.sourceKind ?? "xlsx";
  const byRow = new Map<number, Map<number, XlsxCellModel>>();
  let maxRow = 0;
  let maxCol = 0;
  let euEvidence = 0;
  let usEvidence = 0;
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    let rm = byRow.get(cell.row);
    if (!rm) {
      rm = new Map();
      byRow.set(cell.row, rm);
    }
    rm.set(cell.col, cell);
    const rv = cell.evaluatedValue ?? cell.cachedValue;
    if (typeof rv === "string") {
      if (/\d\.\d{3},\d{1,3}\b|\b\d+,\d{1,3}\s*[%x×]/i.test(rv)) euEvidence++;
      else if (/\d,\d{3}\.\d{1,3}\b|\b\d+\.\d{1,3}\s*[%x×]/i.test(rv)) usEvidence++;
    }
  }
  const sheetLocale: "AUTO" | "US" | "EU" = euEvidence > 0 && euEvidence >= usEvidence ? "EU" : usEvidence > 0 ? "US" : "AUTO";

  // Infer sheet-wide percentage storage mode across label cols 1..2
  let pctDecVotes = 0;
  let pctWholeVotes = 0;
  for (let r = 1; r <= maxRow; r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    let lblCol = 1;
    let lbl = "";
    for (let c = 1; c <= Math.min(maxCol, 2); c++) {
      const cv = rm.get(c)?.evaluatedValue ?? rm.get(c)?.cachedValue;
      if (typeof cv === "string" && cleanText(cv).length > 0 && !/^[\d$€£¥₹₩().,%\-+]+$/.test(cleanText(cv))) {
        lblCol = c;
        lbl = cleanText(cv).toLowerCase();
        break;
      }
    }
    // RT127-06: Only vote on explicit percent/rate/coupon rows — NEVER on monetary PIK Notes / Equity Cushion / Interest rows!
    if (/\b(?:notes?|balance|debt|interest(?!\s*rate)|dividend|cushion|surplus|ebitda|value|fees?|premium)\b/.test(lbl)) continue;
    if (!/(?:%|\bpct\b|\brate\b|\bcoupon\b|cash[\s-]*out\s*(?:%|pct))/.test(lbl)) continue;
    for (const [col, cell] of rm.entries()) {
      if (col <= lblCol) continue;
      const rv = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof rv === "number" && Number.isFinite(rv) && rv !== 0) {
        if (cell.isPercentFmt || (cell.numFmt ?? "").includes("%")) pctDecVotes += 3;
        else if (Math.abs(rv) > 2.5 && Math.abs(rv) <= 100) pctWholeVotes += 2;
        else if (Math.abs(rv) > 0 && Math.abs(rv) <= 1.0) pctDecVotes += 1;
      }
    }
  }
  const sheetPctDecimalMode = pctWholeVotes > 0 && pctDecVotes === 0 ? false : pctDecVotes >= pctWholeVotes;

  // RT127-04: Collect banner scale text ONLY from title/header rows BEFORE the first numeric data row (so row-3 tranche labels never hijack banner scale)!
  let bannerText = sheet.name + " ";
  let scaleBannerText = sheet.name + " ";
  let hitDataRow = false;
  for (let r = 1; r <= Math.min(maxRow, 5); r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    let rowHasNumber = false;
    for (const [col, c] of rm.entries()) {
      if (col > 1 && typeof (c.evaluatedValue ?? c.cachedValue) === "number") {
        rowHasNumber = true;
        break;
      }
    }
    if (rowHasNumber) hitDataRow = true;
    for (const c of rm.values()) {
      const v = c.evaluatedValue ?? c.cachedValue;
      if (typeof v === "string") {
        bannerText += v + " ";
        if (!hitDataRow) scaleBannerText += v + " ";
      }
    }
  }
  const currency = (forcedCurrency || detectCurrencyFromText(scaleBannerText) || detectCurrencyFromText(bannerText) || "USD").toUpperCase();
  const disableRowScale = Boolean(opts?.disableBannerScale);
  const moneyScale = disableRowScale ? 1 : detectBannerMoneyScale(scaleBannerText);

  // Detect columns whose header is "Year" / "Vintage" / "Maturity Year" so readScalar skips them (RT127-19)!
  const skipScalarCols = new Set<number>();
  for (let r = 1; r <= Math.min(maxRow, 4); r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    for (const [col, cell] of rm.entries()) {
      if (col === 1) continue;
      const v = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof v === "string" && /^(?:year|yr|vintage|maturity\s*year|close\s*year)$/i.test(cleanText(v))) {
        skipScalarCols.add(col);
      }
    }
  }

  const periodHdrRe =
    /^(?:(?:yr|year|y|period|p)\s*\d{1,2}|fy\s*(?:20)?\d{2}[aepf]?|20\d{2}[aepf]?|q[1-4](?:\s*'?\d{2,4})?|(?:[12]h|h[12]|sa)\s*'?\d{1,4})$/i;
  let periodHeaderRow: number | undefined;
  const periodCols: Array<{ col: number; label: string }> = [];
  for (let r = 1; r <= maxRow; r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    const found: Array<{ col: number; label: string }> = [];
    for (const [col, cell] of [...rm.entries()].sort((a, b) => a[0] - b[0])) {
      if (col === 1) continue;
      const v = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof v !== "string" && typeof v !== "number") continue;
      const txt = cleanText(String(v));
      if (!txt || /\b(?:total|sum|avg|average|min|max|notes?)\b/i.test(txt)) continue;
      if (periodHdrRe.test(txt)) found.push({ col, label: txt });
    }
    if (found.length >= 2) {
      periodHeaderRow = r;
      periodCols.push(...found);
      break;
    }
  }

  const out: ParsedDrSheet = {
    sheetName: sheet.name,
    currency,
    moneyScale,
    score: 0,
    explicitDrSignals: 0,
    hasCoreDrAnchor: false,
    errorRefs: [],
    periodCols,
    pikOpenSeries: new Map(),
    pikInterestSeries: new Map(),
    pikEndSeries: new Map(),
    pikRateSeries: new Map(),
  };

  // Fail-closed error scan
  for (let r = 1; r <= maxRow; r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    const c1 = rm.get(1)?.evaluatedValue ?? rm.get(1)?.cachedValue;
    const rowLbl = typeof c1 === "string" ? cleanText(c1) : "";
    for (const [col, cell] of rm.entries()) {
      const code =
        isErrorCode(cell.evaluatedValue) ||
        isErrorCode(cell.cachedValue) ||
        (cell.staleCheckStatus === "EVAL_ERROR" || cell.rawType === "error" ? "EVAL_ERROR" : undefined);
      if (code) {
        out.errorRefs.push({
          ref: { sheet: sheet.name, address: `${colToLetters(col)}${r}`, label: rowLbl, sourceKind },
          code,
        });
      }
    }
  }

  let domainSignals = 0;
  let explicitDrSignals = 0;
  if (
    /\b(?:dividend\s*recap(?:italization)?|holdco\s*pik|pik\s*toggle|sponsor\s*(?:cash[\s-]*out|dividend)|special\s*dividend\s*recap|restricted\s*payments?\s*basket)\b/i.test(
      bannerText,
    )
  ) {
    domainSignals += 3;
    explicitDrSignals += 2;
    out.hasCoreDrAnchor = true;
  }

  const readSeries = (
    r: number,
    rm: Map<number, XlsxCellModel>,
    label: string,
    kind: "MONEY" | "PCT",
    target: Map<number, DrSeriesPoint>,
  ) => {
    const colsToScan = periodCols.length > 0 ? periodCols : [{ col: 2, label: "Year 1" }];
    for (const pc of colsToScan) {
      if (target.has(pc.col)) continue;
      const val = parseDrCell(rm.get(pc.col), kind, moneyScale, sheetLocale, sheetPctDecimalMode, label, disableRowScale);
      if (val !== undefined) {
        target.set(pc.col, {
          col: pc.col,
          periodLabel: pc.label,
          val,
          ref: { sheet: sheet.name, address: `${colToLetters(pc.col)}${r}`, label, sourceKind },
        });
      }
    }
  };

  const readScalar = (
    r: number,
    rm: Map<number, XlsxCellModel>,
    label: string,
    kind: "MONEY" | "PCT" | "MULTIPLE" | "YEARS",
    startCol = 2,
  ): DrScalarPoint | undefined => {
    let fallbackYearVal: DrScalarPoint | undefined;
    for (let c = startCol; c <= maxCol; c++) {
      if (skipScalarCols.has(c)) continue;
      const cell = rm.get(c);
      const val = parseDrCell(cell, kind, moneyScale, sheetLocale, sheetPctDecimalMode, label, disableRowScale);
      if (val !== undefined) {
        const pt: DrScalarPoint = { val, ref: { sheet: sheet.name, address: `${colToLetters(c)}${r}`, label, sourceKind } };
        // RT127-19: If a scaled sheet has a bare integer 1900..2099 in col B and another numeric value in col C+, skip the year column!
        const rv = cell?.evaluatedValue ?? cell?.cachedValue;
        const looksLikeYear =
          kind === "MONEY" &&
          moneyScale >= 1e3 &&
          typeof rv === "number" &&
          Number.isInteger(rv) &&
          rv >= 1900 &&
          rv <= 2099;
        if (looksLikeYear && !fallbackYearVal) {
          fallbackYearVal = pt;
          continue;
        }
        return pt;
      }
    }
    return fallbackYearVal;
  };

  for (let r = 1; r <= maxRow; r++) {
    if (periodHeaderRow !== undefined && r === periodHeaderRow) continue;
    const rm = byRow.get(r);
    if (!rm) continue;
    let label = "";
    let labelCol = 1;
    for (let c = 1; c <= Math.min(maxCol, 2); c++) {
      const v = rm.get(c)?.evaluatedValue ?? rm.get(c)?.cachedValue;
      if (typeof v === "string" && !isErrorCode(v) && cleanText(v).length > 0 && !/^[\d$€£¥₹₩().,%\-+]+$/.test(cleanText(v))) {
        label = cleanText(v);
        labelCol = c;
        break;
      }
    }
    if (!label) continue;
    const low = label.toLowerCase();
    const scStart = labelCol + 1;

    // 1. Multi-period HoldCo PIK Schedule rows
    if (/\b(?:opening|beginning)\s*(?:holdco\s*)?pik(?:\s*(?:notes?|debt|balance))?\b/i.test(low)) {
      readSeries(r, rm, label, "MONEY", out.pikOpenSeries);
      if (out.pikOpenSeries.size > 0) {
        domainSignals += 3;
        explicitDrSignals += 2;
        out.hasCoreDrAnchor = true;
      }
    } else if (/\b(?:ending|closing)\s*(?:holdco\s*)?pik(?:\s*(?:notes?|debt|balance))?\b/i.test(low)) {
      if (periodCols.length >= 2) {
        readSeries(r, rm, label, "MONEY", out.pikEndSeries);
        if (out.pikEndSeries.size > 0) {
          domainSignals += 2;
          explicitDrSignals += 1;
          out.hasCoreDrAnchor = true;
        }
      } else {
        const v = readScalar(r, rm, label, "MONEY", scStart);
        if (v && !out.pikMaturityBalanceReported) {
          out.pikMaturityBalanceReported = v;
          domainSignals += 2;
          explicitDrSignals += 2;
          out.hasCoreDrAnchor = true;
        }
      }
    } else if (/\b(?:pik\s*balance\s*at\s*maturity|maturity\s*pik\s*balance|accreted\s*pik\s*balance)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.pikMaturityBalanceReported) {
        out.pikMaturityBalanceReported = v;
        domainSignals += 2;
        explicitDrSignals += 2;
        out.hasCoreDrAnchor = true;
      }
    } else if (/\b(?:accrued\s*pik\s*interest|pik\s*interest\s*accrual|holdco\s*pik\s*interest|pik\s*interest)\b/i.test(low) && !/\b(?:rate|%|pct|coverage)\b/i.test(low)) {
      if (periodCols.length >= 2 && /\b(?:accrued|accrual|schedule)\b/i.test(low)) {
        readSeries(r, rm, label, "MONEY", out.pikInterestSeries);
      } else {
        if (periodCols.length >= 2) {
          readSeries(r, rm, label, "MONEY", out.pikInterestSeries);
        }
        const v = readScalar(r, rm, label, "MONEY", scStart);
        if (v && !out.pfPikInterestYr1) out.pfPikInterestYr1 = v;
      }
      domainSignals += 2;
      explicitDrSignals += 1;
      out.hasCoreDrAnchor = true;
    } else if (/\b(?:holdco\s*pik\s*(?:coupon|interest\s*)?rate|pik\s*toggle\s*(?:coupon|rate)|pik\s*(?:coupon|interest\s*rate))\b/i.test(low)) {
      if (periodCols.length >= 2) readSeries(r, rm, label, "PCT", out.pikRateSeries);
      const v = readScalar(r, rm, label, "PCT", scStart);
      if (v && !out.pikRatePct) {
        out.pikRatePct = v;
        domainSignals += 2;
        explicitDrSignals += 2;
        out.hasCoreDrAnchor = true;
      }
    } else if (/\b(?:pik\s*(?:tenor|maturity|term)|holdco\s*pik\s*(?:tenor|term))\b/i.test(low)) {
      const v = readScalar(r, rm, label, "YEARS", scStart);
      if (v && !out.pikTenorYears) out.pikTenorYears = v;
    }
    // 2. Sources & Uses (RT127-19: allow parenthetical rate descriptions like "(8.5% Fixed Interest)" on debt tranche labels!)
    else if (
      /\b(?:new\s*(?:opco\s*)?(?:term\s*loan|senior\s*debt|first\s*lien|credit\s*facility|opco\s*debt)|incremental\s*term\s*loan|recap\s*term\s*loan)\b/i.test(low) &&
      !/\b(?:interest\s*(?:expense|coverage|rate|paid|accrual)|accrued\s*interest|leverage|\/)\b/i.test(low)
    ) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.newOpcoDebt) {
        out.newOpcoDebt = v;
        domainSignals += 2;
        explicitDrSignals += 1;
      }
    } else if (
      /\b(?:(?:new\s*)?holdco\s*pik(?:\s*(?:toggle\s*)?(?:notes?|debt|facility))?|pik\s*toggle\s*notes?)\b/i.test(low) &&
      !/\b(?:interest\s*(?:expense|coverage|rate|paid|accrual)|accrued\s*interest|opening|ending|maturity|tenor|leverage)\b/i.test(low)
    ) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.holdcoPikNotes) {
        out.holdcoPikNotes = v;
        domainSignals += 3;
        explicitDrSignals += 2;
        out.hasCoreDrAnchor = true;
      }
    } else if (/\b(?:revolver\s*draw|rcf\s*draw)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.revolverDraw) out.revolverDraw = v;
    } else if (/\b(?:balance\s*sheet\s*cash(?:\s*used)?|excess\s*cash\s*used|cash\s*from\s*balance\s*sheet)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.cashUsed) out.cashUsed = v;
    } else if (/\b(?:total\s*sources(?:\s*of\s*funds)?)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.totalSourcesReported) out.totalSourcesReported = v;
    } else if (/\b(?:sponsor\s*(?:cash\s*)?dividend|special\s*(?:cash\s*)?dividend|recap\s*dividend|dividend\s*to\s*sponsor|cash[\s-]*out\s*dividend)\b/i.test(low) && !/\b(?:%|pct|prior|cumulative|dpi|moic)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.sponsorDividend) {
        out.sponsorDividend = v;
        domainSignals += 4;
        explicitDrSignals += 3;
        out.hasCoreDrAnchor = true;
      }
    } else if (/\b(?:existing\s*debt\s*refinanced|refinance\s*existing\s*debt|repay(?:ment\s*of)?\s*existing\s*debt|debt\s*repaid)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.existingDebtRefinanced) {
        out.existingDebtRefinanced = v;
        domainSignals += 2;
      }
    } else if (/\b(?:call\s*premium|make[\s-]*whole\s*premium|prepayment\s*penalty|breakage\s*(?:cost|fee))\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.callPremium) out.callPremium = v;
    } else if (/\b(?:financing\s*(?:&|and)?\s*(?:advisory\s*)?fees?|transaction\s*(?:&|and)?\s*financing\s*fees?|refinancing\s*fees?|oid\s*(?:&|and)?\s*fees?)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.refinancingFees) out.refinancingFees = v;
    } else if (/\b(?:total\s*uses(?:\s*of\s*funds)?)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.totalUsesReported) out.totalUsesReported = v;
    }
    // 3. Sponsor Cash-Out Returns
    else if (/\b(?:original\s*sponsor\s*equity|initial\s*sponsor\s*equity|sponsor\s*equity\s*invested|sponsor\s*cost\s*basis)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.originalSponsorEquity) {
        out.originalSponsorEquity = v;
        domainSignals += 2;
        explicitDrSignals += 1;
      }
    } else if (/\b(?:prior\s*(?:sponsor\s*)?dividends?|cumulative\s*prior\s*distributions?)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.priorDividends) out.priorDividends = v;
    } else if (/\b(?:realized\s*dpi|sponsor\s*dpi|cash[\s-]*out\s*moic|realized\s*cash[\s-]*out\s*multiple)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.realizedDpiReported) {
        out.realizedDpiReported = v;
        domainSignals += 2;
        explicitDrSignals += 2;
        out.hasCoreDrAnchor = true;
      }
    } else if (/\b(?:cash[\s-]*out\s*(?:%|pct)(?:\s*of\s*(?:original\s*)?equity)?|equity\s*de[\s-]*risked\s*%)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "PCT", scStart);
      if (v && !out.cashOutPctReported) out.cashOutPctReported = v;
    }
    // 4. Pro Forma Leverage, Interest Coverage, Solvency & RP Basket
    else if (/\b(?:ltm\s*(?:adj\.?\s*|adjusted\s*)?ebitda|pro\s*forma\s*(?:adj\.?\s*)?ebitda|run[\s-]*rate\s*ebitda)\b/i.test(low) && !/\b(?:margin|%|pct|multiple|\/)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.ltmEbitda) out.ltmEbitda = v;
    } else if (/\b(?:enterprise\s*value|fair\s*market\s*(?:enterprise\s*)?value|implied\s*ev|solvency\s*ev)\b/i.test(low) && !/\b(?:\/|multiple|ebitda)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.enterpriseValue) out.enterpriseValue = v;
    } else if (/\b(?:pre[\s-]*recap\s*(?:total\s*)?debt|existing\s*total\s*debt)\b/i.test(low) && !/\b(?:leverage|\/|x|refinanced)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.preRecapDebt) out.preRecapDebt = v;
    } else if (/\b(?:pre[\s-]*recap\s*(?:gross\s*)?leverage|pre[\s-]*recap\s*debt\s*\/\s*ebitda)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.preRecapGrossLeverageReported) out.preRecapGrossLeverageReported = v;
    } else if (/\b(?:rollover\s*(?:opco\s*)?debt|existing\s*debt\s*rolled)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.rolloverOpcoDebt) out.rolloverOpcoDebt = v;
    } else if (/\b(?:(?:pro\s*forma|pf)\s*opco\s*debt|total\s*opco\s*debt)\b/i.test(low) && !/\b(?:leverage|\/|x|interest)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.pfOpcoDebtReported) out.pfOpcoDebtReported = v;
    } else if (/\b(?:(?:pro\s*forma|pf)\s*(?:total|consolidated)\s*(?:gross\s*)?debt|consolidated\s*total\s*debt)\b/i.test(low) && !/\b(?:leverage|\/|x|net)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.pfTotalDebtReported) out.pfTotalDebtReported = v;
    } else if (/\b(?:(?:pro\s*forma|pf)\s*(?:unrestricted\s*)?cash(?:\s*balance)?|ending\s*cash\s*post[\s-]*recap)\b/i.test(low) && !/\b(?:interest|coverage|out|dividend|used|flow|sweep|ratio)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.pfCash) out.pfCash = v;
    } else if (/\b(?:(?:pro\s*forma|pf)\s*(?:consolidated\s*)?net\s*debt)\b/i.test(low) && !/\b(?:leverage|\/|x)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.pfNetDebtReported) out.pfNetDebtReported = v;
    } else if (/\b(?:(?:pro\s*forma|pf)\s*opco\s*(?:gross\s*)?leverage|opco\s*debt\s*\/\s*ebitda)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.pfOpcoLeverageReported) out.pfOpcoLeverageReported = v;
    } else if (/\b(?:(?:pro\s*forma|pf)\s*(?:consolidated\s*)?(?:total|gross)\s*leverage|(?:pro\s*forma|pf)\s*total\s*debt\s*\/\s*ebitda)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.pfGrossLeverageReported) out.pfGrossLeverageReported = v;
    } else if (/\b(?:(?:pro\s*forma|pf)\s*(?:consolidated\s*)?net\s*leverage|(?:pro\s*forma|pf)\s*net\s*debt\s*\/\s*ebitda)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.pfNetLeverageReported) out.pfNetLeverageReported = v;
    } else if (/\b(?:(?:pro\s*forma|pf)\s*cash\s*interest(?:\s*expense)?|opco\s*cash\s*interest)\b/i.test(low) && !/\b(?:coverage|ratio|rate|%|pct)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.pfCashInterest) out.pfCashInterest = v;
    } else if (/\b(?:(?:pro\s*forma|pf)\s*cash\s*interest\s*coverage|ebitda\s*\/\s*cash\s*interest)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.pfCashInterestCovReported) out.pfCashInterestCovReported = v;
    } else if (/\b(?:(?:pro\s*forma|pf)\s*total\s*interest\s*coverage|ebitda\s*\/\s*total\s*interest)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.pfTotalInterestCovReported) out.pfTotalInterestCovReported = v;
    } else if (/\b(?:post[\s-]*recap\s*equity\s*(?:value|cushion)|solvency\s*(?:surplus|cushion)|residual\s*sponsor\s*equity)\b/i.test(low) && !/\b(?:%|pct)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.solvencySurplusReported) {
        out.solvencySurplusReported = v;
        domainSignals += 2;
        explicitDrSignals += 1;
      }
    } else if (/\b(?:(?:available\s*)?restricted\s*payments?\s*(?:basket|capacity)|rp\s*basket(?:\s*capacity)?|builder\s*basket\s*capacity)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.rpBasketCapacity) {
        out.rpBasketCapacity = v;
        domainSignals += 3;
        explicitDrSignals += 2;
        out.hasCoreDrAnchor = true;
      }
    }
  }

  out.score = domainSignals;
  out.explicitDrSignals = explicitDrSignals;
  return out;
}

function mergeComplementaryDivRecapSheets(
  cands: ParsedDrSheet[],
  warningsOut: string[],
): ParsedDrSheet | undefined {
  const sorted = [...cands].sort((a, b) => b.score - a.score);
  if (sorted.length === 0 || sorted[0]!.score <= 0) return undefined;
  const primary = sorted[0]!;
  for (let i = 1; i < sorted.length; i++) {
    const sec = sorted[i]!;
    if (sec.score < 2 && !sec.hasCoreDrAnchor) continue;
    // RT127-15: Refuse to silently mix different currencies across sheets/tables!
    if (sec.currency !== primary.currency) {
      warningsOut.push(
        `Skipped merging secondary schedule "${sec.sheetName}" (${sec.currency}) into primary "${primary.sheetName}" (${primary.currency}) due to currency mismatch.`,
      );
      continue;
    }
    if (primary.pikOpenSeries.size === 0 && sec.pikOpenSeries.size > 0) {
      primary.periodCols = sec.periodCols;
      primary.pikOpenSeries = sec.pikOpenSeries;
      primary.pikInterestSeries = sec.pikInterestSeries;
      primary.pikEndSeries = sec.pikEndSeries;
      primary.pikRateSeries = sec.pikRateSeries;
    }
    const mergeFields = [
      "newOpcoDebt", "holdcoPikNotes", "revolverDraw", "cashUsed", "totalSourcesReported",
      "sponsorDividend", "existingDebtRefinanced", "callPremium", "refinancingFees", "totalUsesReported",
      "originalSponsorEquity", "priorDividends", "realizedDpiReported", "cashOutPctReported",
      "ltmEbitda", "enterpriseValue", "preRecapDebt", "preRecapGrossLeverageReported",
      "rolloverOpcoDebt", "pfOpcoDebtReported", "pfTotalDebtReported", "pfCash", "pfNetDebtReported",
      "pfOpcoLeverageReported", "pfGrossLeverageReported", "pfNetLeverageReported",
      "pfCashInterest", "pfPikInterestYr1", "pfCashInterestCovReported", "pfTotalInterestCovReported",
      "pikRatePct", "pikTenorYears", "pikMaturityBalanceReported", "solvencySurplusReported", "rpBasketCapacity",
    ] as const;
    for (const f of mergeFields) {
      if (!primary[f] && sec[f]) primary[f] = sec[f];
    }
    if (sec.errorRefs.length > 0) primary.errorRefs.push(...sec.errorRefs);
    if (sec.hasCoreDrAnchor) primary.hasCoreDrAnchor = true;
    primary.explicitDrSignals += sec.explicitDrSignals;
    primary.score += sec.score;
  }
  return primary;
}

function extractPdfDivRecap(
  pdfDoc: PdfExtractionResult,
  forcedCurrency: string | undefined,
  warningsOut: string[],
): ParsedDrSheet | undefined {
  const cands: ParsedDrSheet[] = [];
  for (const tbl of pdfDoc.tables) {
    const bannerText = `${tbl.title} ${tbl.bannerText ?? ""} ${tbl.headers.join(" ")}`;
    const currency = (forcedCurrency || detectCurrencyFromText(bannerText) || "USD").toUpperCase();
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
    const minCellCol = tbl.rows.reduce(
      (mn, row) => Math.min(mn, ...row.cells.map((c) => c.colIndex)),
      Number.POSITIVE_INFINITY,
    );
    const maxCellCol = tbl.rows.reduce((mx, row) => Math.max(mx, ...row.cells.map((c) => c.colIndex)), -1);
    const numDataCols = Number.isFinite(minCellCol) && maxCellCol >= minCellCol ? maxCellCol - minCellCol + 1 : 0;
    const firstHdr = (tbl.headers[0] ?? "").trim();
    const firstHdrIsPeriod = /^(?:(?:yr|year|y|period|p)\s*\d{1,2}|fy\s*(?:20)?\d{2}[aepf]?|20\d{2}[aepf]?)$/i.test(firstHdr);
    const firstHdrIsLabel =
      tbl.headers.length > 0 &&
      !firstHdrIsPeriod &&
      (/^(?:line\s*item|metric|item|description|label|account|category|particulars|caption|summary|tranche|source|use)$/i.test(firstHdr) ||
        /^[\($€£¥₹]/.test(firstHdr) ||
        (numDataCols > 0 && tbl.headers.length === numDataCols + 1));
    const toCellVal = (c: { parsed?: { valueMicro: bigint; isPercent?: boolean } | null; rawText?: string }): string | number => {
      if (c.parsed) {
        const valNum = Number(c.parsed.valueMicro) / 1_000_000;
        return c.parsed.isPercent ? `${valNum}%` : valNum;
      }
      return c.rawText ?? "";
    };
    const shift = minCellCol === 0 ? 2 : 1;
    if (firstHdrIsLabel) {
      tbl.headers.forEach((h, idx) => addCell(2, idx + 1, h));
    } else {
      addCell(2, 1, "Line Item");
      tbl.headers.forEach((h, idx) => addCell(2, idx + 2, h));
    }
    tbl.rows.forEach((row, rIdx) => {
      const rNum = rIdx + 3;
      addCell(rNum, 1, row.label);
      row.cells.forEach((c) => addCell(rNum, c.colIndex + shift, toCellVal(c)));
    });

    const synthSheet: XlsxSheetModel = {
      name: sheetName,
      hidden: false,
      rowCount: tbl.rows.length + 2,
      colCount: Math.max(2, tbl.headers.length + 2),
      cells,
      headersByCol: new Map(),
      labelsByRow: new Map(),
    };
    cands.push(extractSheetDivRecap(synthSheet, currency, { disableBannerScale: true, sourceKind: "pdf" }));
  }
  // RT127-20: Merge complementary multi-page PDF tables (e.g., Page 1 S&U + Page 2 RP Basket / PIK / Leverage)!
  return mergeComplementaryDivRecapSheets(cands, warningsOut);
}

export function runDividendRecapAudit(
  input: DividendRecapInput,
  options?: DividendRecapOptions,
): DividendRecapReport {
  const evaluatedAtIso = new Date().toISOString();
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "workbook";
  const maxLeverageThresholdX = options?.maxLeverageX ?? 6.5;
  const minCashCovThresholdX = options?.minCashCoverageX ?? 2.0;
  const warnings: string[] = [];

  let best: ParsedDrSheet | undefined;
  if (input.xlsxModel) {
    // RT127-14: Exclude hidden archive/draft worksheets (falling back to all sheets only if every sheet is hidden)!
    const visibleSheets = input.xlsxModel.sheets.filter((s) => !s.hidden);
    const activeSheets = visibleSheets.length > 0 ? visibleSheets : input.xlsxModel.sheets;
    const cands = activeSheets.map((s) => extractSheetDivRecap(s, options?.currency));
    best = mergeComplementaryDivRecapSheets(cands, warnings);
  }

  if ((!best || !best.hasCoreDrAnchor || best.explicitDrSignals < 2 || best.score < 3) && input.pdfDoc) {
    const pdfCand = extractPdfDivRecap(input.pdfDoc, options?.currency, warnings);
    if (pdfCand && pdfCand.hasCoreDrAnchor && pdfCand.explicitDrSignals >= 2 && pdfCand.score >= 3) {
      best = pdfCand;
    }
  }

  const baseMetrics: DivRecapMetrics = {
    currency: (options?.currency || best?.currency || "USD").toUpperCase(),
    maxLeverageThresholdX,
    minCashCovThresholdX,
    divRecapScore: 0,
    divRecapGrade: "N/A",
  };

  if (!best || !best.hasCoreDrAnchor || best.explicitDrSignals < 2 || best.score < 3) {
    return {
      engine: "Crossfoot Dividend Recapitalization, HoldCo PIK Toggle & Sponsor Cash-Out Audit Engine",
      version: CROSSFOOT_VERSION,
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      metrics: baseMetrics,
      pikSchedule: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No Institutional Dividend Recapitalization, HoldCo PIK Toggle, or Sponsor Cash-Out Refinancing schedule detected."],
    };
  }

  const ccy = baseMetrics.currency;
  const checks: DivRecapAuditCheck[] = [];
  let seq = 1;
  const nextId = () => `DR-${seq++}`;

  const localMoneyTol = (refVal: number) =>
    options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? Math.max(options.materiality, 1e-6)
      : Math.max(Math.min(Math.abs(refVal) * 0.0025, 2_000_000), 1);
  const covenantMoneyTol = (refVal: number) =>
    options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? Math.max(options.materiality, 1e-6)
      : Math.max(1, Math.abs(refVal) * 1e-6);
  const multTol = 0.05;
  const pctTol = 0.25;

  // 0. Fail-Closed Formula Error Scan
  if (best.errorRefs.length > 0) {
    const uniq = best.errorRefs.slice(0, 12);
    checks.push({
      id: nextId(),
      kind: "DR_EVAL_ERROR",
      sheetName: best.sheetName,
      category: "Formula Integrity",
      title: `Spreadsheet Formula Errors Detected on Dividend Recap Schedule (${best.errorRefs.length})`,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Fail-closed gate: ${uniq.map((e) => `${e.ref.sheet}!${e.ref.address} (${e.code})`).join(", ")}.`,
      refs: uniq.map((e) => e.ref),
    });
  }

  // 1. Sources & Uses Footing & Balance Proofs (RT127-16: preserve signed cashUsed & include rolloverOpcoDebt when shown in S&U!)
  const newOpco = best.newOpcoDebt ? Math.abs(best.newOpcoDebt.val) : 0;
  const holdcoPik = best.holdcoPikNotes ? Math.abs(best.holdcoPikNotes.val) : 0;
  const revDraw = best.revolverDraw ? Math.abs(best.revolverDraw.val) : 0;
  const rolloverDebt = best.rolloverOpcoDebt ? Math.abs(best.rolloverOpcoDebt.val) : 0;
  // Signed cashUsed: positive = Balance Sheet Cash drawn as Source; negative = excess debt proceeds retained as Cash on Balance Sheet!
  const cashUsedSigned = best.cashUsed ? best.cashUsed.val : 0;
  const hasSourceComponents = Boolean(best.newOpcoDebt || best.holdcoPikNotes || best.revolverDraw || best.cashUsed || best.rolloverOpcoDebt);
  const rawSourcesNoRoll = newOpco + holdcoPik + revDraw + cashUsedSigned;
  const includeRollInSu =
    best.rolloverOpcoDebt !== undefined &&
    (best.totalSourcesReported === undefined ||
      Math.abs(Math.abs(best.totalSourcesReported.val) - (rawSourcesNoRoll + rolloverDebt)) <
        Math.abs(Math.abs(best.totalSourcesReported.val) - rawSourcesNoRoll));
  const computedSources = hasSourceComponents ? rawSourcesNoRoll + (includeRollInSu ? rolloverDebt : 0) : undefined;

  const sponDiv = best.sponsorDividend ? Math.abs(best.sponsorDividend.val) : 0;
  const debtRefi = best.existingDebtRefinanced ? Math.abs(best.existingDebtRefinanced.val) : 0;
  const callPrem = best.callPremium ? Math.abs(best.callPremium.val) : 0;
  const refiFees = best.refinancingFees ? Math.abs(best.refinancingFees.val) : 0;
  const hasUseComponents = Boolean(best.sponsorDividend || best.existingDebtRefinanced || best.callPremium || best.refinancingFees);
  const computedUses = hasUseComponents ? sponDiv + debtRefi + callPrem + refiFees : undefined;

  baseMetrics.newOpcoDebt = best.newOpcoDebt ? newOpco : undefined;
  baseMetrics.holdcoPikNotes = best.holdcoPikNotes ? holdcoPik : undefined;
  baseMetrics.revolverDraw = best.revolverDraw ? revDraw : undefined;
  baseMetrics.cashUsed = best.cashUsed ? cashUsedSigned : undefined;
  baseMetrics.sponsorDividend = best.sponsorDividend ? sponDiv : undefined;
  baseMetrics.existingDebtRefinanced = best.existingDebtRefinanced ? debtRefi : undefined;
  baseMetrics.callPremium = best.callPremium ? callPrem : undefined;
  baseMetrics.refinancingFees = best.refinancingFees ? refiFees : undefined;

  const canonicalSources = computedSources ?? (best.totalSourcesReported ? Math.abs(best.totalSourcesReported.val) : undefined);
  const canonicalUses = computedUses ?? (best.totalUsesReported ? Math.abs(best.totalUsesReported.val) : undefined);
  baseMetrics.totalSources = canonicalSources;
  baseMetrics.totalUses = canonicalUses;

  const sourceRefs = [
    ...(best.newOpcoDebt ? [best.newOpcoDebt.ref] : []),
    ...(best.holdcoPikNotes ? [best.holdcoPikNotes.ref] : []),
    ...(best.revolverDraw ? [best.revolverDraw.ref] : []),
    ...(includeRollInSu && best.rolloverOpcoDebt ? [best.rolloverOpcoDebt.ref] : []),
    ...(best.cashUsed ? [best.cashUsed.ref] : []),
  ];
  const useRefs = [
    ...(best.sponsorDividend ? [best.sponsorDividend.ref] : []),
    ...(best.existingDebtRefinanced ? [best.existingDebtRefinanced.ref] : []),
    ...(best.callPremium ? [best.callPremium.ref] : []),
    ...(best.refinancingFees ? [best.refinancingFees.ref] : []),
  ];

  if (computedSources !== undefined && best.totalSourcesReported) {
    const repS = Math.abs(best.totalSourcesReported.val);
    const diff = repS - computedSources;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(computedSources), repS));
    checks.push({
      id: nextId(),
      kind: "DR_SOURCES_USES",
      sheetName: best.totalSourcesReported.ref.sheet,
      category: "Sources & Uses",
      title: "Total Sources Footing Proof (New OpCo + HoldCo PIK + Revolver + Rollover + Cash Used === Total Sources)",
      expectedValue: computedSources,
      actualValue: repS,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Sum of Sources (${formatDivRecapMoney(computedSources, ccy)}) vs Stated Total Sources (${formatDivRecapMoney(repS, ccy)}).`,
      refs: [...sourceRefs, best.totalSourcesReported.ref],
    });
  }

  if (computedUses !== undefined && best.totalUsesReported) {
    const repU = Math.abs(best.totalUsesReported.val);
    const diff = repU - computedUses;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(computedUses, repU));
    checks.push({
      id: nextId(),
      kind: "DR_SOURCES_USES",
      sheetName: best.totalUsesReported.ref.sheet,
      category: "Sources & Uses",
      title: "Total Uses Footing Proof (Sponsor Dividend + Debt Refinanced + Call Premium + Fees === Total Uses)",
      expectedValue: computedUses,
      actualValue: repU,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Sum of Uses (${formatDivRecapMoney(computedUses, ccy)}) vs Stated Total Uses (${formatDivRecapMoney(repU, ccy)}).`,
      refs: [...useRefs, best.totalUsesReported.ref],
    });
  }

  if (canonicalSources !== undefined && canonicalUses !== undefined) {
    const diff = canonicalUses - canonicalSources;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(canonicalSources, canonicalUses));
    checks.push({
      id: nextId(),
      kind: "DR_SOURCES_USES",
      sheetName: best.sheetName,
      category: "Sources & Uses",
      title: "Dividend Recap Sources & Uses Balance (Total Sources === Total Uses)",
      expectedValue: canonicalSources,
      actualValue: canonicalUses,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Total Sources (${formatDivRecapMoney(canonicalSources, ccy)}) vs Total Uses (${formatDivRecapMoney(canonicalUses, ccy)}).`,
      refs: [...sourceRefs, ...useRefs],
    });
  }

  // 2. Sponsor Cash-Out Realized DPI & Equity De-Risking Proof
  const origEq = best.originalSponsorEquity ? Math.abs(best.originalSponsorEquity.val) : undefined;
  const priorDiv = best.priorDividends ? Math.abs(best.priorDividends.val) : 0;
  baseMetrics.originalSponsorEquity = origEq;
  baseMetrics.priorDividends = best.priorDividends ? priorDiv : undefined;

  if (origEq !== undefined && origEq > 0 && best.sponsorDividend) {
    const totalCashOut = sponDiv + priorDiv;
    const compDpi = totalCashOut / origEq;
    const compCashOutPct = (sponDiv / origEq) * 100;
    baseMetrics.realizedDpiX = compDpi;
    baseMetrics.cashOutPctOfEquity = compCashOutPct;

    if (best.realizedDpiReported) {
      const diff = best.realizedDpiReported.val - compDpi;
      const ok = Math.abs(diff) <= multTol;
      checks.push({
        id: nextId(),
        kind: "DR_SPONSOR_RETURNS",
        sheetName: best.realizedDpiReported.ref.sheet,
        category: "Sponsor Cash-Out",
        title: "Realized Sponsor DPI Proof ((Sponsor Dividend + Prior Dividends) ÷ Original Sponsor Equity)",
        expectedValue: compDpi,
        actualValue: best.realizedDpiReported.val,
        variance: diff,
        unit: "MULTIPLE",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${formatDivRecapMoney(totalCashOut, ccy)} ÷ ${formatDivRecapMoney(origEq, ccy)} = ${compDpi.toFixed(2)}× vs Stated ${best.realizedDpiReported.val.toFixed(2)}×.`,
        refs: [best.sponsorDividend.ref, ...(best.priorDividends ? [best.priorDividends.ref] : []), best.originalSponsorEquity!.ref, best.realizedDpiReported.ref],
      });
    }

    if (best.cashOutPctReported) {
      const diff = best.cashOutPctReported.val - compCashOutPct;
      const ok = Math.abs(diff) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "DR_SPONSOR_RETURNS",
        sheetName: best.cashOutPctReported.ref.sheet,
        category: "Sponsor Cash-Out",
        title: "Sponsor Cash-Out % of Original Equity Proof (Sponsor Dividend ÷ Original Sponsor Equity)",
        expectedValue: compCashOutPct,
        actualValue: best.cashOutPctReported.val,
        variance: diff,
        unit: "PCT",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${formatDivRecapMoney(sponDiv, ccy)} ÷ ${formatDivRecapMoney(origEq, ccy)} = ${compCashOutPct.toFixed(1)}% vs Stated ${best.cashOutPctReported.val.toFixed(1)}%.`,
        refs: [best.sponsorDividend.ref, best.originalSponsorEquity!.ref, best.cashOutPctReported.ref],
      });
    }

    if (compDpi >= 1.0) {
      checks.push({
        id: nextId(),
        kind: "DR_SPONSOR_RETURNS",
        sheetName: best.sponsorDividend.ref.sheet,
        category: "Credit Governance",
        title: `Full Sponsor Equity De-Risking Watch (Realized DPI ${compDpi.toFixed(2)}× >= 1.00×)`,
        expectedValue: 1.0,
        actualValue: compDpi,
        variance: compDpi - 1.0,
        unit: "MULTIPLE",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `Sponsor extracts ${formatDivRecapMoney(totalCashOut, ccy)} (${compDpi.toFixed(2)}× of ${formatDivRecapMoney(origEq, ccy)} original equity) — zero remaining cash cost basis; credit committee alignment watch.`,
        refs: [best.sponsorDividend.ref, best.originalSponsorEquity!.ref],
      });
    }
  }

  // 3. Pro Forma OpCo & Consolidated Leverage + Interest Coverage Proofs
  // RT127-01: In incremental dividend recaps without an explicit Rollover row, include un-refinanced residual existing debt (preRecapDebt - existingDebtRefinanced)!
  const ebitda = best.ltmEbitda?.val;
  const inferredResidualExistingDebt =
    !best.rolloverOpcoDebt && best.preRecapDebt
      ? Math.max(0, Math.abs(best.preRecapDebt.val) - debtRefi)
      : 0;
  const effRolloverDebt = rolloverDebt + inferredResidualExistingDebt;
  const compPfOpcoDebt =
    best.newOpcoDebt || best.rolloverOpcoDebt || best.revolverDraw || inferredResidualExistingDebt > 0
      ? newOpco + effRolloverDebt + revDraw
      : undefined;
  const canonicalPfOpcoDebt = compPfOpcoDebt ?? (best.pfOpcoDebtReported ? Math.abs(best.pfOpcoDebtReported.val) : undefined);

  if (compPfOpcoDebt !== undefined && best.pfOpcoDebtReported) {
    const repOpco = Math.abs(best.pfOpcoDebtReported.val);
    const diff = repOpco - compPfOpcoDebt;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(compPfOpcoDebt, repOpco));
    checks.push({
      id: nextId(),
      kind: "DR_LEVERAGE_COVERAGE",
      sheetName: best.pfOpcoDebtReported.ref.sheet,
      category: "Pro Forma Cap Structure",
      title: "Pro Forma OpCo Debt Footing (New OpCo + Residual/Rollover Debt + Revolver === PF OpCo Debt)",
      expectedValue: compPfOpcoDebt,
      actualValue: repOpco,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Computed PF OpCo Debt (${formatDivRecapMoney(compPfOpcoDebt, ccy)}) vs Stated (${formatDivRecapMoney(repOpco, ccy)}).`,
      refs: [
        ...(best.newOpcoDebt ? [best.newOpcoDebt.ref] : []),
        ...(best.rolloverOpcoDebt ? [best.rolloverOpcoDebt.ref] : []),
        ...(inferredResidualExistingDebt > 0 && best.preRecapDebt ? [best.preRecapDebt.ref] : []),
        ...(best.revolverDraw ? [best.revolverDraw.ref] : []),
        best.pfOpcoDebtReported.ref,
      ],
    });
  }

  const compPfTotalDebt =
    canonicalPfOpcoDebt !== undefined || best.holdcoPikNotes ? (canonicalPfOpcoDebt ?? 0) + holdcoPik : undefined;
  const canonicalPfTotalDebt = compPfTotalDebt ?? (best.pfTotalDebtReported ? Math.abs(best.pfTotalDebtReported.val) : undefined);

  if (compPfTotalDebt !== undefined && best.pfTotalDebtReported) {
    const repTot = Math.abs(best.pfTotalDebtReported.val);
    const diff = repTot - compPfTotalDebt;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(compPfTotalDebt, repTot));
    checks.push({
      id: nextId(),
      kind: "DR_LEVERAGE_COVERAGE",
      sheetName: best.pfTotalDebtReported.ref.sheet,
      category: "Pro Forma Cap Structure",
      title: "Pro Forma Consolidated Gross Debt Footing (PF OpCo Debt + HoldCo PIK Notes === PF Total Debt)",
      expectedValue: compPfTotalDebt,
      actualValue: repTot,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `PF OpCo Debt (${formatDivRecapMoney(canonicalPfOpcoDebt ?? 0, ccy)}) + HoldCo PIK (${formatDivRecapMoney(holdcoPik, ccy)}) = ${formatDivRecapMoney(compPfTotalDebt, ccy)} vs Stated (${formatDivRecapMoney(repTot, ccy)}).`,
      refs: [
        ...(best.pfOpcoDebtReported ? [best.pfOpcoDebtReported.ref] : []),
        ...(best.newOpcoDebt ? [best.newOpcoDebt.ref] : []),
        ...(best.revolverDraw ? [best.revolverDraw.ref] : []),
        ...(best.holdcoPikNotes ? [best.holdcoPikNotes.ref] : []),
        best.pfTotalDebtReported.ref,
      ],
    });
  }

  const pfCashVal = best.pfCash?.val;
  const compPfNetDebt = canonicalPfTotalDebt !== undefined && pfCashVal !== undefined ? canonicalPfTotalDebt - pfCashVal : undefined;
  const canonicalPfNetDebt = compPfNetDebt ?? best.pfNetDebtReported?.val;

  baseMetrics.ltmEbitda = ebitda;
  baseMetrics.pfOpcoDebt = canonicalPfOpcoDebt;
  baseMetrics.pfTotalDebt = canonicalPfTotalDebt;
  baseMetrics.pfCash = pfCashVal;
  baseMetrics.pfNetDebt = canonicalPfNetDebt;

  if (compPfNetDebt !== undefined && best.pfNetDebtReported) {
    const diff = best.pfNetDebtReported.val - compPfNetDebt;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(compPfNetDebt), Math.abs(canonicalPfTotalDebt ?? 0)));
    checks.push({
      id: nextId(),
      kind: "DR_LEVERAGE_COVERAGE",
      sheetName: best.pfNetDebtReported.ref.sheet,
      category: "Pro Forma Cap Structure",
      title: "Pro Forma Net Debt Proof (PF Total Debt − PF Unrestricted Cash === PF Net Debt)",
      expectedValue: compPfNetDebt,
      actualValue: best.pfNetDebtReported.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `PF Total Debt (${formatDivRecapMoney(canonicalPfTotalDebt!, ccy)}) − PF Cash (${formatDivRecapMoney(pfCashVal!, ccy)}) = ${formatDivRecapMoney(compPfNetDebt, ccy)} vs Stated (${formatDivRecapMoney(best.pfNetDebtReported.val, ccy)}).`,
      refs: [...(best.pfTotalDebtReported ? [best.pfTotalDebtReported.ref] : []), best.pfCash!.ref, best.pfNetDebtReported.ref],
    });
  }

  if (ebitda !== undefined && ebitda > 0) {
    if (canonicalPfOpcoDebt !== undefined) {
      const opcoLev = canonicalPfOpcoDebt / ebitda;
      baseMetrics.pfOpcoLeverageX = opcoLev;
      if (best.pfOpcoLeverageReported) {
        const diff = best.pfOpcoLeverageReported.val - opcoLev;
        const ok = Math.abs(diff) <= multTol;
        checks.push({
          id: nextId(),
          kind: "DR_LEVERAGE_COVERAGE",
          sheetName: best.pfOpcoLeverageReported.ref.sheet,
          category: "Leverage",
          title: "Pro Forma OpCo Leverage Proof (PF OpCo Debt ÷ LTM EBITDA)",
          expectedValue: opcoLev,
          actualValue: best.pfOpcoLeverageReported.val,
          variance: diff,
          unit: "MULTIPLE",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          detail: `${formatDivRecapMoney(canonicalPfOpcoDebt, ccy)} ÷ ${formatDivRecapMoney(ebitda, ccy)} = ${opcoLev.toFixed(2)}× vs Stated ${best.pfOpcoLeverageReported.val.toFixed(2)}×.`,
          refs: [best.ltmEbitda!.ref, best.pfOpcoLeverageReported.ref],
        });
      }
    }

    if (canonicalPfTotalDebt !== undefined) {
      const grossLev = canonicalPfTotalDebt / ebitda;
      baseMetrics.pfGrossLeverageX = grossLev;
      if (best.pfGrossLeverageReported) {
        const diff = best.pfGrossLeverageReported.val - grossLev;
        const ok = Math.abs(diff) <= multTol;
        checks.push({
          id: nextId(),
          kind: "DR_LEVERAGE_COVERAGE",
          sheetName: best.pfGrossLeverageReported.ref.sheet,
          category: "Leverage",
          title: "Pro Forma Consolidated Gross Leverage Proof (PF Total Debt ÷ LTM EBITDA)",
          expectedValue: grossLev,
          actualValue: best.pfGrossLeverageReported.val,
          variance: diff,
          unit: "MULTIPLE",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          detail: `${formatDivRecapMoney(canonicalPfTotalDebt, ccy)} ÷ ${formatDivRecapMoney(ebitda, ccy)} = ${grossLev.toFixed(2)}× vs Stated ${best.pfGrossLeverageReported.val.toFixed(2)}×.`,
          refs: [best.ltmEbitda!.ref, best.pfGrossLeverageReported.ref],
        });
      }

      if (grossLev > maxLeverageThresholdX) {
        checks.push({
          id: nextId(),
          kind: "DR_LEVERAGE_COVERAGE",
          sheetName: best.sheetName,
          category: "Leverage Covenant",
          title: `Elevated Pro Forma Consolidated Leverage Watch (${grossLev.toFixed(2)}× > ${maxLeverageThresholdX.toFixed(2)}×)`,
          expectedValue: maxLeverageThresholdX,
          actualValue: grossLev,
          variance: grossLev - maxLeverageThresholdX,
          unit: "MULTIPLE",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          detail: `Pro Forma Consolidated Gross Leverage (${grossLev.toFixed(2)}×) exceeds institutional dividend-recap threshold (${maxLeverageThresholdX.toFixed(2)}×).`,
          refs: [best.ltmEbitda!.ref, ...(best.pfGrossLeverageReported ? [best.pfGrossLeverageReported.ref] : [])],
        });
      }

      const preLev =
        best.preRecapDebt ? Math.abs(best.preRecapDebt.val) / ebitda : best.preRecapGrossLeverageReported?.val;
      if (preLev !== undefined) {
        baseMetrics.preRecapGrossLeverageX = preLev;
        baseMetrics.leverageStepUpX = grossLev - preLev;
      }
    }

    if (canonicalPfNetDebt !== undefined) {
      const netLev = canonicalPfNetDebt / ebitda;
      baseMetrics.pfNetLeverageX = netLev;
      if (best.pfNetLeverageReported) {
        const diff = best.pfNetLeverageReported.val - netLev;
        const ok = Math.abs(diff) <= multTol;
        checks.push({
          id: nextId(),
          kind: "DR_LEVERAGE_COVERAGE",
          sheetName: best.pfNetLeverageReported.ref.sheet,
          category: "Leverage",
          title: "Pro Forma Consolidated Net Leverage Proof (PF Net Debt ÷ LTM EBITDA)",
          expectedValue: netLev,
          actualValue: best.pfNetLeverageReported.val,
          variance: diff,
          unit: "MULTIPLE",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          detail: `${formatDivRecapMoney(canonicalPfNetDebt, ccy)} ÷ ${formatDivRecapMoney(ebitda, ccy)} = ${netLev.toFixed(2)}× vs Stated ${best.pfNetLeverageReported.val.toFixed(2)}×.`,
          refs: [best.ltmEbitda!.ref, best.pfNetLeverageReported.ref],
        });
      }
    }

    // Cash & Total Interest Coverage
    const cashInt = best.pfCashInterest ? Math.abs(best.pfCashInterest.val) : undefined;
    const yr1PikInt =
      best.pfPikInterestYr1
        ? Math.abs(best.pfPikInterestYr1.val)
        : holdcoPik > 0 && best.pikRatePct
          ? (holdcoPik * best.pikRatePct.val) / 100
          : undefined;
    baseMetrics.pfCashInterest = cashInt;
    baseMetrics.pfPikInterestYr1 = yr1PikInt;

    if (cashInt !== undefined && cashInt > 0) {
      const cashCov = ebitda / cashInt;
      baseMetrics.pfCashInterestCovX = cashCov;
      if (best.pfCashInterestCovReported) {
        const diff = best.pfCashInterestCovReported.val - cashCov;
        const ok = Math.abs(diff) <= multTol;
        checks.push({
          id: nextId(),
          kind: "DR_LEVERAGE_COVERAGE",
          sheetName: best.pfCashInterestCovReported.ref.sheet,
          category: "Interest Coverage",
          title: "Pro Forma Cash Interest Coverage Proof (LTM EBITDA ÷ PF Cash Interest)",
          expectedValue: cashCov,
          actualValue: best.pfCashInterestCovReported.val,
          variance: diff,
          unit: "MULTIPLE",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          detail: `${formatDivRecapMoney(ebitda, ccy)} ÷ ${formatDivRecapMoney(cashInt, ccy)} = ${cashCov.toFixed(2)}× vs Stated ${best.pfCashInterestCovReported.val.toFixed(2)}×.`,
          refs: [best.ltmEbitda!.ref, best.pfCashInterest!.ref, best.pfCashInterestCovReported.ref],
        });
      }
      if (cashCov < 1.25) {
        checks.push({
          id: nextId(),
          kind: "DR_LEVERAGE_COVERAGE",
          sheetName: best.pfCashInterest!.ref.sheet,
          category: "Interest Coverage",
          title: `Distressed Cash Interest Coverage Breach (${cashCov.toFixed(2)}× < 1.25×)`,
          expectedValue: 1.25,
          actualValue: cashCov,
          variance: cashCov - 1.25,
          unit: "MULTIPLE",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          detail: `PF Cash Interest Coverage (${cashCov.toFixed(2)}×) falls below 1.25× solvency floor.`,
          refs: [best.ltmEbitda!.ref, best.pfCashInterest!.ref],
        });
      } else if (cashCov < minCashCovThresholdX) {
        checks.push({
          id: nextId(),
          kind: "DR_LEVERAGE_COVERAGE",
          sheetName: best.pfCashInterest!.ref.sheet,
          category: "Interest Coverage",
          title: `Thin Cash Interest Coverage Watch (${cashCov.toFixed(2)}× < ${minCashCovThresholdX.toFixed(2)}×)`,
          expectedValue: minCashCovThresholdX,
          actualValue: cashCov,
          variance: cashCov - minCashCovThresholdX,
          unit: "MULTIPLE",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          detail: `PF Cash Interest Coverage (${cashCov.toFixed(2)}×) is below ${minCashCovThresholdX.toFixed(2)}× institutional covenant threshold.`,
          refs: [best.ltmEbitda!.ref, best.pfCashInterest!.ref],
        });
      }

      if (yr1PikInt !== undefined && yr1PikInt >= 0) {
        const totInt = cashInt + yr1PikInt;
        const totCov = ebitda / totInt;
        baseMetrics.pfTotalInterestCovX = totCov;
        if (best.pfTotalInterestCovReported) {
          const diff = best.pfTotalInterestCovReported.val - totCov;
          const ok = Math.abs(diff) <= multTol;
          checks.push({
            id: nextId(),
            kind: "DR_LEVERAGE_COVERAGE",
            sheetName: best.pfTotalInterestCovReported.ref.sheet,
            category: "Interest Coverage",
            title: "Pro Forma Total Interest Coverage Proof (LTM EBITDA ÷ (Cash Interest + Year-1 PIK Interest))",
            expectedValue: totCov,
            actualValue: best.pfTotalInterestCovReported.val,
            variance: diff,
            unit: "MULTIPLE",
            currency: ccy,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            detail: `${formatDivRecapMoney(ebitda, ccy)} ÷ ${formatDivRecapMoney(totInt, ccy)} = ${totCov.toFixed(2)}× vs Stated ${best.pfTotalInterestCovReported.val.toFixed(2)}×.`,
            refs: [best.ltmEbitda!.ref, best.pfCashInterest!.ref, best.pfTotalInterestCovReported.ref],
          });
        }
      }
    }
  } else if (ebitda !== undefined && ebitda <= 0) {
    checks.push({
      id: nextId(),
      kind: "DR_LEVERAGE_COVERAGE",
      sheetName: best.ltmEbitda!.ref.sheet,
      category: "Leverage",
      title: `Non-Positive LTM EBITDA Alert (${formatDivRecapMoney(ebitda, ccy)})`,
      expectedValue: 1,
      actualValue: ebitda,
      variance: ebitda,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Dividend recapitalization modeled on non-positive LTM EBITDA (${formatDivRecapMoney(ebitda, ccy)}) — debt capacity cannot be supported.`,
      refs: [best.ltmEbitda!.ref],
    });
  }

  // 4. HoldCo PIK Toggle Multi-Period Compounding & Roll-Forward Proofs
  baseMetrics.pikRatePct = best.pikRatePct?.val;
  baseMetrics.pikTenorYears = best.pikTenorYears?.val;
  const pikSchedule: DivRecapPikPeriod[] = [];
  const pikCols = new Set<number>([
    ...best.pikOpenSeries.keys(),
    ...best.pikInterestSeries.keys(),
    ...best.pikEndSeries.keys(),
  ]);
  const orderedPikCols = [...pikCols].sort((a, b) => a - b);
  const colLabelByCol = new Map(best.periodCols.map((p) => [p.col, p.label]));

  let prevEnd: DrSeriesPoint | undefined;
  for (const col of orderedPikCols) {
    const pLabel = colLabelByCol.get(col) ?? `Col ${colToLetters(col)}`;
    const op = best.pikOpenSeries.get(col);
    const intr = best.pikInterestSeries.get(col);
    const end = best.pikEndSeries.get(col);
    const rate = best.pikRateSeries.get(col)?.val ?? best.pikRatePct?.val;
    // RT127-07 & RT127-17: Support quarterly/semi-annual PIK periods AND negative liability sign conventions!
    const pikFreq = /^q[1-4](?:\s*'?\d{2,4})?$/i.test(pLabel.trim())
      ? 4
      : /^(?:[12]h|h[12]|sa)\s*'?\d{1,4}$/i.test(pLabel.trim())
        ? 2
        : 1;
    const opAbs = op !== undefined ? Math.abs(op.val) : undefined;
    const intrAbs = intr !== undefined ? Math.abs(intr.val) : undefined;
    const endAbs = end !== undefined ? Math.abs(end.val) : undefined;

    // Roll-forward continuity: Opening_t === Ending_{t-1}
    if (prevEnd && op && opAbs !== undefined) {
      const prevAbs = Math.abs(prevEnd.val);
      const diff = opAbs - prevAbs;
      const ok = Math.abs(diff) <= localMoneyTol(Math.max(prevAbs, opAbs));
      checks.push({
        id: nextId(),
        kind: "DR_PIK_SCHEDULE",
        sheetName: op.ref.sheet,
        category: "PIK Roll-Forward",
        title: `${pLabel} — HoldCo PIK Opening Balance Continuity (Opening_t === Prior Ending)`,
        expectedValue: prevAbs,
        actualValue: opAbs,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${pLabel} Opening PIK (${formatDivRecapMoney(opAbs, ccy)}) vs Prior Ending (${formatDivRecapMoney(prevAbs, ccy)}).`,
        refs: [prevEnd.ref, op.ref],
      });
    }

    // PIK Interest Accrual: Opening * (Rate / pikFreq) === PIK Interest
    if (op && intr && opAbs !== undefined && intrAbs !== undefined && rate !== undefined && rate >= 0) {
      const expIntr = (opAbs * rate) / (100 * pikFreq);
      const diff = intrAbs - expIntr;
      const ok = Math.abs(diff) <= localMoneyTol(Math.max(expIntr, opAbs));
      checks.push({
        id: nextId(),
        kind: "DR_PIK_SCHEDULE",
        sheetName: intr.ref.sheet,
        category: "PIK Accrual",
        title: `${pLabel} — HoldCo PIK Interest Accrual Proof (Opening × ${(rate / pikFreq).toFixed(2)}%)`,
        expectedValue: expIntr,
        actualValue: intrAbs,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${pLabel}: ${formatDivRecapMoney(opAbs, ccy)} × ${(rate / pikFreq).toFixed(2)}%${pikFreq > 1 ? ` (${rate.toFixed(2)}%/${pikFreq})` : ""} = ${formatDivRecapMoney(expIntr, ccy)} vs Stated ${formatDivRecapMoney(intrAbs, ccy)}.`,
        refs: [op.ref, intr.ref],
      });
    }

    // Ending PIK Balance: Opening + PIK Interest === Ending
    if (op && intr && end && opAbs !== undefined && intrAbs !== undefined && endAbs !== undefined) {
      const expEnd = opAbs + intrAbs;
      const diff = endAbs - expEnd;
      const ok = Math.abs(diff) <= localMoneyTol(Math.max(expEnd, endAbs));
      checks.push({
        id: nextId(),
        kind: "DR_PIK_SCHEDULE",
        sheetName: end.ref.sheet,
        category: "PIK Roll-Forward",
        title: `${pLabel} — HoldCo PIK Ending Balance Identity (Opening + PIK Interest === Ending)`,
        expectedValue: expEnd,
        actualValue: endAbs,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${pLabel}: ${formatDivRecapMoney(opAbs, ccy)} + ${formatDivRecapMoney(intrAbs, ccy)} = ${formatDivRecapMoney(expEnd, ccy)} vs Stated ${formatDivRecapMoney(endAbs, ccy)}.`,
        refs: [op.ref, intr.ref, end.ref],
      });
    }

    pikSchedule.push({
      periodLabel: pLabel,
      col,
      openingBalance: opAbs,
      pikInterest: intrAbs,
      endingBalance: endAbs,
      pikRatePct: rate,
    });
    if (end) prevEnd = end;
  }

  if (pikSchedule.length > 0) {
    const lastEnd = pikSchedule[pikSchedule.length - 1]?.endingBalance;
    if (lastEnd !== undefined) baseMetrics.endingPikBalance = lastEnd;
  }
  // RT127-18: Independently verify stated PIK Maturity Balance even when a multi-period schedule is also present!
  if (holdcoPik > 0 && best.pikRatePct && best.pikTenorYears && best.pikTenorYears.val > 0) {
    const compMatAnnual = holdcoPik * Math.pow(1 + best.pikRatePct.val / 100, best.pikTenorYears.val);
    const compMatSemi = holdcoPik * Math.pow(1 + best.pikRatePct.val / 200, best.pikTenorYears.val * 2);
    if (baseMetrics.endingPikBalance === undefined) baseMetrics.endingPikBalance = compMatAnnual;
    if (best.pikMaturityBalanceReported) {
      const repMat = Math.abs(best.pikMaturityBalanceReported.val);
      const bestCompMat =
        Math.abs(repMat - compMatSemi) < Math.abs(repMat - compMatAnnual) ? compMatSemi : compMatAnnual;
      const diff = repMat - bestCompMat;
      const ok = Math.abs(diff) <= localMoneyTol(Math.max(bestCompMat, repMat));
      checks.push({
        id: nextId(),
        kind: "DR_PIK_SCHEDULE",
        sheetName: best.pikMaturityBalanceReported.ref.sheet,
        category: "PIK Compounding",
        title: `HoldCo PIK Maturity Balance Proof (${formatDivRecapMoney(holdcoPik, ccy)} @ ${best.pikRatePct.val.toFixed(2)}% × ${best.pikTenorYears.val}y)`,
        expectedValue: bestCompMat,
        actualValue: repMat,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Compounded PIK Maturity Balance (${formatDivRecapMoney(bestCompMat, ccy)}) vs Stated (${formatDivRecapMoney(repMat, ccy)}).`,
        refs: [best.holdcoPikNotes!.ref, best.pikRatePct.ref, best.pikTenorYears.ref, best.pikMaturityBalanceReported.ref],
      });
    }
  } else if (best.pikMaturityBalanceReported && pikSchedule.length > 0 && baseMetrics.endingPikBalance !== undefined) {
    const repMat = Math.abs(best.pikMaturityBalanceReported.val);
    const schedEnd = baseMetrics.endingPikBalance;
    const diff = repMat - schedEnd;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(schedEnd, repMat));
    checks.push({
      id: nextId(),
      kind: "DR_PIK_SCHEDULE",
      sheetName: best.pikMaturityBalanceReported.ref.sheet,
      category: "PIK Compounding",
      title: "HoldCo PIK Maturity Balance Tie-Out vs Schedule Final Ending Balance",
      expectedValue: schedEnd,
      actualValue: repMat,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `PIK Schedule Final Balance (${formatDivRecapMoney(schedEnd, ccy)}) vs Stated Maturity Balance (${formatDivRecapMoney(repMat, ccy)}).`,
      refs: [best.pikMaturityBalanceReported.ref],
    });
  }

  // 5. §548 / UFCA Fraudulent Conveyance Solvency Cushion & Restricted Payments Basket Capacity
  // RT127-02: Non-positive Enterprise Value (EV <= 0) MUST trigger an immediate §548 insolvency FAIL, never silently bypass!
  const ev = best.enterpriseValue?.val;
  baseMetrics.enterpriseValue = ev;
  const debtForSolvency = canonicalPfNetDebt ?? canonicalPfTotalDebt;
  if (ev !== undefined && Number.isFinite(ev) && debtForSolvency !== undefined) {
    const compSurplus = ev - debtForSolvency;
    const cushionPct = ev > 0 ? (compSurplus / ev) * 100 : -100;
    baseMetrics.solvencySurplus = compSurplus;
    baseMetrics.equityCushionPct = cushionPct;

    if (best.solvencySurplusReported) {
      const diff = best.solvencySurplusReported.val - compSurplus;
      const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(ev), Math.abs(compSurplus)));
      checks.push({
        id: nextId(),
        kind: "DR_SOLVENCY_RP",
        sheetName: best.solvencySurplusReported.ref.sheet,
        category: "Solvency / §548",
        title: "Post-Recap Solvency Cushion Proof (Enterprise Value − PF Net Debt === Residual Equity)",
        expectedValue: compSurplus,
        actualValue: best.solvencySurplusReported.val,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `EV (${formatDivRecapMoney(ev, ccy)}) − Debt (${formatDivRecapMoney(debtForSolvency, ccy)}) = ${formatDivRecapMoney(compSurplus, ccy)} vs Stated (${formatDivRecapMoney(best.solvencySurplusReported.val, ccy)}).`,
        refs: [best.enterpriseValue!.ref, best.solvencySurplusReported.ref],
      });
    }

    if (ev <= 0 || compSurplus <= 0) {
      checks.push({
        id: nextId(),
        kind: "DR_SOLVENCY_RP",
        sheetName: best.enterpriseValue!.ref.sheet,
        category: "Solvency / §548",
        title: `Fraudulent Conveyance / Balance-Sheet Insolvency Breach (Equity Cushion ${formatDivRecapMoney(compSurplus, ccy)} <= $0)`,
        expectedValue: 1,
        actualValue: compSurplus,
        variance: compSurplus,
        unit: "MONEY",
        currency: ccy,
        status: "FAIL",
        severity: "RED",
        detail:
          ev <= 0
            ? `Non-positive Enterprise Value (${formatDivRecapMoney(ev, ccy)}) with Pro Forma Debt (${formatDivRecapMoney(debtForSolvency, ccy)}) — fails §548 / UFCA solvency opinion test!`
            : `Post-recap debt (${formatDivRecapMoney(debtForSolvency, ccy)}) equals or exceeds Enterprise Value (${formatDivRecapMoney(ev, ccy)}) — fails §548 / UFCA solvency opinion test!`,
        refs: [best.enterpriseValue!.ref, ...(best.pfTotalDebtReported ? [best.pfTotalDebtReported.ref] : [])],
      });
    } else if (cushionPct < 15) {
      checks.push({
        id: nextId(),
        kind: "DR_SOLVENCY_RP",
        sheetName: best.enterpriseValue!.ref.sheet,
        category: "Solvency / §548",
        title: `Thin Post-Recap Solvency Equity Cushion Watch (${cushionPct.toFixed(1)}% < 15.0% of EV)`,
        expectedValue: 15,
        actualValue: cushionPct,
        variance: cushionPct - 15,
        unit: "PCT",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `Post-recap equity cushion is only ${cushionPct.toFixed(1)}% of Enterprise Value (${formatDivRecapMoney(compSurplus, ccy)} / ${formatDivRecapMoney(ev, ccy)}).`,
        refs: [best.enterpriseValue!.ref],
      });
    } else {
      checks.push({
        id: nextId(),
        kind: "DR_SOLVENCY_RP",
        sheetName: best.enterpriseValue!.ref.sheet,
        category: "Solvency / §548",
        title: `Post-Recap Balance-Sheet Solvency Opinion Test (${cushionPct.toFixed(1)}% Equity Cushion)`,
        expectedValue: 15,
        actualValue: cushionPct,
        variance: cushionPct - 15,
        unit: "PCT",
        currency: ccy,
        status: "PASS",
        severity: "GREEN",
        detail: `Enterprise Value (${formatDivRecapMoney(ev, ccy)}) exceeds Pro Forma Debt (${formatDivRecapMoney(debtForSolvency, ccy)}) by ${formatDivRecapMoney(compSurplus, ccy)} (${cushionPct.toFixed(1)}% cushion).`,
        refs: [best.enterpriseValue!.ref],
      });
    }
  }

  // Restricted Payments (RP) Basket Capacity Test
  const rpBasket = best.rpBasketCapacity?.val;
  baseMetrics.rpBasketCapacity = rpBasket;
  if (rpBasket !== undefined && best.sponsorDividend) {
    const headroom = rpBasket - sponDiv;
    baseMetrics.rpBasketHeadroom = headroom;
    const ok = headroom + covenantMoneyTol(rpBasket) >= 0;
    checks.push({
      id: nextId(),
      kind: "DR_SOLVENCY_RP",
      sheetName: best.rpBasketCapacity!.ref.sheet,
      category: "RP Basket Covenant",
      title: "Restricted Payments (RP) Basket Capacity Test (Sponsor Dividend <= Available RP Basket)",
      expectedValue: rpBasket,
      actualValue: sponDiv,
      variance: sponDiv - rpBasket,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Sponsor Dividend (${formatDivRecapMoney(sponDiv, ccy)}) vs Available RP Basket (${formatDivRecapMoney(rpBasket, ccy)}) — ${ok ? `${formatDivRecapMoney(headroom, ccy)} headroom.` : `BREACHES RP Basket by ${formatDivRecapMoney(-headroom, ccy)}!`}`,
      refs: [best.sponsorDividend.ref, best.rpBasketCapacity!.ref],
    });
  }

  if (checks.length === 0) {
    return {
      engine: "Crossfoot Dividend Recapitalization, HoldCo PIK Toggle & Sponsor Cash-Out Audit Engine",
      version: CROSSFOOT_VERSION,
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      metrics: baseMetrics,
      pikSchedule,
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No verifiable Dividend Recap Sources & Uses, Leverage, PIK Accrual, Solvency, or RP Basket proofs could be executed."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: DividendRecapReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  const rawScore = Math.max(0, Math.min(100, Math.round(100 - failCount * 22 - warningCount * 7)));
  const divRecapGrade: DivRecapMetrics["divRecapGrade"] =
    rawScore >= 97 ? "A+" : rawScore >= 90 ? "A" : rawScore >= 80 ? "B" : rawScore >= 70 ? "C" : rawScore >= 60 ? "D" : "F";
  baseMetrics.divRecapScore = rawScore;
  baseMetrics.divRecapGrade = divRecapGrade;

  return {
    engine: "Crossfoot Dividend Recapitalization, HoldCo PIK Toggle & Sponsor Cash-Out Audit Engine",
    version: CROSSFOOT_VERSION,
    sourceName,
    evaluatedAtIso,
    overallStatus,
    metrics: baseMetrics,
    pikSchedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

export function renderDividendRecapMarkdown(
  report: DividendRecapReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency;
  const lines: string[] = [];
  lines.push("# Crossfoot Institutional Dividend Recapitalization, HoldCo PIK Toggle & Sponsor Cash-Out Audit Memo");
  lines.push("");
  lines.push(`- **Portfolio Company / Deal Model:** ${escMd(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Transaction Period:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy || engagement?.reviewer) {
    lines.push(`- **Prepared By / Reviewer:** ${escMd(engagement?.preparedBy ?? "—")} / ${escMd(engagement?.reviewer ?? "—")}`);
  }
  lines.push(`- **Dividend Recap Score:** **${m.divRecapScore}/100 (Grade ${m.divRecapGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`);
  lines.push(
    `- **Key Metrics:** Sponsor Dividend ${m.sponsorDividend !== undefined ? formatDivRecapMoney(m.sponsorDividend, ccy) : "—"} · Realized DPI ${m.realizedDpiX !== undefined ? `${m.realizedDpiX.toFixed(2)}×` : "—"} · PF Gross Leverage ${m.pfGrossLeverageX !== undefined ? `${m.pfGrossLeverageX.toFixed(2)}×` : "—"} · Cash Int Cov ${m.pfCashInterestCovX !== undefined ? `${m.pfCashInterestCovX.toFixed(2)}×` : "—"} · Equity Cushion ${m.equityCushionPct !== undefined ? `${m.equityCushionPct.toFixed(1)}%` : "—"}`,
  );
  lines.push("");

  if (report.checks.length > 0) {
    lines.push("## Dividend Recap Sources & Uses, Leverage, PIK Accrual & §548 Solvency Checks");
    lines.push("| ID | Category | Check | Expected | Actual | Variance | Status | Detail |");
    lines.push("| --- | --- | --- | ---: | ---: | ---: | :---: | --- |");
    const fmt = (v: number | undefined, u: DivRecapAuditCheck["unit"], c: string, isVar: boolean) => {
      if (v === undefined || !Number.isFinite(v)) return "—";
      const cleanV = Math.abs(v) < 0.005 && u !== "MONEY" ? 0 : Math.abs(v) < 1e-6 ? 0 : v;
      const sgn = isVar && cleanV > 0.0049 ? "+" : "";
      if (u === "PCT") return isVar ? `${sgn}${cleanV.toFixed(2)} pp` : `${cleanV.toFixed(2)}%`;
      if (u === "MULTIPLE") return `${sgn}${cleanV.toFixed(2)}×`;
      if (u === "YEARS") return `${sgn}${cleanV.toFixed(1)}y`;
      return `${sgn}${formatDivRecapMoney(cleanV, c)}`;
    };
    for (const c of report.checks) {
      lines.push(
        `| ${escMd(c.id)} | ${escMd(c.category)} | ${escMd(c.title)} | ${escMd(fmt(c.expectedValue, c.unit, c.currency, false))} | ${escMd(fmt(c.actualValue, c.unit, c.currency, false))} | ${escMd(fmt(c.variance, c.unit, c.currency, true))} | **${c.status === "WARNING" ? "WATCH" : c.status}** | ${escMd(c.detail)} |`,
      );
    }
    lines.push("");
  }

  if (report.pikSchedule.length > 0) {
    lines.push("## HoldCo PIK Toggle Accrual & Compounding Schedule");
    lines.push("| Period | Opening PIK | PIK Rate | Accrued PIK Interest | Ending PIK |");
    lines.push("| --- | ---: | ---: | ---: | ---: |");
    for (const p of report.pikSchedule) {
      lines.push(
        `| ${escMd(p.periodLabel)} | ${p.openingBalance !== undefined ? escMd(formatDivRecapMoney(p.openingBalance, ccy)) : "—"} | ${p.pikRatePct !== undefined ? `${p.pikRatePct.toFixed(2)}%` : "—"} | ${p.pikInterest !== undefined ? escMd(formatDivRecapMoney(p.pikInterest, ccy)) : "—"} | ${p.endingBalance !== undefined ? escMd(formatDivRecapMoney(p.endingBalance, ccy)) : "—"} |`,
      );
    }
    lines.push("");
  }

  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic Dividend Recap, HoldCo PIK & Solvency verifier)._`);
  return lines.join("\n");
}
