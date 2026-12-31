/**
 * Crossfoot v13.8.0 — Enterprise Platform Super-Engine #16:
 * Institutional Corporate Spin-Off, Tax-Free §355 Carve-Out, Stranded Cost Dis-Synergies,
 * TSA Run-Off & RemainCo / SpinCo Capitalization Audit Engine
 *
 * Deterministic, zero-upload verification of Corporate Spin-Off & Carve-Out models:
 *  1. Revenue & EBITDA Carve-Out Split Footing (RemainCo + SpinCo + Intercompany Eliminations === Parent; Standalone EBITDA === Pre-Spin − Dis-Synergies)
 *  2. Stranded Costs, Incremental Public-Co Dis-Synergies & Multi-Period TSA Mitigation Roll-Forward
 *  3. SpinCo Debt Allocation, RemainCo De-Leveraging & Leverage Proofs
 *  4. IRS §355(a)(1)(D) >= 80% Control Distribution Test & §361(b) Tax-Free Basis Boot Cap Proof
 *  5. Spin-Off SOTP Valuation Re-Rating, Value Creation Uplift & Share Distribution Ratio Proof
 *  6. Fail-Closed Formula Error Gate, Hidden-Sheet Isolation, Currency-Guarded Multi-Sheet & Multi-Page PDF Parity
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

export interface SpinoffCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export type SpinoffCheckKind =
  | "SO_EVAL_ERROR"
  | "SO_SPLIT_FOOTING"
  | "SO_DIS_SYNERGY_TSA"
  | "SO_DEBT_TAX355"
  | "SO_VALUATION_RERATING";

export interface SpinoffAuditCheck {
  id: string;
  kind: SpinoffCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "SHARES" | "PRICE";
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: SpinoffCellRef[];
}

export interface SpinoffTsaPeriod {
  periodLabel: string;
  col: number;
  openingStranded?: number;
  mitigationSavings?: number;
  endingStranded?: number;
  tsaFee?: number;
}

export interface SpinoffMetrics {
  currency: string;
  parentRevenue?: number;
  remaincoRevenue?: number;
  spincoRevenue?: number;
  intercompanyElim?: number;
  parentEbitda?: number;
  remaincoStandaloneEbitda?: number;
  spincoStandaloneEbitda?: number;
  strandedCosts?: number;
  incrementalPublicCoCosts?: number;
  totalDisSynergies?: number;
  disSynergyDragPct?: number;
  parentPreSpinDebt?: number;
  spincoDebtRaised?: number;
  upstreamDividendToRemainco?: number;
  spincoRetainedCash?: number;
  separationFees?: number;
  remaincoPfDebt?: number;
  remaincoPfLeverageX?: number;
  spincoPfLeverageX?: number;
  parentTaxBasisInSpinco?: number;
  excessBootAmount?: number;
  distributedOwnershipPct?: number;
  retainedOwnershipPct?: number;
  parentPreSpinEv?: number;
  remaincoMultipleX?: number;
  spincoMultipleX?: number;
  remaincoImpliedEv?: number;
  spincoImpliedEv?: number;
  combinedPostSpinEv?: number;
  sotpUpliftValue?: number;
  sotpUpliftPct?: number;
  parentDilutedShares?: number;
  distributionRatio?: number;
  spincoSharesDistributed?: number;
  spinoffScore: number;
  spinoffGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface SpinoffCarveoutInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface SpinoffCarveoutOptions {
  maxDisSynergyPct?: number;
  maxSpincoLeverageX?: number;
  taxFreeSection355?: boolean;
  materiality?: number;
  currency?: string;
}

export interface SpinoffCarveoutReport {
  engine: string;
  version: string;
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: SpinoffMetrics;
  tsaSchedule: SpinoffTsaPeriod[];
  checks: SpinoffAuditCheck[];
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
  NZD: "NZ$",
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

export function formatSpinoffMoney(val: number, currency = "USD"): string {
  if (!Number.isFinite(val)) return "—";
  const sym = CCY_SYMBOLS[currency.toUpperCase()] ?? `${currency.toUpperCase()} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

export function formatSpinoffShares(val: number): string {
  if (!Number.isFinite(val)) return "—";
  const abs = Math.abs(val);
  if (abs >= 1e9) return `${(val / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${(val / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${(val / 1e3).toFixed(1)}K`;
  return val.toFixed(0);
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
  if (/(?:^|[\s(])C\$(?![A-Za-z0-9])/i.test(s)) return "CAD";
  if (/(?:^|[\s(])A\$(?![A-Za-z0-9])/i.test(s)) return "AUD";
  if (/(?:^|[\s(])HK\$(?![A-Za-z0-9])/i.test(s)) return "HKD";
  if (/(?:^|[\s(])S\$(?![A-Za-z0-9])/i.test(s)) return "SGD";
  if (/(?:^|[\s(])NZ\$(?![A-Za-z0-9])/i.test(s)) return "NZD";
  if (/(?:^|[\s(])MX\$(?![A-Za-z0-9])/i.test(s)) return "MXN";
  if (/(?:^|[\s(])NT\$(?![A-Za-z0-9])/i.test(s)) return "TWD";
  if (/(?:^|[\s(])R\$(?![A-Za-z0-9])/i.test(s)) return "BRL";
  const m = s.match(/\b(USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|RMB|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\b/i);
  if (m) return m[1]!.toUpperCase();
  if (/€/.test(s)) return "EUR";
  if (/£/.test(s)) return "GBP";
  if (/¥/.test(s)) return "JPY";
  if (/₹/.test(s)) return "INR";
  if (/₩/.test(s)) return "KRW";
  if (/US\$|\$/i.test(s)) return "USD";
  return undefined;
}

const BANNER_CCY_PAT =
  "(?:us\\$|c\\$|a\\$|nz\\$|hk\\$|s\\$|mx\\$|nt\\$|r\\$|[$€£¥₹₩]|usd|eur|gbp|jpy|cad|aud|nzd|chf|inr|krw|sek|nok|dkk|hkd|sgd|cny|rmb|zar|brl|mxn|twd|pln|aed|sar)";

function detectBannerMoneyScale(text: string): number {
  // RT128-10 & RT128-17: Strip "except shares in ..." & parenthesized share units, and support ALL currency prefixes before m/k/b!
  const s = cleanText(text)
    .replace(/\b(?:except\s+)?shares?\s*(?:\(\s*(?:in\s+)?(?:thousands?|millions?|billions?|bn|b|mm|mn|m|000s?|k)\s*\)|\s+in\s+(?:thousands?|millions?|billions?))/gi, "")
    .toLowerCase();
  if (new RegExp(`\\b(?:in\\s+)?billions?\\b|\\(\\s*${BANNER_CCY_PAT}\\s*(?:bn|b)\\s*\\)|\\(\\s*bn\\s*\\)`, "i").test(s)) return 1e9;
  if (new RegExp(`\\b(?:in\\s+)?millions?\\b|\\(\\s*${BANNER_CCY_PAT}?\\s*(?:mm|mn)\\s*\\)|\\(\\s*${BANNER_CCY_PAT}\\s*m\\s*\\)`, "i").test(s)) return 1e6;
  if (new RegExp(`\\b(?:in\\s+)?thousands?\\b|\\(\\s*${BANNER_CCY_PAT}?\\s*000s?\\s*\\)|\\(\\s*${BANNER_CCY_PAT}\\s*k\\s*\\)`, "i").test(s)) return 1e3;
  return 1;
}

function detectBannerShareScale(text: string): number {
  const s = cleanText(text).toLowerCase();
  // RT128-10: Match "except shares in millions", "shares (in millions)", "shares (M)", "shares (MM)", "shares (B)", "shares (K)"!
  if (/\b(?:except\s+)?shares?\s*(?:\(\s*(?:in\s+)?(?:billions?|bn|b)\s*\)|in\s+billions?)\b|\b(?:in\s+)?billions?\s+of\s+shares?\b/.test(s)) return 1e9;
  if (/\b(?:except\s+)?shares?\s*(?:\(\s*(?:in\s+)?(?:millions?|mm|mn|m)\s*\)|in\s+millions?)\b|\b(?:in\s+)?millions?\s+of\s+shares?\b/.test(s)) return 1e6;
  if (/\b(?:except\s+)?shares?\s*(?:\(\s*(?:in\s+)?(?:thousands?|000s?|k)\s*\)|in\s+thousands?)\b|\b(?:in\s+)?thousands?\s+of\s+shares?\b/.test(s)) return 1e3;
  return detectBannerMoneyScale(text);
}

function isErrorCode(v: unknown): string | undefined {
  if (typeof v !== "string") return undefined;
  const s = v.trim().toUpperCase();
  if (/^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA)$/.test(s)) return s;
  return undefined;
}

function parseSoCell(
  cell: XlsxCellModel | undefined,
  kind: "MONEY" | "PCT" | "MULTIPLE" | "SHARES" | "PRICE",
  moneyScale: number,
  shareScale: number,
  sheetLocale: "AUTO" | "US" | "EU",
  sheetPctDecimalMode: boolean,
  rowLabel = "",
  disableRowScale = false,
): number | undefined {
  if (!cell) return undefined;
  const rawVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (rawVal === undefined || rawVal === null || typeof rawVal === "boolean") return undefined;

  let effScale = kind === "SHARES" ? shareScale : kind === "MONEY" ? moneyScale : 1;
  if ((kind === "MONEY" || kind === "SHARES") && rowLabel && !disableRowScale) {
    const rowScale = kind === "SHARES" ? detectBannerShareScale(rowLabel) : detectBannerMoneyScale(rowLabel);
    if (rowScale !== 1) {
      effScale = rowScale;
    } else if (
      /\(\s*(?:actual|exact)\s*(?:us\$|[$€£¥₹₩]|usd|eur|gbp|shares?)?\s*\)|\(\s*(?:us\$|[$€£¥₹₩]|usd|eur|gbp)\s*(?:actual|exact)\s*\)/i.test(
        rowLabel,
      )
    ) {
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
    if (kind === "MULTIPLE" || kind === "PRICE") return rawVal;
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
    if (hadCcy && kind !== "MONEY" && kind !== "PRICE") return undefined;

    let suffixMult = 1;
    let hadExplicitSuffix = false;
    const sufMatch = inner.match(/(BN|MM|MN|[BMK])$/i);
    if (sufMatch && (kind === "MONEY" || kind === "SHARES")) {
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
    if (kind === "MULTIPLE" || kind === "PRICE") return signed;
    return signed * (hadExplicitSuffix ? suffixMult : effScale);
  }

  return undefined;
}

interface SoScalarPoint {
  val: number;
  ref: SpinoffCellRef;
  rawNum?: number;
  isExplicitPct?: boolean;
}

interface SoSeriesPoint {
  col: number;
  periodLabel: string;
  val: number;
  ref: SpinoffCellRef;
}

interface ParsedSoSheet {
  sheetName: string;
  currency: string;
  moneyScale: number;
  shareScale: number;
  score: number;
  explicitSoSignals: number;
  hasCoreSoAnchor: boolean;
  errorRefs: Array<{ ref: SpinoffCellRef; code: string }>;
  periodCols: Array<{ col: number; label: string }>;
  // Multi-period TSA / Stranded Cost Run-Off Schedule
  tsaOpenStranded: Map<number, SoSeriesPoint>;
  tsaMitigation: Map<number, SoSeriesPoint>;
  tsaEndStranded: Map<number, SoSeriesPoint>;
  tsaFeeSeries: Map<number, SoSeriesPoint>;
  // Carve-Out Split Footing
  parentRevenue?: SoScalarPoint;
  remaincoRevenue?: SoScalarPoint;
  spincoRevenue?: SoScalarPoint;
  intercompanyElim?: SoScalarPoint;
  parentEbitda?: SoScalarPoint;
  remaincoStandaloneEbitda?: SoScalarPoint;
  spincoStandaloneEbitda?: SoScalarPoint;
  strandedCosts?: SoScalarPoint;
  incrementalPublicCoCosts?: SoScalarPoint;
  totalDisSynergiesReported?: SoScalarPoint;
  // SpinCo Debt, Upstream Dividend & Tax-Free §355
  parentPreSpinDebt?: SoScalarPoint;
  spincoDebtRaised?: SoScalarPoint;
  upstreamDividendToRemainco?: SoScalarPoint;
  spincoRetainedCash?: SoScalarPoint;
  separationFees?: SoScalarPoint;
  remaincoPfDebtReported?: SoScalarPoint;
  remaincoPfLeverageReported?: SoScalarPoint;
  spincoPfLeverageReported?: SoScalarPoint;
  parentTaxBasisInSpinco?: SoScalarPoint;
  distributedOwnershipPct?: SoScalarPoint;
  retainedOwnershipPct?: SoScalarPoint;
  // SOTP Valuation Re-Rating & Share Distribution Ratio
  parentPreSpinEv?: SoScalarPoint;
  remaincoMultipleX?: SoScalarPoint;
  spincoMultipleX?: SoScalarPoint;
  remaincoImpliedEvReported?: SoScalarPoint;
  spincoImpliedEvReported?: SoScalarPoint;
  capitalizedDisSynergies?: SoScalarPoint;
  oneTimeSeparationCosts?: SoScalarPoint;
  combinedPostSpinEvReported?: SoScalarPoint;
  sotpUpliftReported?: SoScalarPoint;
  parentDilutedShares?: SoScalarPoint;
  distributionRatio?: SoScalarPoint;
  spincoSharesDistributedReported?: SoScalarPoint;
}

function extractSheetSpinoff(
  sheet: XlsxSheetModel,
  forcedCurrency?: string,
  opts?: { disableBannerScale?: boolean; sourceKind?: "xlsx" | "pdf" },
): ParsedSoSheet {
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

  // Infer sheet-wide percentage mode strictly from percent/ownership/stake rows (excluding monetary rows!)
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
    if (/\b(?:revenue|ebitda|debt|dividend|cash|cost|fees?|ev\b|value|shares?|basis|uplift|savings)\b/.test(lbl) && !/%|\bpct\b/.test(lbl)) {
      continue;
    }
    if (!/(?:%|\bpct\b|\bownership\b|\bstake\b|\bdrag\b|\buplift\s*%)/.test(lbl)) continue;
    for (const [col, cell] of rm.entries()) {
      if (col <= lblCol) continue;
      const rv = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof rv === "number" && Number.isFinite(rv) && rv !== 0) {
        if (cell.isPercentFmt || (cell.numFmt ?? "").includes("%")) pctDecVotes += 3;
        else if (Math.abs(rv) > 1.0 && Math.abs(rv) <= 100) pctWholeVotes += 2;
        else if (Math.abs(rv) > 0 && Math.abs(rv) <= 1.0) pctDecVotes += 1;
      }
    }
  }
  const sheetPctDecimalMode = pctWholeVotes > 0 && pctDecVotes === 0 ? false : pctDecVotes >= pctWholeVotes;

  // Collect title/header banner text BEFORE first numeric data row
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
  const shareScale = disableRowScale ? 1 : detectBannerShareScale(scaleBannerText);

  const skipScalarCols = new Set<number>();
  for (let r = 1; r <= Math.min(maxRow, 4); r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    for (const [col, cell] of rm.entries()) {
      if (col === 1) continue;
      const v = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof v === "string" && /^(?:year|yr|vintage|close\s*year)$/i.test(cleanText(v))) {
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

  const out: ParsedSoSheet = {
    sheetName: sheet.name,
    currency,
    moneyScale,
    shareScale,
    score: 0,
    explicitSoSignals: 0,
    hasCoreSoAnchor: false,
    errorRefs: [],
    periodCols,
    tsaOpenStranded: new Map(),
    tsaMitigation: new Map(),
    tsaEndStranded: new Map(),
    tsaFeeSeries: new Map(),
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
  let explicitSoSignals = 0;
  // RT128-13: Match §355 outside \b because § is a non-word character!
  if (
    /\b(?:spin[\s-]*off|carve[\s-]*out|remainco|spinco|section\s*355|stranded\s*costs?|dis[\s-]*synerg(?:y|ies)|transition\s*services?\s*agreement|\btsa\b)\b/i.test(
      bannerText,
    ) ||
    /(?:^|[^A-Za-z0-9_])§\s*355\b/i.test(bannerText)
  ) {
    domainSignals += 3;
    explicitSoSignals += 2;
    out.hasCoreSoAnchor = true;
  }

  // RT128-19: Pass startCol (labelCol + 1) into readSeries for indented 1-period tables!
  const readSeries = (
    r: number,
    rm: Map<number, XlsxCellModel>,
    label: string,
    kind: "MONEY",
    target: Map<number, SoSeriesPoint>,
    startCol = 2,
  ) => {
    const colsToScan = periodCols.length > 0 ? periodCols : [{ col: startCol, label: "Year 1" }];
    for (const pc of colsToScan) {
      if (target.has(pc.col)) continue;
      const val = parseSoCell(rm.get(pc.col), kind, moneyScale, shareScale, sheetLocale, sheetPctDecimalMode, label, disableRowScale);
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
    kind: "MONEY" | "PCT" | "MULTIPLE" | "SHARES" | "PRICE",
    startCol = 2,
  ): SoScalarPoint | undefined => {
    let fallbackYearVal: SoScalarPoint | undefined;
    for (let c = startCol; c <= maxCol; c++) {
      if (skipScalarCols.has(c)) continue;
      const cell = rm.get(c);
      const val = parseSoCell(cell, kind, moneyScale, shareScale, sheetLocale, sheetPctDecimalMode, label, disableRowScale);
      if (val !== undefined) {
        const rv = cell?.evaluatedValue ?? cell?.cachedValue;
        const isExplicitPct = Boolean(
          cell?.isPercentFmt || (cell?.numFmt ?? "").includes("%") || (typeof rv === "string" && /%\s*\)?$/.test(cleanText(rv))),
        );
        const pt: SoScalarPoint = {
          val,
          ref: { sheet: sheet.name, address: `${colToLetters(c)}${r}`, label, sourceKind },
          rawNum: typeof rv === "number" ? rv : undefined,
          isExplicitPct,
        };
        const looksLikeYear =
          (kind === "MONEY" || kind === "SHARES") &&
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

    // 1. Multi-period TSA / Stranded Cost Run-Off Schedule
    if (/\b(?:opening|beginning)\s*stranded\s*(?:costs?|overhead)\b/i.test(low)) {
      readSeries(r, rm, label, "MONEY", out.tsaOpenStranded, scStart);
      if (out.tsaOpenStranded.size > 0) {
        domainSignals += 3;
        explicitSoSignals += 2;
        out.hasCoreSoAnchor = true;
      }
    } else if (/\b(?:stranded\s*cost\s*mitigation|mitigation\s*savings?|tsa\s*run[\s-]*off\s*savings?|cost\s*mitigation)\b/i.test(low)) {
      readSeries(r, rm, label, "MONEY", out.tsaMitigation, scStart);
      if (out.tsaMitigation.size > 0) domainSignals += 2;
    } else if (/\b(?:ending|closing|remaining)\s*stranded\s*(?:costs?|overhead)\b/i.test(low)) {
      readSeries(r, rm, label, "MONEY", out.tsaEndStranded, scStart);
      if (out.tsaEndStranded.size > 0) {
        domainSignals += 2;
        explicitSoSignals += 1;
        out.hasCoreSoAnchor = true;
      }
    } else if (/\b(?:tsa\s*(?:fees?|reimbursements?|payments?)|transition\s*services?\s*fees?)\b/i.test(low)) {
      readSeries(r, rm, label, "MONEY", out.tsaFeeSeries, scStart);
      if (out.tsaFeeSeries.size > 0) {
        domainSignals += 2;
        explicitSoSignals += 1;
        out.hasCoreSoAnchor = true;
      }
    }
    // 2. Revenue & EBITDA Carve-Out Split
    else if (/\b(?:parent\s*(?:consolidated\s*|pre[\s-]*spin\s*)?revenues?|consolidated\s*parent\s*revenues?)\b/i.test(low) && !/\b(?:%|pct|growth|margin)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.parentRevenue) out.parentRevenue = v;
    } else if (/\b(?:remainco\s*(?:standalone\s*)?revenues?)\b/i.test(low) && !/\b(?:%|pct|growth|margin)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.remaincoRevenue) {
        out.remaincoRevenue = v;
        domainSignals += 2;
        explicitSoSignals += 2;
        out.hasCoreSoAnchor = true;
      }
    } else if (/\b(?:spinco\s*(?:standalone\s*|carve[\s-]*out\s*)?revenues?)\b/i.test(low) && !/\b(?:%|pct|growth|margin)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.spincoRevenue) {
        out.spincoRevenue = v;
        domainSignals += 2;
        explicitSoSignals += 2;
        out.hasCoreSoAnchor = true;
      }
    } else if (/\b(?:intercompany\s*eliminations?|ic\s*eliminations?)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.intercompanyElim) out.intercompanyElim = v;
    } else if (/\b(?:parent\s*(?:consolidated\s*|pre[\s-]*spin\s*)?(?:adj\.?\s*)?ebitda|consolidated\s*parent\s*ebitda)\b/i.test(low) && !/\b(?:%|pct|margin|multiple|\/)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.parentEbitda) out.parentEbitda = v;
    } else if (/\b(?:remainco\s*(?:standalone\s*|pro\s*forma\s*)?(?:adj\.?\s*)?ebitda)\b/i.test(low) && !/\b(?:%|pct|margin|multiple|\/)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.remaincoStandaloneEbitda) {
        out.remaincoStandaloneEbitda = v;
        domainSignals += 2;
        explicitSoSignals += 2;
        out.hasCoreSoAnchor = true;
      }
    } else if (/\b(?:spinco\s*(?:standalone\s*|carve[\s-]*out\s*|pro\s*forma\s*)?(?:adj\.?\s*)?ebitda)\b/i.test(low) && !/\b(?:%|pct|margin|multiple|\/)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.spincoStandaloneEbitda) {
        out.spincoStandaloneEbitda = v;
        domainSignals += 2;
        explicitSoSignals += 2;
        out.hasCoreSoAnchor = true;
      }
    } else if (/\b(?:total\s*(?:annual\s*)?(?:spin[\s-]*off\s*)?dis[\s-]*synerg(?:y|ies)|total\s*stranded\s*(?:&|and)\s*public[\s-]*co\s*costs?)\b/i.test(low) && !/\b(?:%|pct|capitalized)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.totalDisSynergiesReported) {
        out.totalDisSynergiesReported = v;
        domainSignals += 3;
        explicitSoSignals += 2;
        out.hasCoreSoAnchor = true;
      }
    } else if (/\b(?:capitalized\s*dis[\s-]*synerg(?:y|ies)|pv\s*of\s*dis[\s-]*synerg(?:y|ies))\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.capitalizedDisSynergies) out.capitalizedDisSynergies = v;
    } else if (/\b(?:stranded\s*(?:corporate\s*)?(?:costs?|overhead))\b/i.test(low) && !/\b(?:opening|ending|mitigation|%|pct|capitalized)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.strandedCosts) {
        out.strandedCosts = v;
        domainSignals += 2;
        explicitSoSignals += 2;
        out.hasCoreSoAnchor = true;
      }
    } else if (/\b(?:incremental\s*(?:spinco\s*)?public[\s-]*co(?:mpany)?\s*costs?|standalone\s*public[\s-]*co\s*costs?|spinco\s*standalone\s*costs?)\b/i.test(low) && !/\b(?:%|pct)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.incrementalPublicCoCosts) {
        out.incrementalPublicCoCosts = v;
        domainSignals += 2;
        explicitSoSignals += 1;
      }
    }
    // 3. SpinCo Debt Allocation, Upstream Dividend, RemainCo De-Leveraging & IRS §355
    else if (/\b(?:parent\s*pre[\s-]*spin\s*(?:total\s*)?debt|pre[\s-]*spin\s*parent\s*debt)\b/i.test(low) && !/\b(?:leverage|\/|x)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.parentPreSpinDebt) out.parentPreSpinDebt = v;
    } else if (/\b(?:spinco\s*(?:new\s*|pro\s*forma\s*)?debt(?:\s*raised)?|new\s*spinco\s*debt)\b/i.test(low) && !/\b(?:leverage|\/|x|interest|rate)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.spincoDebtRaised) {
        out.spincoDebtRaised = v;
        domainSignals += 2;
        explicitSoSignals += 2;
        out.hasCoreSoAnchor = true;
      }
    } else if (/\b(?:(?:cash\s*)?dividend\s*upstreamed(?:\s*to\s*(?:remainco|parent))?|upstream\s*(?:cash\s*)?dividend|spinco\s*special\s*dividend(?:\s*to\s*parent)?)\b|(?:^|[^A-Za-z0-9_])§?\s*361\s*boot\s*dividend\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.upstreamDividendToRemainco) {
        out.upstreamDividendToRemainco = v;
        domainSignals += 3;
        explicitSoSignals += 2;
        out.hasCoreSoAnchor = true;
      }
    } else if (/\b(?:spinco\s*retained\s*cash|spinco\s*starting\s*cash|cash\s*retained\s*at\s*spinco)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.spincoRetainedCash) out.spincoRetainedCash = v;
    } else if (/\b(?:one[\s-]*time\s*separation\s*costs?|dis[\s-]*synergy\s*one[\s-]*time\s*costs?)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.oneTimeSeparationCosts) out.oneTimeSeparationCosts = v;
    } else if (/\b(?:spinco\s*separation\s*fees?|separation\s*(?:&|and)?\s*financing\s*fees?|spin[\s-]*off\s*fees?)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.separationFees) out.separationFees = v;
    } else if (/\b(?:remainco\s*(?:pro\s*forma|pf)\s*debt)\b/i.test(low) && !/\b(?:leverage|\/|x)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.remaincoPfDebtReported) out.remaincoPfDebtReported = v;
    } else if (/\b(?:remainco\s*(?:pro\s*forma|pf)\s*(?:gross\s*)?leverage|remainco\s*debt\s*\/\s*ebitda)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.remaincoPfLeverageReported) out.remaincoPfLeverageReported = v;
    } else if (/\b(?:spinco\s*(?:pro\s*forma|pf)\s*(?:gross\s*)?leverage|spinco\s*debt\s*\/\s*ebitda)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.spincoPfLeverageReported) out.spincoPfLeverageReported = v;
    } else if (/\b(?:parent\s*tax\s*basis\s*in\s*spinco|spinco\s*tax\s*basis|inside\s*tax\s*basis)\b|(?:^|[^A-Za-z0-9_])§?\s*355\s*tax\s*basis\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.parentTaxBasisInSpinco) {
        out.parentTaxBasisInSpinco = v;
        domainSignals += 3;
        explicitSoSignals += 2;
        out.hasCoreSoAnchor = true;
      }
    } else if (/\b(?:distributed\s*(?:spinco\s*)?(?:ownership|stake)|spinco\s*distributed\s*(?:%|ownership|stake))\b|(?:^|[^A-Za-z0-9_])§?\s*355\s*distributed\s*(?:%|stake)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "PCT", scStart);
      if (v && !out.distributedOwnershipPct) {
        out.distributedOwnershipPct = v;
        domainSignals += 2;
        explicitSoSignals += 2;
        out.hasCoreSoAnchor = true;
      }
    } else if (/\b(?:retained\s*(?:spinco\s*)?(?:ownership|stake)|parent\s*retained\s*(?:spinco\s*)?stake)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "PCT", scStart);
      if (v && !out.retainedOwnershipPct) out.retainedOwnershipPct = v;
    }
    // 4. Spin-Off SOTP Valuation Re-Rating & Share Distribution Ratio
    else if (/\b(?:parent\s*pre[\s-]*spin\s*(?:enterprise\s*value|ev)|pre[\s-]*spin\s*parent\s*ev)\b/i.test(low) && !/\b(?:multiple|\/|ebitda)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.parentPreSpinEv) out.parentPreSpinEv = v;
    } else if (/\b(?:remainco\s*(?:ev\s*\/\s*ebitda\s*)?multiple|remainco\s*target\s*multiple)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.remaincoMultipleX) out.remaincoMultipleX = v;
    } else if (/\b(?:spinco\s*(?:ev\s*\/\s*ebitda\s*)?multiple|spinco\s*target\s*multiple)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.spincoMultipleX) out.spincoMultipleX = v;
    } else if (/\b(?:remainco\s*(?:implied\s*)?(?:enterprise\s*value|ev))\b/i.test(low) && !/\b(?:multiple|\/|ebitda)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.remaincoImpliedEvReported) out.remaincoImpliedEvReported = v;
    } else if (/\b(?:spinco\s*(?:implied\s*)?(?:enterprise\s*value|ev))\b/i.test(low) && !/\b(?:multiple|\/|ebitda)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.spincoImpliedEvReported) out.spincoImpliedEvReported = v;
    } else if (/\b(?:combined\s*post[\s-]*spin\s*(?:enterprise\s*value|ev)|total\s*post[\s-]*spin\s*ev|sum[\s-]*of[\s-]*the[\s-]*parts\s*post[\s-]*spin\s*ev)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.combinedPostSpinEvReported) out.combinedPostSpinEvReported = v;
    } else if (/\b(?:implied\s*(?:spin[\s-]*off|sotp)\s*uplift|spin[\s-]*off\s*value\s*creation)\b/i.test(low) && !/\b(?:%|pct)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.sotpUpliftReported) out.sotpUpliftReported = v;
    } else if (/\b(?:parent\s*(?:diluted\s*)?shares(?:\s*outstanding)?)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "SHARES", scStart);
      if (v && !out.parentDilutedShares) out.parentDilutedShares = v;
    } else if (/\b(?:(?:spin[\s-]*off\s*)?distribution\s*ratio|spinco\s*shares?\s*per\s*parent\s*share)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.distributionRatio) {
        out.distributionRatio = v;
        domainSignals += 2;
        explicitSoSignals += 1;
      }
    } else if (/\b(?:spinco\s*shares?\s*distributed|distributed\s*spinco\s*shares?)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "SHARES", scStart);
      if (v && !out.spincoSharesDistributedReported) out.spincoSharesDistributedReported = v;
    }
  }

  // RT128-14: Pair-aware ownership reconciliation (handles BOTH two unformatted rows AND one formatted % + one unformatted whole % like 98% + 2)!
  if (out.distributedOwnershipPct && out.retainedOwnershipPct) {
    const d = out.distributedOwnershipPct;
    const rt = out.retainedOwnershipPct;
    const curSum = d.val + rt.val;
    if (!d.isExplicitPct && !rt.isExplicitPct && d.rawNum !== undefined && rt.rawNum !== undefined) {
      const rawSum = d.rawNum + rt.rawNum;
      if (Math.abs(rawSum - 100) < Math.abs(curSum - 100) && Math.abs(rawSum - 100) <= 1.0) {
        d.val = d.rawNum;
        rt.val = rt.rawNum;
      }
    } else if (d.isExplicitPct && !rt.isExplicitPct && rt.rawNum !== undefined) {
      const mixedSum = d.val + rt.rawNum;
      if (Math.abs(mixedSum - 100) < Math.abs(curSum - 100) && Math.abs(mixedSum - 100) <= 1.0) {
        rt.val = rt.rawNum;
      }
    } else if (!d.isExplicitPct && rt.isExplicitPct && d.rawNum !== undefined) {
      const mixedSum = d.rawNum + rt.val;
      if (Math.abs(mixedSum - 100) < Math.abs(curSum - 100) && Math.abs(mixedSum - 100) <= 1.0) {
        d.val = d.rawNum;
      }
    }
  }

  out.score = domainSignals;
  out.explicitSoSignals = explicitSoSignals;
  return out;
}

function mergeComplementarySpinoffSheets(
  cands: ParsedSoSheet[],
  warningsOut: string[],
): ParsedSoSheet | undefined {
  const sorted = [...cands].sort((a, b) => b.score - a.score);
  if (sorted.length === 0 || sorted[0]!.score <= 0) return undefined;
  const primary = sorted[0]!;
  for (let i = 1; i < sorted.length; i++) {
    const sec = sorted[i]!;
    if (sec.score < 2 && !sec.hasCoreSoAnchor) continue;
    if (sec.currency !== primary.currency) {
      warningsOut.push(
        `Skipped merging secondary schedule "${sec.sheetName}" (${sec.currency}) into primary "${primary.sheetName}" (${primary.currency}) due to currency mismatch.`,
      );
      continue;
    }
    // RT128-15: Merge each TSA map per-key instead of wiping primary tsaFeeSeries / tsaEndStranded!
    if (primary.periodCols.length === 0 && sec.periodCols.length > 0) {
      primary.periodCols = sec.periodCols;
    }
    for (const [k, v] of sec.tsaOpenStranded.entries()) if (!primary.tsaOpenStranded.has(k)) primary.tsaOpenStranded.set(k, v);
    for (const [k, v] of sec.tsaMitigation.entries()) if (!primary.tsaMitigation.has(k)) primary.tsaMitigation.set(k, v);
    for (const [k, v] of sec.tsaEndStranded.entries()) if (!primary.tsaEndStranded.has(k)) primary.tsaEndStranded.set(k, v);
    for (const [k, v] of sec.tsaFeeSeries.entries()) if (!primary.tsaFeeSeries.has(k)) primary.tsaFeeSeries.set(k, v);
    const fields = [
      "parentRevenue", "remaincoRevenue", "spincoRevenue", "intercompanyElim",
      "parentEbitda", "remaincoStandaloneEbitda", "spincoStandaloneEbitda",
      "strandedCosts", "incrementalPublicCoCosts", "totalDisSynergiesReported",
      "parentPreSpinDebt", "spincoDebtRaised", "upstreamDividendToRemainco", "spincoRetainedCash", "separationFees",
      "remaincoPfDebtReported", "remaincoPfLeverageReported", "spincoPfLeverageReported",
      "parentTaxBasisInSpinco", "distributedOwnershipPct", "retainedOwnershipPct",
      "parentPreSpinEv", "remaincoMultipleX", "spincoMultipleX", "remaincoImpliedEvReported", "spincoImpliedEvReported",
      "capitalizedDisSynergies", "oneTimeSeparationCosts", "combinedPostSpinEvReported", "sotpUpliftReported",
      "parentDilutedShares", "distributionRatio", "spincoSharesDistributedReported",
    ] as const;
    for (const f of fields) {
      if (!primary[f] && sec[f]) primary[f] = sec[f];
    }
    if (sec.errorRefs.length > 0) primary.errorRefs.push(...sec.errorRefs);
    if (sec.hasCoreSoAnchor) primary.hasCoreSoAnchor = true;
    primary.explicitSoSignals += sec.explicitSoSignals;
    primary.score += sec.score;
  }
  return primary;
}

function extractPdfSpinoff(
  pdfDoc: PdfExtractionResult,
  forcedCurrency: string | undefined,
  warningsOut: string[],
): ParsedSoSheet | undefined {
  const cands: ParsedSoSheet[] = [];
  const pageCounts = new Map<number, number>();
  for (const tbl of pdfDoc.tables) pageCounts.set(tbl.page, (pageCounts.get(tbl.page) ?? 0) + 1);
  const pageSeen = new Map<number, number>();
  for (const tbl of pdfDoc.tables) {
    const bannerText = `${tbl.title} ${tbl.bannerText ?? ""} ${tbl.headers.join(" ")}`;
    const currency = (forcedCurrency || detectCurrencyFromText(bannerText) || "USD").toUpperCase();
    const idxOnPage = (pageSeen.get(tbl.page) ?? 0) + 1;
    pageSeen.set(tbl.page, idxOnPage);
    // RT128-20: Disambiguate sheetName when multiple tables exist on the same PDF page!
    const sheetName = (pageCounts.get(tbl.page) ?? 1) > 1 ? `Page_${tbl.page}_T${idxOnPage}` : `Page_${tbl.page}`;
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
      (/^(?:line\s*item|metric|item|description|label|account|category|particulars|caption|summary|entity)$/i.test(firstHdr) ||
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
    cands.push(extractSheetSpinoff(synthSheet, currency, { disableBannerScale: true, sourceKind: "pdf" }));
  }
  return mergeComplementarySpinoffSheets(cands, warningsOut);
}

export function runSpinoffCarveoutAudit(
  input: SpinoffCarveoutInput,
  options?: SpinoffCarveoutOptions,
): SpinoffCarveoutReport {
  const evaluatedAtIso = new Date().toISOString();
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "workbook";
  const maxDisSynergyPct = options?.maxDisSynergyPct ?? 5.0;
  const maxSpincoLeverageX = options?.maxSpincoLeverageX ?? 4.5;
  const enforceSection355 = options?.taxFreeSection355 ?? true;
  const warnings: string[] = [];

  let best: ParsedSoSheet | undefined;
  if (input.xlsxModel) {
    const visibleSheets = input.xlsxModel.sheets.filter((s) => !s.hidden);
    const activeSheets = visibleSheets.length > 0 ? visibleSheets : input.xlsxModel.sheets;
    const cands = activeSheets.map((s) => extractSheetSpinoff(s, options?.currency));
    best = mergeComplementarySpinoffSheets(cands, warnings);
  }

  if ((!best || !best.hasCoreSoAnchor || best.explicitSoSignals < 2 || best.score < 3) && input.pdfDoc) {
    const pdfCand = extractPdfSpinoff(input.pdfDoc, options?.currency, warnings);
    if (pdfCand && pdfCand.hasCoreSoAnchor && pdfCand.explicitSoSignals >= 2 && pdfCand.score >= 3) {
      best = pdfCand;
    }
  }

  const baseMetrics: SpinoffMetrics = {
    currency: (options?.currency || best?.currency || "USD").toUpperCase(),
    spinoffScore: 0,
    spinoffGrade: "N/A",
  };

  if (!best || !best.hasCoreSoAnchor || best.explicitSoSignals < 2 || best.score < 3) {
    return {
      engine: "Crossfoot Corporate Spin-Off, Tax-Free §355 Carve-Out, Stranded Costs & TSA Audit Engine",
      version: CROSSFOOT_VERSION,
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      metrics: baseMetrics,
      tsaSchedule: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No Institutional Corporate Spin-Off, §355 Carve-Out, RemainCo / SpinCo, or TSA schedule detected."],
    };
  }

  const ccy = baseMetrics.currency;
  const checks: SpinoffAuditCheck[] = [];
  let seq = 1;
  const nextId = () => `SO-${seq++}`;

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
      kind: "SO_EVAL_ERROR",
      sheetName: best.sheetName,
      category: "Formula Integrity",
      title: `Spreadsheet Formula Errors Detected on Spin-Off Carve-Out Schedule (${best.errorRefs.length})`,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Fail-closed gate: ${uniq.map((e) => `${e.ref.sheet}!${e.ref.address} (${e.code})`).join(", ")}.`,
      refs: uniq.map((e) => e.ref),
    });
  }

  // 1. Revenue & EBITDA Carve-Out Split + Dis-Synergy Footing
  const pRev = best.parentRevenue?.val;
  const rRev = best.remaincoRevenue?.val;
  const sRev = best.spincoRevenue?.val;
  const icElim = best.intercompanyElim?.val ?? 0;
  baseMetrics.parentRevenue = pRev;
  baseMetrics.remaincoRevenue = rRev;
  baseMetrics.spincoRevenue = sRev;
  baseMetrics.intercompanyElim = best.intercompanyElim?.val;

  if (pRev !== undefined && rRev !== undefined && sRev !== undefined) {
    const sumRev = rRev + sRev + icElim;
    const diff = pRev - sumRev;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(pRev), Math.abs(sumRev)));
    checks.push({
      id: nextId(),
      kind: "SO_SPLIT_FOOTING",
      sheetName: best.parentRevenue!.ref.sheet,
      category: "Carve-Out Revenue Split",
      title: "Revenue Carve-Out Footing (RemainCo + SpinCo + Intercompany Elim === Parent Consolidated Revenue)",
      expectedValue: sumRev,
      actualValue: pRev,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `RemainCo (${formatSpinoffMoney(rRev, ccy)}) + SpinCo (${formatSpinoffMoney(sRev, ccy)})${best.intercompanyElim ? ` + Elim (${formatSpinoffMoney(icElim, ccy)})` : ""} = ${formatSpinoffMoney(sumRev, ccy)} vs Parent (${formatSpinoffMoney(pRev, ccy)}).`,
      refs: [best.remaincoRevenue!.ref, best.spincoRevenue!.ref, ...(best.intercompanyElim ? [best.intercompanyElim.ref] : []), best.parentRevenue!.ref],
    });
  }

  // RT128-16: Preserve relative signs on mixed-sign dis-synergy components (cost offsets/credits); only normalize all-negative outflow conventions!
  const rawStranded = best.strandedCosts?.val;
  const rawIncPubCo = best.incrementalPublicCoCosts?.val;
  const bothDisNeg =
    rawStranded !== undefined && rawStranded < 0 && (rawIncPubCo === undefined || rawIncPubCo <= 0);
  const stranded = rawStranded !== undefined ? (bothDisNeg ? Math.abs(rawStranded) : rawStranded) : undefined;
  const incPubCo = rawIncPubCo !== undefined ? (bothDisNeg ? Math.abs(rawIncPubCo) : rawIncPubCo) : undefined;
  const compDisSyn =
    stranded !== undefined || incPubCo !== undefined ? (stranded ?? 0) + (incPubCo ?? 0) : undefined;
  const repDisSynNorm =
    best.totalDisSynergiesReported !== undefined
      ? bothDisNeg || best.totalDisSynergiesReported.val < 0 && (compDisSyn ?? 0) >= 0
        ? Math.abs(best.totalDisSynergiesReported.val)
        : best.totalDisSynergiesReported.val
      : undefined;
  const canonicalDisSyn = compDisSyn ?? repDisSynNorm;

  baseMetrics.strandedCosts = stranded;
  baseMetrics.incrementalPublicCoCosts = incPubCo;
  baseMetrics.totalDisSynergies = canonicalDisSyn;

  if (compDisSyn !== undefined && best.totalDisSynergiesReported && repDisSynNorm !== undefined) {
    const diff = repDisSynNorm - compDisSyn;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(compDisSyn), Math.abs(repDisSynNorm)));
    checks.push({
      id: nextId(),
      kind: "SO_DIS_SYNERGY_TSA",
      sheetName: best.totalDisSynergiesReported.ref.sheet,
      category: "Dis-Synergies",
      title: "Total Annual Dis-Synergies Footing (Stranded Costs + Incremental Public-Co Costs === Total Dis-Synergies)",
      expectedValue: compDisSyn,
      actualValue: repDisSynNorm,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Stranded (${formatSpinoffMoney(stranded ?? 0, ccy)}) + Public-Co (${formatSpinoffMoney(incPubCo ?? 0, ccy)}) = ${formatSpinoffMoney(compDisSyn, ccy)} vs Stated (${formatSpinoffMoney(repDisSynNorm, ccy)}).`,
      refs: [...(best.strandedCosts ? [best.strandedCosts.ref] : []), ...(best.incrementalPublicCoCosts ? [best.incrementalPublicCoCosts.ref] : []), best.totalDisSynergiesReported.ref],
    });
  }

  const pEbitda = best.parentEbitda?.val;
  const rEbitda = best.remaincoStandaloneEbitda?.val;
  const sEbitda = best.spincoStandaloneEbitda?.val;
  baseMetrics.parentEbitda = pEbitda;
  baseMetrics.remaincoStandaloneEbitda = rEbitda;
  baseMetrics.spincoStandaloneEbitda = sEbitda;

  const disSynRefs = [
    ...(best.totalDisSynergiesReported ? [best.totalDisSynergiesReported.ref] : []),
    ...(best.strandedCosts ? [best.strandedCosts.ref] : []),
    ...(best.incrementalPublicCoCosts ? [best.incrementalPublicCoCosts.ref] : []),
  ];

  let standaloneAlreadyDeductsDisSyn = false;
  if (pEbitda !== undefined && rEbitda !== undefined && sEbitda !== undefined) {
    const disSynAmt = canonicalDisSyn ?? 0;
    const expectedCombinedStandalone = pEbitda - disSynAmt;
    const actualCombinedStandalone = rEbitda + sEbitda;
    const diff = actualCombinedStandalone - expectedCombinedStandalone;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(pEbitda), Math.abs(actualCombinedStandalone)));
    if (ok && disSynAmt > 0) standaloneAlreadyDeductsDisSyn = true;
    checks.push({
      id: nextId(),
      kind: "SO_SPLIT_FOOTING",
      sheetName: best.parentEbitda!.ref.sheet,
      category: "Carve-Out EBITDA Bridge",
      title: "Standalone EBITDA Carve-Out Bridge (RemainCo + SpinCo Standalone EBITDA === Parent EBITDA − Dis-Synergies)",
      expectedValue: expectedCombinedStandalone,
      actualValue: actualCombinedStandalone,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `RemainCo (${formatSpinoffMoney(rEbitda, ccy)}) + SpinCo (${formatSpinoffMoney(sEbitda, ccy)}) = ${formatSpinoffMoney(actualCombinedStandalone, ccy)} vs Parent (${formatSpinoffMoney(pEbitda, ccy)}) − Dis-Synergies (${formatSpinoffMoney(disSynAmt, ccy)}) = ${formatSpinoffMoney(expectedCombinedStandalone, ccy)}.`,
      refs: [best.parentEbitda!.ref, best.remaincoStandaloneEbitda!.ref, best.spincoStandaloneEbitda!.ref, ...disSynRefs],
    });

    if (pEbitda > 0 && canonicalDisSyn !== undefined) {
      const dragPct = (canonicalDisSyn / pEbitda) * 100;
      baseMetrics.disSynergyDragPct = dragPct;
      if (dragPct > maxDisSynergyPct) {
        checks.push({
          id: nextId(),
          kind: "SO_DIS_SYNERGY_TSA",
          sheetName: best.parentEbitda!.ref.sheet,
          category: "Dis-Synergies",
          title: `Elevated Annual Dis-Synergy Drag Watch (${dragPct.toFixed(1)}% > ${maxDisSynergyPct.toFixed(1)}% of Parent EBITDA)`,
          expectedValue: maxDisSynergyPct,
          actualValue: dragPct,
          variance: dragPct - maxDisSynergyPct,
          unit: "PCT",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          detail: `Annual stranded & public-company dis-synergies (${formatSpinoffMoney(canonicalDisSyn, ccy)}) consume ${dragPct.toFixed(1)}% of Parent EBITDA (${formatSpinoffMoney(pEbitda, ccy)}).`,
          refs: [best.parentEbitda!.ref, ...disSynRefs],
        });
      }
    }
  }

  // 2. Multi-Period TSA & Stranded Cost Mitigation Roll-Forward (RT128-04 & RT128-15: preserve signed op/end & clear prevTsaEnd on gaps!)
  const tsaSchedule: SpinoffTsaPeriod[] = [];
  const tsaCols = new Set<number>([
    ...best.tsaOpenStranded.keys(),
    ...best.tsaMitigation.keys(),
    ...best.tsaEndStranded.keys(),
    ...best.tsaFeeSeries.keys(),
  ]);
  const orderedTsaCols = [...tsaCols].sort((a, b) => a - b);
  const colLabelByCol = new Map(best.periodCols.map((p) => [p.col, p.label]));

  let prevTsaEnd: SoSeriesPoint | undefined;
  for (const col of orderedTsaCols) {
    const pLabel = colLabelByCol.get(col) ?? `Col ${colToLetters(col)}`;
    const op = best.tsaOpenStranded.get(col);
    const mit = best.tsaMitigation.get(col);
    const end = best.tsaEndStranded.get(col);
    const fee = best.tsaFeeSeries.get(col);

    const opVal = op?.val;
    const mitAbs = mit !== undefined ? Math.abs(mit.val) : undefined;
    const endVal = end?.val;

    if (prevTsaEnd && op && opVal !== undefined) {
      const diff = opVal - prevTsaEnd.val;
      const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(prevTsaEnd.val), Math.abs(opVal)));
      checks.push({
        id: nextId(),
        kind: "SO_DIS_SYNERGY_TSA",
        sheetName: op.ref.sheet,
        category: "TSA Run-Off",
        title: `${pLabel} — Stranded Cost Opening Continuity (Opening_t === Prior Ending)`,
        expectedValue: prevTsaEnd.val,
        actualValue: opVal,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${pLabel} Opening Stranded (${formatSpinoffMoney(opVal, ccy)}) vs Prior Ending (${formatSpinoffMoney(prevTsaEnd.val, ccy)}).`,
        refs: [prevTsaEnd.ref, op.ref],
      });
    }

    if (op && mit && end && opVal !== undefined && mitAbs !== undefined && endVal !== undefined) {
      const expEnd = opVal - mitAbs;
      const diff = endVal - expEnd;
      const rollOk = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(opVal), Math.abs(endVal)));
      const nonNegOk = endVal >= -localMoneyTol(Math.max(Math.abs(opVal), 1));
      const ok = rollOk && nonNegOk;
      checks.push({
        id: nextId(),
        kind: "SO_DIS_SYNERGY_TSA",
        sheetName: end.ref.sheet,
        category: "TSA Run-Off",
        title: `${pLabel} — Stranded Cost Mitigation Roll-Forward (Opening − Mitigation === Ending)`,
        expectedValue: expEnd,
        actualValue: endVal,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${pLabel}: ${formatSpinoffMoney(opVal, ccy)} − ${formatSpinoffMoney(mitAbs, ccy)} = ${formatSpinoffMoney(expEnd, ccy)} vs Stated ${formatSpinoffMoney(endVal, ccy)}${!nonNegOk ? " — negative ending stranded cost balance!" : "."}`,
        refs: [op.ref, mit.ref, end.ref],
      });
    }

    tsaSchedule.push({
      periodLabel: pLabel,
      col,
      openingStranded: opVal,
      mitigationSavings: mitAbs,
      endingStranded: endVal,
      tsaFee: fee ? Math.abs(fee.val) : undefined,
    });
    // RT128-15: Always update prevTsaEnd (clearing to undefined on missing intermediate periods) so gaps never falsely link Year 1 -> Year 3!
    prevTsaEnd = end;
  }

  // 3. SpinCo Debt Allocation, RemainCo De-Leveraging & IRS §355 / §361 Tax-Free Proofs (RT128-02, RT128-03, RT128-09!)
  const spinDebt = best.spincoDebtRaised ? Math.abs(best.spincoDebtRaised.val) : undefined;
  const upstreamDiv = best.upstreamDividendToRemainco?.val;
  const spinCash = best.spincoRetainedCash ? best.spincoRetainedCash.val : 0;
  const sepFees = best.separationFees ? best.separationFees.val : 0;
  const parentDebt = best.parentPreSpinDebt ? Math.abs(best.parentPreSpinDebt.val) : undefined;

  baseMetrics.parentPreSpinDebt = parentDebt;
  baseMetrics.spincoDebtRaised = spinDebt;
  baseMetrics.upstreamDividendToRemainco = upstreamDiv;
  baseMetrics.spincoRetainedCash = best.spincoRetainedCash ? spinCash : undefined;
  baseMetrics.separationFees = best.separationFees ? sepFees : undefined;

  if (spinDebt !== undefined && upstreamDiv !== undefined) {
    const usesOfSpinDebt = upstreamDiv + spinCash + sepFees;
    const diff = spinDebt - usesOfSpinDebt;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(spinDebt, Math.abs(usesOfSpinDebt)));
    checks.push({
      id: nextId(),
      kind: "SO_DEBT_TAX355",
      sheetName: best.spincoDebtRaised!.ref.sheet,
      category: "SpinCo Financing",
      title: "SpinCo Debt Proceeds Allocation (Upstream Dividend + Retained Cash + Separation Fees === SpinCo Debt Raised)",
      expectedValue: usesOfSpinDebt,
      actualValue: spinDebt,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Upstream Dividend (${formatSpinoffMoney(upstreamDiv, ccy)}) + Retained Cash (${formatSpinoffMoney(spinCash, ccy)}) + Fees (${formatSpinoffMoney(sepFees, ccy)}) = ${formatSpinoffMoney(usesOfSpinDebt, ccy)} vs SpinCo Debt (${formatSpinoffMoney(spinDebt, ccy)}).`,
      refs: [best.spincoDebtRaised!.ref, best.upstreamDividendToRemainco!.ref, ...(best.spincoRetainedCash ? [best.spincoRetainedCash.ref] : []), ...(best.separationFees ? [best.separationFees.ref] : [])],
    });
  }

  // RemainCo Pro Forma Debt & Leverage (RT128-09: do NOT clamp parentDebt - upstreamDiv to 0; preserve signed net debt / excess cash!)
  const compRemaincoDebt =
    parentDebt !== undefined && upstreamDiv !== undefined ? parentDebt - upstreamDiv : undefined;
  const canonicalRemaincoDebt = compRemaincoDebt ?? best.remaincoPfDebtReported?.val;
  baseMetrics.remaincoPfDebt = canonicalRemaincoDebt;

  if (compRemaincoDebt !== undefined && best.remaincoPfDebtReported) {
    const repRd = best.remaincoPfDebtReported.val;
    const diff = repRd - compRemaincoDebt;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(parentDebt!, Math.abs(repRd), Math.abs(compRemaincoDebt)));
    checks.push({
      id: nextId(),
      kind: "SO_DEBT_TAX355",
      sheetName: best.remaincoPfDebtReported.ref.sheet,
      category: "RemainCo De-Leveraging",
      title: "RemainCo Pro Forma Debt Proof (Parent Pre-Spin Debt − Upstream SpinCo Dividend === RemainCo PF Debt)",
      expectedValue: compRemaincoDebt,
      actualValue: repRd,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Parent Debt (${formatSpinoffMoney(parentDebt!, ccy)}) − Upstream Dividend (${formatSpinoffMoney(upstreamDiv!, ccy)}) = ${formatSpinoffMoney(compRemaincoDebt, ccy)} vs Stated (${formatSpinoffMoney(repRd, ccy)}).`,
      refs: [best.parentPreSpinDebt!.ref, best.upstreamDividendToRemainco!.ref, best.remaincoPfDebtReported.ref],
    });
  }

  if (canonicalRemaincoDebt !== undefined && rEbitda !== undefined && rEbitda > 0) {
    const rLev = canonicalRemaincoDebt / rEbitda;
    baseMetrics.remaincoPfLeverageX = rLev;
    if (best.remaincoPfLeverageReported) {
      const diff = best.remaincoPfLeverageReported.val - rLev;
      const ok = Math.abs(diff) <= multTol;
      checks.push({
        id: nextId(),
        kind: "SO_DEBT_TAX355",
        sheetName: best.remaincoPfLeverageReported.ref.sheet,
        category: "RemainCo De-Leveraging",
        title: "RemainCo Pro Forma Leverage Proof (RemainCo PF Debt ÷ RemainCo Standalone EBITDA)",
        expectedValue: rLev,
        actualValue: best.remaincoPfLeverageReported.val,
        variance: diff,
        unit: "MULTIPLE",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${formatSpinoffMoney(canonicalRemaincoDebt, ccy)} ÷ ${formatSpinoffMoney(rEbitda, ccy)} = ${rLev.toFixed(2)}× vs Stated ${best.remaincoPfLeverageReported.val.toFixed(2)}×.`,
        refs: [
          ...(best.remaincoPfDebtReported ? [best.remaincoPfDebtReported.ref] : []),
          ...(best.parentPreSpinDebt ? [best.parentPreSpinDebt.ref] : []),
          ...(best.upstreamDividendToRemainco ? [best.upstreamDividendToRemainco.ref] : []),
          best.remaincoStandaloneEbitda!.ref,
          best.remaincoPfLeverageReported.ref,
        ],
      });
    }
  }

  if (spinDebt !== undefined && sEbitda !== undefined && sEbitda > 0) {
    const sLev = spinDebt / sEbitda;
    baseMetrics.spincoPfLeverageX = sLev;
    if (best.spincoPfLeverageReported) {
      const diff = best.spincoPfLeverageReported.val - sLev;
      const ok = Math.abs(diff) <= multTol;
      checks.push({
        id: nextId(),
        kind: "SO_DEBT_TAX355",
        sheetName: best.spincoPfLeverageReported.ref.sheet,
        category: "SpinCo Financing",
        title: "SpinCo Pro Forma Leverage Proof (SpinCo Debt ÷ SpinCo Standalone EBITDA)",
        expectedValue: sLev,
        actualValue: best.spincoPfLeverageReported.val,
        variance: diff,
        unit: "MULTIPLE",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${formatSpinoffMoney(spinDebt, ccy)} ÷ ${formatSpinoffMoney(sEbitda, ccy)} = ${sLev.toFixed(2)}× vs Stated ${best.spincoPfLeverageReported.val.toFixed(2)}×.`,
        refs: [best.spincoDebtRaised!.ref, best.spincoStandaloneEbitda!.ref, best.spincoPfLeverageReported.ref],
      });
    }
    if (sLev > maxSpincoLeverageX) {
      checks.push({
        id: nextId(),
        kind: "SO_DEBT_TAX355",
        sheetName: best.spincoDebtRaised!.ref.sheet,
        category: "SpinCo Financing",
        title: `Elevated SpinCo Starting Leverage Watch (${sLev.toFixed(2)}× > ${maxSpincoLeverageX.toFixed(2)}×)`,
        expectedValue: maxSpincoLeverageX,
        actualValue: sLev,
        variance: sLev - maxSpincoLeverageX,
        unit: "MULTIPLE",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `SpinCo starting leverage (${sLev.toFixed(2)}×) exceeds institutional spin-off credit threshold (${maxSpincoLeverageX.toFixed(2)}×).`,
        refs: [best.spincoDebtRaised!.ref, best.spincoStandaloneEbitda!.ref],
      });
    }
  }

  // IRS §361(b) Tax-Free Basis Boot Cap Proof (RT128-02 & RT128-09: gate on enforceSection355 & ignore negative downstream equity injections!)
  const taxBasis = best.parentTaxBasisInSpinco?.val;
  baseMetrics.parentTaxBasisInSpinco = taxBasis;
  if (taxBasis !== undefined && upstreamDiv !== undefined && enforceSection355) {
    const bootAmt = Math.max(0, upstreamDiv);
    const excessBoot = Math.max(0, bootAmt - taxBasis);
    baseMetrics.excessBootAmount = excessBoot;
    const ok = bootAmt <= taxBasis + covenantMoneyTol(Math.max(Math.abs(taxBasis), bootAmt));
    checks.push({
      id: nextId(),
      kind: "SO_DEBT_TAX355",
      sheetName: best.parentTaxBasisInSpinco!.ref.sheet,
      category: "IRS §355 / §361 Tax",
      title: "IRS §361(b) Tax-Free Upstream Dividend Basis Cap (Upstream Dividend <= Parent Tax Basis in SpinCo)",
      expectedValue: taxBasis,
      actualValue: bootAmt,
      variance: bootAmt - taxBasis,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: ok
        ? `Upstream Dividend (${formatSpinoffMoney(bootAmt, ccy)}) <= Parent Tax Basis (${formatSpinoffMoney(taxBasis, ccy)}) — qualifies for tax-free §361(b) boot purge.`
        : `Upstream Dividend (${formatSpinoffMoney(bootAmt, ccy)}) EXCEEDS Parent Tax Basis (${formatSpinoffMoney(taxBasis, ccy)}) by ${formatSpinoffMoney(excessBoot, ccy)} — triggers taxable §361(b) corporate gain!`,
      refs: [best.upstreamDividendToRemainco!.ref, best.parentTaxBasisInSpinco!.ref],
    });
  }

  // IRS §355(a)(1)(D) >= 80.0% Control Distribution Test & Ownership Footing (RT128-03: strict [0, 100] bounds!)
  const distPct = best.distributedOwnershipPct?.val;
  const retPct = best.retainedOwnershipPct?.val;
  baseMetrics.distributedOwnershipPct = distPct;
  baseMetrics.retainedOwnershipPct = retPct;
  if (distPct !== undefined && retPct !== undefined) {
    const sumPct = distPct + retPct;
    const inBounds = distPct >= -1e-6 && distPct <= 100 + 1e-6 && retPct >= -1e-6 && retPct <= 100 + 1e-6;
    const ok = inBounds && Math.abs(sumPct - 100) <= pctTol;
    checks.push({
      id: nextId(),
      kind: "SO_DEBT_TAX355",
      sheetName: best.distributedOwnershipPct!.ref.sheet,
      category: "IRS §355 / §361 Tax",
      title: "SpinCo Ownership Split Footing (Distributed Stake % + Retained Stake % === 100.0%)",
      expectedValue: 100,
      actualValue: sumPct,
      variance: sumPct - 100,
      unit: "PCT",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Distributed (${distPct.toFixed(1)}%) + Retained (${retPct.toFixed(1)}%) = ${sumPct.toFixed(1)}% vs 100.0%${!inBounds ? " — out-of-bounds ownership (<0% or >100%)!" : "."}`,
      refs: [best.distributedOwnershipPct!.ref, best.retainedOwnershipPct!.ref],
    });
  }
  if (distPct !== undefined && enforceSection355) {
    const ok = distPct + 1e-6 >= 80.0 && distPct <= 100 + 1e-6;
    checks.push({
      id: nextId(),
      kind: "SO_DEBT_TAX355",
      sheetName: best.distributedOwnershipPct!.ref.sheet,
      category: "IRS §355 / §361 Tax",
      title: "IRS §355(a)(1)(D) Control Distribution Test (80.0% <= Distributed SpinCo Ownership <= 100.0%)",
      expectedValue: 80.0,
      actualValue: distPct,
      variance: distPct - 80.0,
      unit: "PCT",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: ok
        ? `Distributed SpinCo Stake (${distPct.toFixed(1)}%) satisfies IRS §355(a)(1)(D) [80.0%, 100.0%] control threshold.`
        : distPct > 100 + 1e-6
          ? `Distributed SpinCo Stake (${distPct.toFixed(1)}%) exceeds 100.0% — impossible ownership distribution!`
          : `Distributed SpinCo Stake (${distPct.toFixed(1)}%) is BELOW 80.0% — FAILS IRS §355(a)(1)(D) tax-free spin-off control test!`,
      refs: [best.distributedOwnershipPct!.ref],
    });
  }

  // 4. Spin-Off SOTP Valuation Re-Rating & Share Distribution Ratio Proofs (RT128-08 & RT128-22!)
  const rMult = best.remaincoMultipleX?.val;
  const sMult = best.spincoMultipleX?.val;
  if (rMult !== undefined && rMult < 0) warnings.push(`Negative RemainCo EV/EBITDA multiple (${rMult.toFixed(2)}×) detected.`);
  if (sMult !== undefined && sMult < 0) warnings.push(`Negative SpinCo EV/EBITDA multiple (${sMult.toFixed(2)}×) detected.`);
  const compRemaincoEv = rEbitda !== undefined && rMult !== undefined ? rEbitda * rMult : undefined;
  const compSpincoEv = sEbitda !== undefined && sMult !== undefined ? sEbitda * sMult : undefined;
  const canonicalRemaincoEv = compRemaincoEv ?? best.remaincoImpliedEvReported?.val;
  const canonicalSpincoEv = compSpincoEv ?? best.spincoImpliedEvReported?.val;
  baseMetrics.remaincoMultipleX = rMult;
  baseMetrics.spincoMultipleX = sMult;
  baseMetrics.remaincoImpliedEv = canonicalRemaincoEv;
  baseMetrics.spincoImpliedEv = canonicalSpincoEv;

  if (compRemaincoEv !== undefined && best.remaincoImpliedEvReported) {
    const diff = best.remaincoImpliedEvReported.val - compRemaincoEv;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(compRemaincoEv), Math.abs(best.remaincoImpliedEvReported.val)));
    checks.push({
      id: nextId(),
      kind: "SO_VALUATION_RERATING",
      sheetName: best.remaincoImpliedEvReported.ref.sheet,
      category: "SOTP Valuation",
      title: "RemainCo Implied EV Proof (RemainCo Standalone EBITDA × Target EV/EBITDA Multiple)",
      expectedValue: compRemaincoEv,
      actualValue: best.remaincoImpliedEvReported.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `${formatSpinoffMoney(rEbitda!, ccy)} × ${rMult!.toFixed(2)}× = ${formatSpinoffMoney(compRemaincoEv, ccy)} vs Stated (${formatSpinoffMoney(best.remaincoImpliedEvReported.val, ccy)}).`,
      refs: [best.remaincoStandaloneEbitda!.ref, best.remaincoMultipleX!.ref, best.remaincoImpliedEvReported.ref],
    });
  }

  if (compSpincoEv !== undefined && best.spincoImpliedEvReported) {
    const diff = best.spincoImpliedEvReported.val - compSpincoEv;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(compSpincoEv), Math.abs(best.spincoImpliedEvReported.val)));
    checks.push({
      id: nextId(),
      kind: "SO_VALUATION_RERATING",
      sheetName: best.spincoImpliedEvReported.ref.sheet,
      category: "SOTP Valuation",
      title: "SpinCo Implied EV Proof (SpinCo Standalone EBITDA × Target EV/EBITDA Multiple)",
      expectedValue: compSpincoEv,
      actualValue: best.spincoImpliedEvReported.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `${formatSpinoffMoney(sEbitda!, ccy)} × ${sMult!.toFixed(2)}× = ${formatSpinoffMoney(compSpincoEv, ccy)} vs Stated (${formatSpinoffMoney(best.spincoImpliedEvReported.val, ccy)}).`,
      refs: [best.spincoStandaloneEbitda!.ref, best.spincoMultipleX!.ref, best.spincoImpliedEvReported.ref],
    });
  }

  const capDisSyn = best.capitalizedDisSynergies ? Math.abs(best.capitalizedDisSynergies.val) : 0;
  const oneTimeSep = best.oneTimeSeparationCosts ? Math.abs(best.oneTimeSeparationCosts.val) : 0;
  // RT128-08: Do NOT double-count Capitalized Dis-Synergies when Standalone EBITDAs already deducted dis-synergies!
  const effectiveCapDisSyn = standaloneAlreadyDeductsDisSyn ? 0 : capDisSyn;
  if (standaloneAlreadyDeductsDisSyn && capDisSyn > 0) {
    warnings.push(
      `Capitalized Dis-Synergies (${formatSpinoffMoney(capDisSyn, ccy)}) not subtracted again from Combined Post-Spin EV because RemainCo + SpinCo Standalone EBITDAs already deduct annual dis-synergies.`,
    );
  }
  const compCombinedEv =
    canonicalRemaincoEv !== undefined && canonicalSpincoEv !== undefined
      ? canonicalRemaincoEv + canonicalSpincoEv - effectiveCapDisSyn - oneTimeSep
      : undefined;
  const canonicalCombinedEv = compCombinedEv ?? best.combinedPostSpinEvReported?.val;
  baseMetrics.combinedPostSpinEv = canonicalCombinedEv;
  baseMetrics.parentPreSpinEv = best.parentPreSpinEv?.val;

  if (compCombinedEv !== undefined && best.combinedPostSpinEvReported) {
    const diff = best.combinedPostSpinEvReported.val - compCombinedEv;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(compCombinedEv), Math.abs(best.combinedPostSpinEvReported.val)));
    checks.push({
      id: nextId(),
      kind: "SO_VALUATION_RERATING",
      sheetName: best.combinedPostSpinEvReported.ref.sheet,
      category: "SOTP Valuation",
      title: "Combined Post-Spin EV Proof (RemainCo EV + SpinCo EV − Capitalized Dis-Synergies − Separation Costs)",
      expectedValue: compCombinedEv,
      actualValue: best.combinedPostSpinEvReported.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Computed Combined EV (${formatSpinoffMoney(compCombinedEv, ccy)}) vs Stated (${formatSpinoffMoney(best.combinedPostSpinEvReported.val, ccy)}).`,
      refs: [
        ...(best.remaincoImpliedEvReported ? [best.remaincoImpliedEvReported.ref] : []),
        ...(best.spincoImpliedEvReported ? [best.spincoImpliedEvReported.ref] : []),
        ...(best.capitalizedDisSynergies ? [best.capitalizedDisSynergies.ref] : []),
        ...(best.oneTimeSeparationCosts ? [best.oneTimeSeparationCosts.ref] : []),
        best.combinedPostSpinEvReported.ref,
      ],
    });
  }

  if (canonicalCombinedEv !== undefined && best.parentPreSpinEv && best.parentPreSpinEv.val > 0) {
    const uplift = canonicalCombinedEv - best.parentPreSpinEv.val;
    const upliftPct = (uplift / best.parentPreSpinEv.val) * 100;
    baseMetrics.sotpUpliftValue = uplift;
    baseMetrics.sotpUpliftPct = upliftPct;
    if (best.sotpUpliftReported) {
      const diff = best.sotpUpliftReported.val - uplift;
      const ok = Math.abs(diff) <= localMoneyTol(Math.max(best.parentPreSpinEv.val, Math.abs(uplift)));
      checks.push({
        id: nextId(),
        kind: "SO_VALUATION_RERATING",
        sheetName: best.sotpUpliftReported.ref.sheet,
        category: "SOTP Valuation",
        title: "Spin-Off Value Creation Uplift Proof (Combined Post-Spin EV − Parent Pre-Spin EV)",
        expectedValue: uplift,
        actualValue: best.sotpUpliftReported.val,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Post-Spin EV (${formatSpinoffMoney(canonicalCombinedEv, ccy)}) − Parent EV (${formatSpinoffMoney(best.parentPreSpinEv.val, ccy)}) = ${formatSpinoffMoney(uplift, ccy)} (${upliftPct.toFixed(1)}%) vs Stated (${formatSpinoffMoney(best.sotpUpliftReported.val, ccy)}).`,
        refs: [best.parentPreSpinEv.ref, ...(best.combinedPostSpinEvReported ? [best.combinedPostSpinEvReported.ref] : []), best.sotpUpliftReported.ref],
      });
    }
    if (uplift < 0) {
      checks.push({
        id: nextId(),
        kind: "SO_VALUATION_RERATING",
        sheetName: best.parentPreSpinEv.ref.sheet,
        category: "SOTP Valuation",
        title: `Value-Destructive Spin-Off Watch (Implied SOTP Uplift ${formatSpinoffMoney(uplift, ccy)} / ${upliftPct.toFixed(1)}%)`,
        expectedValue: 0,
        actualValue: uplift,
        variance: uplift,
        unit: "MONEY",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `Combined Post-Spin EV (${formatSpinoffMoney(canonicalCombinedEv, ccy)}) is BELOW Parent Pre-Spin EV (${formatSpinoffMoney(best.parentPreSpinEv.val, ccy)}) — dis-synergies/separation costs outweigh multiple re-rating.`,
        refs: [best.parentPreSpinEv.ref, ...(best.combinedPostSpinEvReported ? [best.combinedPostSpinEvReported.ref] : [])],
      });
    }
  }

  // Share Distribution Ratio Proof (RT128-22: warn on non-positive parent shares or distribution ratio!)
  const parentSh = best.parentDilutedShares?.val;
  const distRatio = best.distributionRatio?.val;
  baseMetrics.parentDilutedShares = parentSh;
  baseMetrics.distributionRatio = distRatio;
  if (parentSh !== undefined && parentSh <= 0) warnings.push(`Non-positive Parent Diluted Shares (${parentSh}) detected.`);
  if (distRatio !== undefined && distRatio <= 0) warnings.push(`Non-positive Spin-Off Distribution Ratio (${distRatio}) detected.`);
  if (parentSh !== undefined && parentSh > 0 && distRatio !== undefined && distRatio > 0) {
    const compSpinSh = parentSh * distRatio;
    baseMetrics.spincoSharesDistributed = compSpinSh;
    if (best.spincoSharesDistributedReported) {
      const diff = best.spincoSharesDistributedReported.val - compSpinSh;
      const shTol = Math.max(1, Math.abs(compSpinSh) * 0.0025);
      const ok = Math.abs(diff) <= shTol;
      checks.push({
        id: nextId(),
        kind: "SO_VALUATION_RERATING",
        sheetName: best.spincoSharesDistributedReported.ref.sheet,
        category: "Distribution Ratio",
        title: "SpinCo Distributed Share Count Proof (Parent Diluted Shares × Distribution Ratio)",
        expectedValue: compSpinSh,
        actualValue: best.spincoSharesDistributedReported.val,
        variance: diff,
        unit: "SHARES",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${formatSpinoffShares(parentSh)} × ${distRatio.toFixed(4)} = ${formatSpinoffShares(compSpinSh)} shares vs Stated ${formatSpinoffShares(best.spincoSharesDistributedReported.val)}.`,
        refs: [best.parentDilutedShares!.ref, best.distributionRatio!.ref, best.spincoSharesDistributedReported.ref],
      });
    }
  }

  if (checks.length === 0) {
    return {
      engine: "Crossfoot Corporate Spin-Off, Tax-Free §355 Carve-Out, Stranded Costs & TSA Audit Engine",
      version: CROSSFOOT_VERSION,
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      metrics: baseMetrics,
      tsaSchedule,
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No verifiable Corporate Spin-Off carve-out split, dis-synergy, §355 tax, or SOTP re-rating proofs could be executed."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: SpinoffCarveoutReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  const rawScore = Math.max(0, Math.min(100, Math.round(100 - failCount * 22 - warningCount * 7)));
  const spinoffGrade: SpinoffMetrics["spinoffGrade"] =
    rawScore >= 97 ? "A+" : rawScore >= 90 ? "A" : rawScore >= 80 ? "B" : rawScore >= 70 ? "C" : rawScore >= 60 ? "D" : "F";
  baseMetrics.spinoffScore = rawScore;
  baseMetrics.spinoffGrade = spinoffGrade;

  return {
    engine: "Crossfoot Corporate Spin-Off, Tax-Free §355 Carve-Out, Stranded Costs & TSA Audit Engine",
    version: CROSSFOOT_VERSION,
    sourceName,
    evaluatedAtIso,
    overallStatus,
    metrics: baseMetrics,
    tsaSchedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

export function renderSpinoffCarveoutMarkdown(
  report: SpinoffCarveoutReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency;
  const lines: string[] = [];
  lines.push("# Crossfoot Institutional Corporate Spin-Off, Tax-Free §355 Carve-Out & TSA Audit Memo");
  lines.push("");
  lines.push(`- **Transaction / Model:** ${escMd(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Separation Period:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy || engagement?.reviewer) {
    lines.push(`- **Prepared By / Reviewer:** ${escMd(engagement?.preparedBy ?? "—")} / ${escMd(engagement?.reviewer ?? "—")}`);
  }
  lines.push(`- **Spin-Off Audit Score:** **${m.spinoffScore}/100 (Grade ${m.spinoffGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`);
  lines.push(
    `- **Key Metrics:** Dis-Synergies ${m.totalDisSynergies !== undefined ? formatSpinoffMoney(m.totalDisSynergies, ccy) : "—"} (${m.disSynergyDragPct !== undefined ? `${m.disSynergyDragPct.toFixed(1)}%` : "—"}) · Distributed ${m.distributedOwnershipPct !== undefined ? `${m.distributedOwnershipPct.toFixed(1)}%` : "—"} · SpinCo Lev ${m.spincoPfLeverageX !== undefined ? `${m.spincoPfLeverageX.toFixed(2)}×` : "—"} · SOTP Uplift ${m.sotpUpliftValue !== undefined ? formatSpinoffMoney(m.sotpUpliftValue, ccy) : "—"}`,
  );
  lines.push("");

  if (report.checks.length > 0) {
    lines.push("## Carve-Out Split, Dis-Synergy / TSA, IRS §355 & SOTP Re-Rating Checks");
    lines.push("| ID | Category | Check | Expected | Actual | Variance | Status | Detail |");
    lines.push("| --- | --- | --- | ---: | ---: | ---: | :---: | --- |");
    const fmt = (v: number | undefined, u: SpinoffAuditCheck["unit"], c: string, isVar: boolean) => {
      if (v === undefined || !Number.isFinite(v)) return "—";
      const cleanV = Math.abs(v) < 0.005 && u !== "MONEY" && u !== "SHARES" ? 0 : Math.abs(v) < 1e-6 ? 0 : v;
      const sgn = isVar && cleanV > 0.0049 ? "+" : "";
      if (u === "PCT") return isVar ? `${sgn}${cleanV.toFixed(2)} pp` : `${cleanV.toFixed(2)}%`;
      if (u === "MULTIPLE") return `${sgn}${cleanV.toFixed(2)}×`;
      if (u === "SHARES") return `${sgn}${formatSpinoffShares(cleanV)}`;
      return `${sgn}${formatSpinoffMoney(cleanV, c)}`;
    };
    for (const c of report.checks) {
      lines.push(
        `| ${escMd(c.id)} | ${escMd(c.category)} | ${escMd(c.title)} | ${escMd(fmt(c.expectedValue, c.unit, c.currency, false))} | ${escMd(fmt(c.actualValue, c.unit, c.currency, false))} | ${escMd(fmt(c.variance, c.unit, c.currency, true))} | **${c.status === "WARNING" ? "WATCH" : c.status}** | ${escMd(c.detail)} |`,
      );
    }
    lines.push("");
  }

  if (report.tsaSchedule.length > 0) {
    lines.push("## Multi-Period Stranded Cost Mitigation & TSA Run-Off Schedule");
    lines.push("| Period | Opening Stranded | Mitigation Savings | Ending Stranded | TSA Fee |");
    lines.push("| --- | ---: | ---: | ---: | ---: |");
    for (const p of report.tsaSchedule) {
      lines.push(
        `| ${escMd(p.periodLabel)} | ${p.openingStranded !== undefined ? escMd(formatSpinoffMoney(p.openingStranded, ccy)) : "—"} | ${p.mitigationSavings !== undefined ? escMd(formatSpinoffMoney(p.mitigationSavings, ccy)) : "—"} | ${p.endingStranded !== undefined ? escMd(formatSpinoffMoney(p.endingStranded, ccy)) : "—"} | ${p.tsaFee !== undefined ? escMd(formatSpinoffMoney(p.tsaFee, ccy)) : "—"} |`,
      );
    }
    lines.push("");
  }

  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic Corporate Spin-Off, §355 Carve-Out & TSA verifier)._`);
  return lines.join("\n");
}
