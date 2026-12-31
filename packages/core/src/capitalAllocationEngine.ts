/**
 * Crossfoot v13.4.0 — Enterprise Platform Super-Engine #12:
 * Institutional Corporate Capital Allocation, Share Buyback EPS Accretion,
 * Dividend Sustainability, SBC Dilution Offset & Total Shareholder Return (TSR) Audit Engine!
 *
 * Deterministically audits Fortune 500 CFO Board Decks, Activist Investor Presentations,
 * Capital Allocation Frameworks & Equity Research Models (Excel .xlsx/.csv/.tsv & PDF decks):
 *  1. Free Cash Flow & Capital Deployment Footing (CAP-1..CAP-3):
 *     - Free Cash Flow === Operating Cash Flow − CapEx
 *     - Total Capital Returned === Cash Dividends Paid + Gross Share Repurchases
 *     - Capital Return Payout Ratio === Total Capital Returned ÷ FCF (flags >100% Debt-Funded Capital Return Watch!)
 *     - Total Capital Deployed === Dividends + Buybacks + M&A Cash Acquisitions + Debt Paydown
 *  2. Dividend Sustainability, Coverage & Yield Proofs (CAP-4..CAP-6):
 *     - DPS === Cash Dividends Paid ÷ Diluted/Basic Shares
 *     - Dividend Yield % === Annual DPS ÷ Share Price
 *     - Earnings Payout Ratio === Dividends ÷ Net Income (or DPS ÷ EPS)
 *     - FCF Dividend Payout Ratio === Dividends ÷ FCF (flags >85% or FCF<=0 Dividend Cut Risk Watch!)
 *     - Dividend Coverage === FCF ÷ Dividends
 *  3. Share Buyback Mechanics, SBC Stealth Dilution & EPS Accretion/Dilution Proofs (CAP-7..CAP-10):
 *     - Shares Repurchased === Buyback Dollars ÷ Avg Repurchase Price (or Share Price)
 *     - Net Share Count Rollforward: Beg Shares − Repurchased + SBC/Dilutive Issued === End Shares
 *       (flags SBC Stealth Dilution Watch when SBC Issued >= Shares Repurchased!)
 *     - Net Buyback Yield % === (Buybacks − SBC Issuance Offset) ÷ Market Cap (or Gross Buybacks ÷ Market Cap)
 *     - Buyback EPS Accretion / (Dilution) Proof:
 *       After-Tax Funding Cost = Buyback $ × Funding Rate × (1 − Tax Rate)
 *       Pro Forma Net Income = Standalone Net Income − After-Tax Funding Cost
 *       Pro Forma EPS = Pro Forma Net Income ÷ Pro Forma Diluted Shares
 *       Accretion ($) = Pro Forma EPS − Standalone EPS; Accretion (%) = ΔEPS ÷ |Standalone EPS|
 *  4. Total Shareholder Return (TSR), Shareholder Yield & ROIC-WACC Spread Proofs (CAP-11..CAP-13):
 *     - Total Shareholder Yield % === Dividend Yield % + Buyback Yield %
 *     - Period TSR % === ((Ending Price − Beginning Price) + DPS) ÷ Beginning Price
 *     - ROIC − WACC Value Creation Spread (flags ROIC < WACC Value Destruction Watch!)
 *  5. Full-Sheet Fail-Closed Formula Error Scan (CAP_EVAL_ERROR)!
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

export type CapAllocCheckKind =
  | "CAP_FCF_DEPLOYMENT"
  | "CAP_DIVIDEND_SUSTAINABILITY"
  | "CAP_BUYBACK_ACCRETION"
  | "CAP_TSR_ROIC_SPREAD"
  | "CAP_EVAL_ERROR";

export type CapAllocCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface CapAllocCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface CapAllocAuditCheck {
  id: string;
  kind: CapAllocCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PER_SHARE" | "SHARES" | "PCT" | "MULTIPLE";
  currency: string;
  status: CapAllocCheckStatus;
  severity: AuditSeverity;
  detail: string;
  refs: CapAllocCellRef[];
}

export interface CapAllocBucket {
  label: string;
  amount: number;
  sharePct: number;
  ref?: CapAllocCellRef;
}

export interface CapitalAllocationMetrics {
  currency: string;
  operatingCashFlow?: number;
  capex?: number;
  freeCashFlow?: number;
  netIncome?: number;
  fcfConversionPct?: number;
  dividendsPaid?: number;
  shareRepurchases?: number;
  maAcquisitions?: number;
  debtPaydown?: number;
  totalCapitalReturned?: number;
  totalCapitalDeployed?: number;
  capitalReturnFcfRatioPct?: number;
  fcfDividendPayoutPct?: number;
  earningsPayoutPct?: number;
  dividendCoverageX?: number;
  beginningPrice?: number;
  sharePrice?: number;
  repurchasePrice?: number;
  dps?: number;
  dividendYieldPct?: number;
  beginningShares?: number;
  sharesRepurchased?: number;
  sbcSharesIssued?: number;
  endingShares?: number;
  netShareReductionPct?: number;
  marketCap?: number;
  buybackYieldPct?: number;
  totalShareholderYieldPct?: number;
  fundingRatePct?: number;
  taxRatePct?: number;
  standaloneEps?: number;
  proFormaNetIncome?: number;
  proFormaEps?: number;
  buybackEpsAccretionDollar?: number;
  buybackEpsAccretionPct?: number;
  computedTsrPct?: number;
  reportedTsrPct?: number;
  roicPct?: number;
  waccPct?: number;
  roicWaccSpreadPct?: number;
  capScore: number;
  capGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface CapitalAllocationReport {
  engine: "Crossfoot Capital Allocation, Buyback EPS Accretion, Dividend Sustainability & TSR Engine";
  version: string;
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: CapitalAllocationMetrics;
  deploymentBuckets: CapAllocBucket[];
  checks: CapAllocAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface CapitalAllocationInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface CapitalAllocationOptions {
  currency?: string;
  materiality?: number;
  sharePrice?: number;
  fundingRatePct?: number;
  taxRatePct?: number;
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

export function formatCapAllocMoney(value: number, currency = "USD"): string {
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

export function formatCapAllocPerShare(value: number, currency = "USD"): string {
  if (!Number.isFinite(value)) return "—";
  const ccy = currency.toUpperCase();
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const neg = value < 0;
  const abs = Math.abs(value);
  const body = ZERO_DEC_CCY.has(ccy) ? Math.round(abs).toLocaleString("en-US") : abs.toFixed(2);
  return neg ? `-${sym}${body}` : `${sym}${body}`;
}

export function formatCapAllocShares(value: number): string {
  if (!Number.isFinite(value)) return "—";
  const abs = Math.abs(value);
  const sgn = value < 0 ? "-" : "";
  if (abs >= 1e9) return `${sgn}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sgn}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sgn}${(abs / 1e3).toFixed(2)}K`;
  return `${sgn}${Math.round(abs).toLocaleString("en-US")}`;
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
  if (/(?:NZ\$|\bNZD\b)/i.test(text)) return "NZD";
  if (/(?:MX\$|\bMXN\b)/i.test(text)) return "MXN";
  if (/(?:NT\$|\bTWD\b)/i.test(text)) return "TWD";
  if (/(?:HK\$|\bHKD\b)/i.test(text)) return "HKD";
  if (/(?:S\$|\bSGD\b)/i.test(text)) return "SGD";
  if (/(?:C\$|\bCAD\b)/i.test(text)) return "CAD";
  if (/(?:A\$|\bAUD\b)/i.test(text)) return "AUD";
  if (/(?:R\$|\bBRL\b)/i.test(text)) return "BRL";
  if (/(?:€|\bEUR\b)/i.test(text)) return "EUR";
  if (/(?:£|\bGBP\b)/i.test(text)) return "GBP";
  if (/(?:¥|\bJPY\b)/i.test(text) && !/\bCNY\b|\bRMB\b/i.test(text)) return "JPY";
  if (/\b(?:CNY|RMB)\b/i.test(text)) return "CNY";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bSEK\b/i.test(text)) return "SEK";
  if (/\bNOK\b/i.test(text)) return "NOK";
  if (/\bDKK\b/i.test(text)) return "DKK";
  if (/\bPLN\b/i.test(text)) return "PLN";
  if (/\bAED\b/i.test(text)) return "AED";
  if (/\bSAR\b/i.test(text)) return "SAR";
  if (/\bZAR\b/i.test(text)) return "ZAR";
  if (/(?:₹|\bINR\b)/i.test(text)) return "INR";
  if (/(?:₩|\bKRW\b)/i.test(text)) return "KRW";
  if (/(?:\$|\bUSD\b)/i.test(text)) return "USD";
  return undefined;
}

function detectBannerMoneyScale(text: string): number {
  // RT124-03: Strip "and shares in millions/thousands/billions" unconditionally so money scale isn't hijacked by share scale!
  const stripped = text
    .toLowerCase()
    .replace(/\b(?:and\s+)?shares?\s+in\s+(?:billions?|millions?|thousands?)\b/gi, " ");
  const ccyPat = "(?:us\\$|c\\$|a\\$|nz\\$|mx\\$|nt\\$|hk\\$|s\\$|r\\$|€|£|¥|₹|₩|\\$|usd|eur|gbp|cad|aud|nzd|mxn|twd|hkd|sgd|chf|jpy|cny|rmb|inr|brl|krw|zar)";
  if (
    new RegExp(
      `\\b(?:in|expressed in)\\s+${ccyPat}?\\s*billions?\\b|\\(\\s*${ccyPat}\\s*(?:bn?|billions?)\\s*\\)`,
      "i",
    ).test(stripped)
  ) {
    return 1e9;
  }
  if (
    new RegExp(
      `\\b(?:in|expressed in)\\s+${ccyPat}?\\s*millions?\\b|\\(\\s*${ccyPat}\\s*(?:mm?|millions?)\\s*\\)`,
      "i",
    ).test(stripped)
  ) {
    return 1e6;
  }
  if (
    new RegExp(
      `\\b(?:in|expressed in)\\s+${ccyPat}?\\s*thousands?\\b|\\(\\s*${ccyPat}\\s*(?:k|thousands?)\\s*\\)|\\(\\s*(?:[$€£¥₹₩]?\\s*)?000s?\\s*\\)`,
      "i",
    ).test(stripped)
  ) {
    return 1e3;
  }
  return 1;
}

function detectBannerShareScale(text: string, moneyScale: number): { scale: number; explicit: boolean } {
  const t = text.toLowerCase();
  if (/\b(?:and\s+)?shares?\s+in\s+billions?\b|\(\s*shares?\s+in\s+billions?\s*\)/i.test(t)) return { scale: 1e9, explicit: true };
  if (/\b(?:and\s+)?shares?\s+in\s+millions?\b|\(\s*shares?\s+in\s+millions?\s*\)/i.test(t)) return { scale: 1e6, explicit: true };
  if (/\b(?:and\s+)?shares?\s+in\s+thousands?\b|\(\s*shares?\s+in\s+thousands?\s*\)/i.test(t)) return { scale: 1e3, explicit: true };
  // RT124-18: Support "except share counts" / "shares in actual/whole/units"
  if (/\b(?:except\s+(?:per\s+share\s+and\s+)?share(?:\s*counts?)?|shares?\s+(?:in\s+)?(?:actual|whole|units?))\b/i.test(t)) {
    return { scale: 1, explicit: true };
  }
  return { scale: moneyScale, explicit: false };
}

function isErrorCode(v: unknown): string | undefined {
  if (typeof v !== "string") return undefined;
  const s = v.trim().toUpperCase();
  if (/^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA)$/.test(s)) return s;
  return undefined;
}

function parseCapCell(
  cell: XlsxCellModel | undefined,
  kind: "MONEY" | "PER_SHARE" | "SHARES" | "PCT" | "MULTIPLE",
  moneyScale: number,
  shareScale: number,
  explicitShareScale: boolean,
  rowLabel = "",
  sheetLocale: "AUTO" | "US" | "EU" = "AUTO",
  sheetPctDecimalMode = true,
  unformattedPctCollector?: string[],
): { value: number } | undefined {
  if (!cell) return undefined;
  const rawVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (rawVal === undefined || rawVal === null || typeof rawVal === "boolean") return undefined;

  const hasExplicitRowShare = /\(\s*(?:in\s+)?(?:m|mm|millions?|k|thousands?|000s?|b|bn|billions?)\s*\)/i.test(rowLabel);
  const rowShareScale = /\(\s*(?:in\s+)?(?:m|mm|millions?)\s*\)/i.test(rowLabel)
    ? 1e6
    : /\(\s*(?:in\s+)?(?:k|thousands?|000s?)\s*\)/i.test(rowLabel)
      ? 1e3
      : /\(\s*(?:in\s+)?(?:b|bn|billions?)\s*\)/i.test(rowLabel)
        ? 1e9
        : shareScale;

  if (typeof rawVal === "number") {
    if (!Number.isFinite(rawVal)) return undefined;
    if (kind === "PCT") {
      const fmt = (cell.numFmt ?? "").toLowerCase();
      if (cell.isPercentFmt || fmt.includes("%")) return { value: rawVal * 100 };
      // RT124-07: Use sheet-wide decimal-vs-whole-percent convention & record warning on unformatted PCT cells!
      if (unformattedPctCollector && rowLabel) unformattedPctCollector.push(rowLabel);
      if (sheetPctDecimalMode && Math.abs(rawVal) <= 2.5 && rawVal !== 0) return { value: rawVal * 100 };
      if (!sheetPctDecimalMode) return { value: rawVal };
      return { value: rawVal };
    }
    if (kind === "PER_SHARE" || kind === "MULTIPLE") return { value: rawVal };
    if (kind === "SHARES") {
      const effShareScale = !hasExplicitRowShare && !explicitShareScale && Math.abs(rawVal) >= 100_000 ? 1 : rowShareScale;
      return { value: rawVal * effShareScale };
    }
    return { value: rawVal * moneyScale };
  }

  if (typeof rawVal === "string") {
    if (isErrorCode(rawVal)) return undefined;
    const s = cleanText(rawVal);
    if (!s || /^[-–—]+$/.test(s)) return undefined;

    // RT124-04 + RT124-17: Strip trailing unit tokens and outer currency symbols BEFORE checking paren/sign negation!
    let inner = s;
    const hadPercent = /%\s*\)?$/.test(inner);
    if (hadPercent) inner = inner.replace(/%(?=\s*\)?$)/, "").trim();
    const hadMultiple = /[x×]\s*\)?$/i.test(inner);
    if (hadMultiple) inner = inner.replace(/[x×](?=\s*\)?$)/i, "").trim();
    inner = inner.replace(/\s*(?:shs?|shares?)(?=\s*\)?$)/i, "").trim();

    const ccyPrefixRe = /^(?:US\$|C\$|A\$|NZ\$|HK\$|S\$|R\$|MX\$|NT\$|CHF|EUR|GBP|USD|JPY|CAD|AUD|SEK|NOK|DKK|INR|KRW|PLN|AED|SAR|CNY|RMB|ZAR|[$€£¥₹₩])\s*/i;
    let neg = false;
    // Handle leading sign before currency ("-$50", "-$ (50)")
    if (inner.startsWith("-") || inner.startsWith("−")) {
      neg = !neg;
      inner = inner.slice(1).trim();
    } else if (inner.startsWith("+")) {
      inner = inner.slice(1).trim();
    }
    inner = inner.replace(ccyPrefixRe, "").trim();
    // Handle accounting parentheses after currency ("$ (200,000)" or "(10)%")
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
    inner = inner.replace(ccyPrefixRe, "").trim();

    let suffixMult = 1;
    let hadExplicitSuffix = false;
    const sufMatch = inner.match(/(BN|MM|[BMK])$/i);
    if (sufMatch && (kind === "MONEY" || kind === "SHARES")) {
      const suf = sufMatch[1]!.toUpperCase();
      inner = inner.slice(0, inner.length - suf.length).trim();
      hadExplicitSuffix = true;
      if (suf === "B" || suf === "BN") suffixMult = 1e9;
      else if (suf === "M" || suf === "MM") suffixMult = 1e6;
      else if (suf === "K") suffixMult = 1e3;
    }

    // RT124-08: Use sheet-wide inferred locale so EU/JPY thousands-separated numbers parse consistently!
    const pfn = parseFinancialNumber(inner, { locale: sheetLocale, bannerScale: 1n });
    if (!pfn) return undefined;
    const parsed = Number(pfn.valueMicro) / 1_000_000;
    if (!Number.isFinite(parsed)) return undefined;
    const signed = neg ? -Math.abs(parsed) : parsed;

    if (kind === "PCT") {
      if (hadPercent) return { value: signed };
      if (unformattedPctCollector && rowLabel) unformattedPctCollector.push(rowLabel);
      if (sheetPctDecimalMode && Math.abs(signed) <= 2.5 && signed !== 0) return { value: signed * 100 };
      return { value: signed };
    }
    if (kind === "PER_SHARE" || kind === "MULTIPLE") return { value: signed };
    if (kind === "SHARES") {
      const effShareScale = hadExplicitSuffix
        ? suffixMult
        : !hasExplicitRowShare && !explicitShareScale && Math.abs(signed) >= 100_000
          ? 1
          : rowShareScale;
      return { value: signed * effShareScale };
    }
    return { value: signed * (hadExplicitSuffix ? suffixMult : moneyScale) };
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

interface ParsedCapSheet {
  sheetName: string;
  currency: string;
  moneyScale: number;
  shareScale: number;
  score: number;
  explicitCapSignals: number;
  hasCoreCapAnchor: boolean;
  explicitShareScale: boolean;
  unformattedPctRows: string[];
  errorRefs: Array<{ ref: CapAllocCellRef; code: string }>;
  // Cash flow & deployment
  ocf?: { val: number; ref: CapAllocCellRef };
  capex?: { val: number; ref: CapAllocCellRef };
  fcf?: { val: number; ref: CapAllocCellRef };
  netIncome?: { val: number; ref: CapAllocCellRef };
  fcfConversionReported?: { val: number; ref: CapAllocCellRef };
  dividendsPaid?: { val: number; ref: CapAllocCellRef };
  shareRepurchases?: { val: number; ref: CapAllocCellRef };
  maAcquisitions?: { val: number; ref: CapAllocCellRef };
  debtPaydown?: { val: number; ref: CapAllocCellRef };
  totalCapitalReturned?: { val: number; ref: CapAllocCellRef };
  totalCapitalDeployed?: { val: number; ref: CapAllocCellRef };
  capReturnFcfRatioReported?: { val: number; ref: CapAllocCellRef };
  // Dividend metrics
  dps?: { val: number; ref: CapAllocCellRef };
  dividendYieldReported?: { val: number; ref: CapAllocCellRef };
  earningsPayoutReported?: { val: number; ref: CapAllocCellRef };
  fcfDividendPayoutReported?: { val: number; ref: CapAllocCellRef };
  dividendCoverageReported?: { val: number; ref: CapAllocCellRef };
  // Buyback & share rollforward
  beginningPrice?: { val: number; ref: CapAllocCellRef };
  sharePrice?: { val: number; ref: CapAllocCellRef };
  repurchasePrice?: { val: number; ref: CapAllocCellRef; isAvgExplicit?: boolean };
  beginningShares?: { val: number; ref: CapAllocCellRef };
  weightedAvgShares?: { val: number; ref: CapAllocCellRef };
  sharesRepurchased?: { val: number; ref: CapAllocCellRef };
  sbcSharesIssued?: { val: number; ref: CapAllocCellRef };
  endingShares?: { val: number; ref: CapAllocCellRef };
  marketCap?: { val: number; ref: CapAllocCellRef };
  buybackYieldReported?: { val: number; ref: CapAllocCellRef; isNet?: boolean };
  totalShareholderYieldReported?: { val: number; ref: CapAllocCellRef };
  // Buyback EPS Accretion
  fundingRatePct?: { val: number; ref: CapAllocCellRef };
  taxRatePct?: { val: number; ref: CapAllocCellRef };
  standaloneEps?: { val: number; ref: CapAllocCellRef };
  proFormaNetIncome?: { val: number; ref: CapAllocCellRef };
  proFormaEps?: { val: number; ref: CapAllocCellRef };
  buybackAccretionDollar?: { val: number; ref: CapAllocCellRef };
  buybackAccretionPct?: { val: number; ref: CapAllocCellRef };
  // TSR & ROIC-WACC
  reportedTsrPct?: { val: number; ref: CapAllocCellRef };
  roicPct?: { val: number; ref: CapAllocCellRef };
  waccPct?: { val: number; ref: CapAllocCellRef };
  roicWaccSpreadReported?: { val: number; ref: CapAllocCellRef };
}

function extractSheetCapAlloc(
  sheet: XlsxSheetModel,
  forcedCurrency?: string,
  opts?: { disableBannerScale?: boolean; sourceKind?: "xlsx" | "pdf" },
): ParsedCapSheet {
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
      if (/\d\.\d{3},\d{1,2}\b|^\s*[-+(]?[$€£¥₹₩]?\s*\d{1,3}(?:\.\d{3})+,\d{1,2}/.test(rv) || /\b\d+,\d{1,2}\s*%/.test(rv)) {
        euEvidence++;
      } else if (/\d,\d{3}\.\d{1,2}\b|\b\d+\.\d{1,2}\s*%/.test(rv)) {
        usEvidence++;
      }
    }
  }
  // RT124-08: Sheet-wide locale inference so EU/JPY thousands-separated numbers parse consistently!
  const sheetLocale: "AUTO" | "US" | "EU" = euEvidence > 0 && euEvidence >= usEvidence ? "EU" : usEvidence > 0 ? "US" : "AUTO";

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
    rows.push({ rowNum: r, label, labelLower: label.toLowerCase(), sheet: sheet.name, cellsByCol: rm });
  }

  // RT124-11: Rank multi-period header columns by fiscal year + period tag (supporting A/E/P/F/LTM/PF) instead of rightmost!
  let headerRow: number | undefined;
  let preferredCol: number | undefined;
  const rankPeriodHeader = (txt: string): number => {
    const t = txt.trim();
    if (!t || /\b(?:notes?|comments?|refs?|sources?|desc|description)\b/i.test(t)) return -1;
    const fy4 = t.match(/\b(?:fy\s*)?(20\d{2})\s*([aepf])?\b/i);
    if (fy4) {
      const yr = Number(fy4[1]);
      const suf = (fy4[2] ?? "").toUpperCase();
      const sufRank = suf === "A" || suf === "" ? 4 : suf === "E" ? 3 : suf === "P" || suf === "F" ? 2 : 1;
      return yr * 10 + sufRank;
    }
    const fy2 = t.match(/\bfy\s*'?(\d{2})\s*([aepf])?\b/i);
    if (fy2) {
      const yr = 2000 + Number(fy2[1]);
      const suf = (fy2[2] ?? "").toUpperCase();
      const sufRank = suf === "A" || suf === "" ? 4 : suf === "E" ? 3 : suf === "P" || suf === "F" ? 2 : 1;
      return yr * 10 + sufRank;
    }
    if (/\b(?:pro\s*forma|ltm|ttm)\b/i.test(t)) return 19_999;
    if (/\b(?:actual|plan|base|value|amount)\b/i.test(t)) return 10_000;
    return -1;
  };
  for (const row of rows.slice(0, 8)) {
    let bestCol: number | undefined;
    let bestRank = -1;
    let hCount = 0;
    for (const [col, cell] of [...row.cellsByCol.entries()].sort((a, b) => a[0] - b[0])) {
      if (col === 1) continue;
      const v = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof v === "string") {
        const rk = rankPeriodHeader(cleanText(v));
        if (rk >= 0) {
          hCount++;
          if (rk >= bestRank) {
            bestRank = rk;
            bestCol = col;
          }
        }
      }
    }
    if (hCount >= 1) {
      headerRow = row.rowNum;
      preferredCol = bestCol;
      break;
    }
  }

  let bannerText = sheet.name + " ";
  const bannerMaxRow = headerRow !== undefined ? headerRow : 1;
  for (let r = 1; r <= bannerMaxRow; r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    for (const c of rm.values()) {
      const v = c.evaluatedValue ?? c.cachedValue;
      if (typeof v === "string") bannerText += v + " ";
    }
  }
  const currency = (forcedCurrency || detectCurrencyFromText(bannerText) || "USD").toUpperCase();
  const moneyScale = opts?.disableBannerScale ? 1 : detectBannerMoneyScale(bannerText);
  const shareScaleInfo = opts?.disableBannerScale ? { scale: 1, explicit: true } : detectBannerShareScale(bannerText, moneyScale);
  const shareScale = shareScaleInfo.scale;
  const explicitShareScale = shareScaleInfo.explicit;

  // RT124-07: Infer sheet-wide percentage storage convention (decimal fractions vs whole pct points) for unformatted PCT cells!
  let pctDecimalVotes = 0;
  let pctWholeVotes = 0;
  for (const row of rows) {
    if (headerRow !== undefined && row.rowNum <= headerRow) continue;
    if (!/(?:%|\bpct\b|\byield\b|\bpayout\b|\broic\b|\bwacc\b|\btsr\b|\bconversion\b|\bspread\b|\brefund|\bfunding\s*rate\b|\btax\s*rate\b)/i.test(row.labelLower)) continue;
    const c = preferredCol !== undefined ? row.cellsByCol.get(preferredCol) : [...row.cellsByCol.values()].at(-1);
    if (!c) continue;
    const rv = c.evaluatedValue ?? c.cachedValue;
    if (typeof rv === "number" && Number.isFinite(rv) && rv !== 0) {
      if (c.isPercentFmt || (c.numFmt ?? "").includes("%")) {
        pctDecimalVotes += 2;
      } else if (Math.abs(rv) < 0.85) {
        pctDecimalVotes += 1;
      } else if (Math.abs(rv) > 2.5) {
        pctWholeVotes += 2;
      }
    }
  }
  const sheetPctDecimalMode = pctDecimalVotes >= pctWholeVotes;

  const out: ParsedCapSheet = {
    sheetName: sheet.name,
    currency,
    moneyScale,
    shareScale,
    score: 0,
    explicitCapSignals: 0,
    hasCoreCapAnchor: false,
    explicitShareScale,
    unformattedPctRows: [],
    errorRefs: [],
  };

  // Full-sheet fail-closed error scan
  for (const row of rows) {
    for (const [col, cell] of row.cellsByCol.entries()) {
      const code =
        isErrorCode(cell.evaluatedValue) ||
        isErrorCode(cell.cachedValue) ||
        (cell.staleCheckStatus === "EVAL_ERROR" || cell.rawType === "error" ? "EVAL_ERROR" : undefined);
      if (code) {
        out.errorRefs.push({
          ref: { sheet: sheet.name, address: `${colToLetters(col)}${row.rowNum}`, label: row.label, sourceKind },
          code,
        });
      }
    }
  }

  const pick = (
    row: ExtractedRow,
    kind: "MONEY" | "PER_SHARE" | "SHARES" | "PCT" | "MULTIPLE",
  ): { val: number; ref: CapAllocCellRef } | undefined => {
    const tryCol = (c: number) => {
      const parsed = parseCapCell(
        row.cellsByCol.get(c),
        kind,
        moneyScale,
        shareScale,
        explicitShareScale,
        row.label,
        sheetLocale,
        sheetPctDecimalMode,
        out.unformattedPctRows,
      );
      if (!parsed) return undefined;
      return {
        val: parsed.value,
        ref: { sheet: sheet.name, address: `${colToLetters(c)}${row.rowNum}`, label: row.label, sourceKind },
      };
    };
    if (preferredCol !== undefined) {
      const r = tryCol(preferredCol);
      if (r) return r;
    }
    for (let c = maxCol; c >= 2; c--) {
      const r = tryCol(c);
      if (r) return r;
    }
    return undefined;
  };

  let domainSignals = 0;
  let explicitCapSignals = 0;
  if (/\b(?:capital\s+allocation|share\s+buyback|share\s+repurchase|dividend\s+sustainability|shareholder\s+return|tsr|payout)\b/i.test(bannerText)) {
    domainSignals += 3;
    explicitCapSignals += 2;
    out.hasCoreCapAnchor = true;
  }

  for (const row of rows) {
    if (headerRow !== undefined && row.rowNum <= headerRow) continue;
    const lbl = row.label;
    const low = row.labelLower;
    if (!lbl) continue;

    // 1. FCF & Cash Flow Components (RT124-09: guard OCF Margin % / Yield / Ratio!)
    if (/\b(?:operating\s*cash\s*flow|cash\s*(?:flow\s*)?from\s*operations|\bocf\b|\bcfo\b)\b/i.test(low) && !/\b(?:margin|yield|ratio|per\s*share|%|pct)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.ocf) {
        out.ocf = v;
        domainSignals += 1;
      }
    } else if (/\b(?:capital\s*expenditures?|\bcapex\b|purchases?\s*of\s*pp&e)\b/i.test(low) && !/\b(?:%|pct|intensity|revenue)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.capex) {
        out.capex = { val: Math.abs(v.val), ref: v.ref };
        domainSignals += 1;
      }
    } else if (/\b(?:fcf\s*conversion|free\s*cash\s*flow\s*conversion)\b/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.fcfConversionReported) {
        out.fcfConversionReported = v;
        domainSignals += 2;
        out.hasCoreCapAnchor = true;
      }
    } else if (/\b(?:fcf\s*dividend\s*payout|dividend\s*payout\s*(?:ratio\s*)?(?:\(?%?\s*of\s*fcf\)?|\/\s*fcf))\b/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.fcfDividendPayoutReported) {
        out.fcfDividendPayoutReported = v;
        domainSignals += 2;
        explicitCapSignals += 1;
        out.hasCoreCapAnchor = true;
      }
    } else if (/\b(?:free\s*cash\s*flow|\bfcf\b)\b/i.test(low) && !/\b(?:yield|margin|per\s*share|payout|coverage|conversion|ratio|%|pct)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.fcf) {
        out.fcf = v;
        domainSignals += 1;
        out.hasCoreCapAnchor = true;
      }
    }
    // 2. Capital Deployment & Return Buckets
    else if (/\b(?:total\s*capital\s*returned(?:\s*to\s*shareholders?)?|total\s*shareholder\s*returns?\s*\(\$\)|total\s*cash\s*returned)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.totalCapitalReturned) {
        out.totalCapitalReturned = { val: Math.abs(v.val), ref: v.ref };
        domainSignals += 3;
        explicitCapSignals += 2;
        out.hasCoreCapAnchor = true;
      }
    } else if (/\b(?:total\s*capital\s*deployed|total\s*capital\s*allocation)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.totalCapitalDeployed) {
        out.totalCapitalDeployed = { val: Math.abs(v.val), ref: v.ref };
        domainSignals += 3;
        explicitCapSignals += 2;
        out.hasCoreCapAnchor = true;
      }
    } else if (/\b(?:capital\s*return\s*(?:payout\s*)?(?:ratio|%|as\s*a?\s*%\s*of\s*fcf|\/\s*fcf)|shareholder\s*payout\s*(?:ratio|%\s*of\s*fcf))\b/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.capReturnFcfRatioReported) {
        out.capReturnFcfRatioReported = v;
        domainSignals += 2;
        explicitCapSignals += 1;
        out.hasCoreCapAnchor = true;
      }
    } else if (/\b(?:cash\s*dividends?\s*paid|common\s*dividends?\s*paid|total\s*dividends?\s*paid|dividends?\s*paid)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.dividendsPaid) {
        out.dividendsPaid = { val: Math.abs(v.val), ref: v.ref };
        domainSignals += 2;
        explicitCapSignals += 1;
      }
    } else if (/\b(?:(?:gross\s*)?share\s*repurchases?|share\s*buybacks?|stock\s*buybacks?|buyback\s*(?:program|spend|amount))\b/i.test(low) && !/\b(?:authorization|authorized|remaining|capacity|limit|program\s*size|shares\s*(?:repurchased|bought|retired)|price|yield|accretion|dilution|%|pct|eps)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.shareRepurchases) {
        out.shareRepurchases = { val: Math.abs(v.val), ref: v.ref };
        domainSignals += 3;
        explicitCapSignals += 2;
        out.hasCoreCapAnchor = true;
      }
    } else if (/\b(?:m&a\s*(?:cash\s*)?acquisitions?|cash\s*acquisitions?|bolt[\s-]*on\s*m&a)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.maAcquisitions) {
        out.maAcquisitions = { val: Math.abs(v.val), ref: v.ref };
        domainSignals += 1;
      }
    } else if (/\b(?:debt\s*(?:paydown|repayment|reduction)|net\s*debt\s*repayment)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.debtPaydown) {
        // RT124-10: Preserve sign for Net Debt Repayment (negative = net debt issuance, not paydown!)
        const isNetDebt = /\bnet\s*debt\b/i.test(low);
        out.debtPaydown = { val: isNetDebt ? v.val : Math.abs(v.val), ref: v.ref };
        domainSignals += 1;
      }
    }
    // 3. Dividend Per Share, Yield, Payout & Coverage (RT124-09: exclude Prior Year / Historical DPS!)
    else if (/\b(?:annual\s*)?(?:dividend\s*per\s*share|\bdps\b)\b/i.test(low) && !/\b(?:prior|historical|last\s*year|py|fy\s*\d{2,4})\b/i.test(low)) {
      const v = pick(row, "PER_SHARE");
      if (v && !out.dps) {
        out.dps = v;
        domainSignals += 2;
        explicitCapSignals += 1;
        out.hasCoreCapAnchor = true;
      }
    } else if (/\b(?:dividend\s*yield)\b/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.dividendYieldReported) {
        out.dividendYieldReported = v;
        domainSignals += 2;
        explicitCapSignals += 1;
        out.hasCoreCapAnchor = true;
      }
    } else if (/\b(?:earnings\s*payout(?:\s*ratio|\s*%)?|dividend\s*payout\s*ratio(?:\s*\(?net\s*income\)?)?)\b/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.earningsPayoutReported) {
        out.earningsPayoutReported = v;
        domainSignals += 2;
        explicitCapSignals += 1;
        out.hasCoreCapAnchor = true;
      }
    } else if (/\b(?:dividend\s*coverage(?:\s*ratio)?|fcf\s*dividend\s*coverage)\b/i.test(low)) {
      const v = pick(row, "MULTIPLE");
      if (v && !out.dividendCoverageReported) {
        out.dividendCoverageReported = v;
        domainSignals += 2;
        explicitCapSignals += 1;
        out.hasCoreCapAnchor = true;
      }
    }
    // 4. Share Prices, Buyback Shares, SBC Issuance & Share Rollforward
    else if (/\b(?:beginning\s*(?:share\s*)?price|prior\s*(?:year\s*)?share\s*price|opening\s*share\s*price)\b/i.test(low)) {
      const v = pick(row, "PER_SHARE");
      if (v && !out.beginningPrice) out.beginningPrice = v;
    } else if (/\b(?:avg\.?|average)?\s*repurchase\s*price|\bbuyback\s*(?:execution\s*)?price\b/i.test(low)) {
      const v = pick(row, "PER_SHARE");
      const isAvgExplicit = /\b(?:avg\.?|average)\b/i.test(low);
      // RT124-09: Prefer explicit "Average Repurchase Price" over generic "Share Repurchase Price"!
      if (v && (!out.repurchasePrice || (isAvgExplicit && !out.repurchasePrice.isAvgExplicit))) {
        out.repurchasePrice = { ...v, isAvgExplicit };
        domainSignals += 2;
        explicitCapSignals += 1;
        out.hasCoreCapAnchor = true;
      }
    } else if (/\b(?:(?:current|ending|closing)?\s*share\s*price|stock\s*price)\b/i.test(low) && !/\b(?:52[\s-]*w(?:eek)?|high|low|target|prior|opening|beginning|avg\.?|average|repurchase|buyback)\b/i.test(low)) {
      const v = pick(row, "PER_SHARE");
      if (v && !out.sharePrice) out.sharePrice = v;
    } else if (/\bweighted[\s-]*average(?:\s*(?:basic|diluted))?\s*shares?\b/i.test(low)) {
      const v = pick(row, "SHARES");
      if (v && !out.weightedAvgShares) out.weightedAvgShares = v;
    } else if (/\b(?:beginning\s*(?:diluted\s*)?shares?|standalone\s*(?:diluted\s*)?shares?|pre[\s-]*buyback\s*shares?)\b/i.test(low)) {
      const v = pick(row, "SHARES");
      if (v && !out.beginningShares) out.beginningShares = v;
    } else if (/\b(?:shares?\s*repurchased|shares?\s*bought\s*back|buyback\s*shares?\s*retired)\b/i.test(low)) {
      const v = pick(row, "SHARES");
      if (v && !out.sharesRepurchased) {
        out.sharesRepurchased = { val: Math.abs(v.val), ref: v.ref };
        domainSignals += 2;
        explicitCapSignals += 2;
        out.hasCoreCapAnchor = true;
      }
    } else if (/\b(?:sbc\s*shares?\s*issued|stock[\s-]*based\s*comp(?:ensation)?\s*shares?|new\s*shares?\s*issued\s*\(?sbc\)?|employee\s*equity\s*dilution\s*shares?)\b/i.test(low)) {
      const v = pick(row, "SHARES");
      if (v && !out.sbcSharesIssued) {
        // RT124-10: Preserve negative sign for net SBC forfeitures!
        out.sbcSharesIssued = { val: v.val, ref: v.ref };
        domainSignals += 2;
        explicitCapSignals += 1;
        out.hasCoreCapAnchor = true;
      }
    } else if (/\b(?:ending\s*(?:diluted\s*)?shares?|pro\s*forma\s*(?:diluted\s*)?shares?|post[\s-]*buyback\s*(?:diluted\s*)?shares?)\b/i.test(low)) {
      const v = pick(row, "SHARES");
      if (v && !out.endingShares) out.endingShares = v;
    } else if (/\b(?:market\s*cap(?:italization)?|equity\s*market\s*value)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.marketCap) out.marketCap = v;
    } else if (/\b(?:total\s*shareholder\s*yield|shareholder\s*yield)\b/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.totalShareholderYieldReported) {
        out.totalShareholderYieldReported = v;
        domainSignals += 2;
        explicitCapSignals += 2;
        out.hasCoreCapAnchor = true;
      }
    } else if (/\b(?:(?:gross\s*|net\s*)?buyback\s*yield|repurchase\s*yield)\b/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.buybackYieldReported) {
        // RT124-12: Explicitly track whether row is labeled "Net" vs "Gross" Buyback Yield!
        out.buybackYieldReported = { ...v, isNet: /\bnet\b/i.test(low) };
        domainSignals += 2;
        explicitCapSignals += 2;
        out.hasCoreCapAnchor = true;
      }
    }
    // 5. Net Income & Buyback EPS Accretion / Dilution
    else if (/\b(?:pro\s*forma|post[\s-]*buyback)\s*(?:adj\.?\s*)?net\s*income\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.proFormaNetIncome) {
        out.proFormaNetIncome = v;
        domainSignals += 2;
        explicitCapSignals += 1;
      }
    } else if (/\b(?:standalone\s*|adj\.?\s*)?net\s*income\b/i.test(low) && !/\b(?:payout|margin|conversion|%|pct)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.netIncome) out.netIncome = v;
    } else if (/\b(?:buyback\s*funding\s*rate|foregone\s*cash\s*yield|borrowing\s*rate|pre[\s-]*tax\s*cost\s*of\s*(?:cash|debt|funding))\b/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.fundingRatePct) out.fundingRatePct = v;
    } else if (/\b(?:effective\s*|marginal\s*)?tax\s*rate\b/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.taxRatePct) out.taxRatePct = v;
    } else if (/\b(?:pro\s*forma|post[\s-]*buyback)\s*(?:diluted\s*)?eps\b/i.test(low)) {
      const v = pick(row, "PER_SHARE");
      if (v && !out.proFormaEps) {
        out.proFormaEps = v;
        domainSignals += 2;
        explicitCapSignals += 1;
      }
    } else if (/\b(?:buyback\s*)?eps\s*accretion\s*(?:\/\s*\(dilution\)\s*)?(?:%|pct\b)/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.buybackAccretionPct) {
        out.buybackAccretionPct = v;
        domainSignals += 2;
        explicitCapSignals += 2;
      }
    } else if (/\b(?:buyback\s*)?eps\s*accretion(?:\s*\/\s*\(dilution\))?(?:\s*\(\$\)|\s*per\s*share)?\b/i.test(low)) {
      const v = pick(row, "PER_SHARE");
      if (v && !out.buybackAccretionDollar) {
        out.buybackAccretionDollar = v;
        domainSignals += 2;
        explicitCapSignals += 2;
      }
    } else if (/\b(?:standalone\s*|pre[\s-]*buyback\s*)?(?:diluted\s*)?eps\b/i.test(low)) {
      const v = pick(row, "PER_SHARE");
      if (v && !out.standaloneEps) out.standaloneEps = v;
    }
    // 6. TSR & ROIC vs WACC Spread
    else if (/\b(?:(?:1[\s-]*yr|1[\s-]*year|annual|total)?\s*(?:total\s*shareholder\s*return|\btsr\b))\b/i.test(low) && !/\(\$\)/.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.reportedTsrPct) {
        out.reportedTsrPct = v;
        domainSignals += 2;
        explicitCapSignals += 2;
        out.hasCoreCapAnchor = true;
      }
    } else if (/\b(?:roic\s*[-–—]\s*wacc\s*spread|economic\s*profit\s*spread|value\s*creation\s*spread)\b/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.roicWaccSpreadReported) {
        out.roicWaccSpreadReported = v;
        domainSignals += 2;
        explicitCapSignals += 1;
      }
    } else if (/\b(?:roic|return\s*on\s*invested\s*capital)\b/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.roicPct) {
        out.roicPct = v;
        domainSignals += 1;
      }
    } else if (/\b(?:wacc|weighted\s*average\s*cost\s*of\s*capital)\b/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.waccPct) {
        out.waccPct = v;
        domainSignals += 1;
      }
    }
  }

  // RT124-18: When share scale wasn't explicitly declared in banner, infer raw-vs-scaled shares via Buyback Spend / Repurchase Price consistency!
  if (!explicitShareScale && shareScale > 1 && out.shareRepurchases && out.sharesRepurchased) {
    const refPx = out.repurchasePrice?.val ?? out.sharePrice?.val;
    if (refPx && refPx > 0) {
      const impliedRaw = out.shareRepurchases.val / refPx;
      const unscaledSh = out.sharesRepurchased.val / shareScale;
      if (
        impliedRaw > 0 &&
        Math.abs(unscaledSh - impliedRaw) / impliedRaw < 0.05 &&
        Math.abs(out.sharesRepurchased.val - impliedRaw) / impliedRaw > 0.5
      ) {
        const div = (entry?: { val: number; ref: CapAllocCellRef }) => {
          if (entry) entry.val = entry.val / shareScale;
        };
        div(out.sharesRepurchased);
        div(out.beginningShares);
        div(out.weightedAvgShares);
        div(out.sbcSharesIssued);
        div(out.endingShares);
      }
    }
  }

  out.score = domainSignals;
  out.explicitCapSignals = explicitCapSignals;
  return out;
}

function extractPdfCapAlloc(pdfDoc: PdfExtractionResult, forcedCurrency?: string): ParsedCapSheet | undefined {
  let best: ParsedCapSheet | undefined;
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
    // RT124-01: Canonical PDF extractor emits numeric-only `tbl.headers` (0-based matching `c.colIndex`),
    // so place `"Line Item"` in col 1 and headers at `idx + 2` (matching data at `c.colIndex + 2`)!
    // If a synthetic fixture included a label header at `headers[0]` AND starts `colIndex` at 1, keep alignment exact too.
    const minCellCol = tbl.rows.reduce(
      (mn, row) => Math.min(mn, ...row.cells.map((c) => c.colIndex)),
      Number.POSITIVE_INFINITY,
    );
    const headerHasLabelCol =
      minCellCol >= 1 && tbl.headers.length > 0 && /^(?:line\s*item|metric|item|description|label|account)$/i.test(tbl.headers[0]!.trim());
    if (headerHasLabelCol) {
      tbl.headers.forEach((h, idx) => addCell(2, idx + 1, h));
      tbl.rows.forEach((row, rIdx) => {
        const rNum = rIdx + 3;
        addCell(rNum, 1, row.label);
        row.cells.forEach((c) => {
          const valNum = Number(c.parsed.valueMicro) / 1_000_000;
          const textVal = c.parsed.isPercent ? `${valNum}%` : valNum;
          addCell(rNum, c.colIndex + 1, textVal);
        });
      });
    } else {
      addCell(2, 1, "Line Item");
      tbl.headers.forEach((h, idx) => addCell(2, idx + 2, h));
      tbl.rows.forEach((row, rIdx) => {
        const rNum = rIdx + 3;
        addCell(rNum, 1, row.label);
        row.cells.forEach((c) => {
          const valNum = Number(c.parsed.valueMicro) / 1_000_000;
          const textVal = c.parsed.isPercent ? `${valNum}%` : valNum;
          addCell(rNum, c.colIndex + 2, textVal);
        });
      });
    }
    const synthSheet: XlsxSheetModel = {
      name: sheetName,
      hidden: false,
      rowCount: tbl.rows.length + 2,
      colCount: Math.max(2, tbl.headers.length + 2),
      cells,
      headersByCol: new Map(),
      labelsByRow: new Map(),
    };
    const parsed = extractSheetCapAlloc(synthSheet, currency, { disableBannerScale: true, sourceKind: "pdf" });
    if (!best || parsed.score > best.score) best = parsed;
  }
  return best;
}

export function runCapitalAllocationAudit(
  input: CapitalAllocationInput,
  options?: CapitalAllocationOptions,
): CapitalAllocationReport {
  const evaluatedAtIso = new Date().toISOString();
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "workbook";

  let best: ParsedCapSheet | undefined;
  if (input.xlsxModel) {
    for (const s of input.xlsxModel.sheets) {
      const cand = extractSheetCapAlloc(s, options?.currency);
      if (!best || cand.score > best.score) best = cand;
    }
  }
  if ((!best || !best.hasCoreCapAnchor || best.explicitCapSignals < 2 || best.score < 3) && input.pdfDoc) {
    const pdfCand = extractPdfCapAlloc(input.pdfDoc, options?.currency);
    if (pdfCand && pdfCand.hasCoreCapAnchor && pdfCand.explicitCapSignals >= 2 && pdfCand.score >= 3) {
      best = pdfCand;
    }
  }

  const baseMetrics: CapitalAllocationMetrics = {
    currency: (options?.currency || best?.currency || "USD").toUpperCase(),
    capScore: 0,
    capGrade: "N/A",
  };

  // RT124-19: Require at least one core capital-allocation anchor so plain Valuation sheets (ROIC/WACC + Dividends Paid) stay INCOMPLETE!
  if (!best || !best.hasCoreCapAnchor || best.explicitCapSignals < 2 || best.score < 3) {
    return {
      engine: "Crossfoot Capital Allocation, Buyback EPS Accretion, Dividend Sustainability & TSR Engine",
      version: CROSSFOOT_VERSION,
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      metrics: baseMetrics,
      deploymentBuckets: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No Institutional Capital Allocation, Share Buyback EPS Accretion, Dividend Sustainability, or TSR schedule detected."],
    };
  }

  const ccy = baseMetrics.currency;
  const checks: CapAllocAuditCheck[] = [];
  const warnings: string[] = [];
  if (best.unformattedPctRows.length > 0) {
    const uniqUnfmt = [...new Set(best.unformattedPctRows)].slice(0, 6);
    warnings.push(`Unformatted percentage cells without explicit '%' format (${uniqUnfmt.join(", ")}) were interpreted using sheet-wide ratio convention.`);
  }
  let seq = 1;
  const nextId = () => `CAP-${seq++}`;

  const localMoneyTol = (refVal: number) =>
    options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? Math.max(options.materiality, 1e-6)
      : Math.max(Math.min(Math.abs(refVal) * 0.0025, 2_000_000), 1);
  const localShareTol = (refVal: number) => Math.max(Math.min(Math.abs(refVal) * 0.002, 100_000), 1);
  const perShareTol = 0.025;
  const pctTol = 0.25;
  const multTol = 0.15;

  // 0. Fail-Closed Formula Error Scan
  if (best.errorRefs.length > 0) {
    const uniq = best.errorRefs.slice(0, 12);
    checks.push({
      id: nextId(),
      kind: "CAP_EVAL_ERROR",
      sheetName: best.sheetName,
      category: "Formula Integrity",
      title: `Spreadsheet Formula Errors Detected on Capital Allocation Schedule (${best.errorRefs.length})`,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Fail-closed gate: ${uniq.map((e) => `${e.ref.sheet}!${e.ref.address} (${e.code})`).join(", ")}.`,
      refs: uniq.map((e) => e.ref),
    });
  }

  // 1. Free Cash Flow & Capital Deployment Footing
  baseMetrics.operatingCashFlow = best.ocf?.val;
  baseMetrics.capex = best.capex?.val;
  baseMetrics.netIncome = best.netIncome?.val;

  const computedFcf = best.ocf && best.capex ? best.ocf.val - best.capex.val : undefined;
  // RT124-06: Always use canonical recomputed FCF for downstream identities, watches & headline KPIs (never mask tampered FCF)!
  const effectiveFcf = computedFcf ?? best.fcf?.val;
  baseMetrics.freeCashFlow = effectiveFcf;

  if (computedFcf !== undefined && best.fcf) {
    const diff = best.fcf.val - computedFcf;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(computedFcf), Math.abs(best.ocf!.val)));
    checks.push({
      id: nextId(),
      kind: "CAP_FCF_DEPLOYMENT",
      sheetName: best.sheetName,
      category: "FCF & Deployment",
      title: "Free Cash Flow Identity (Operating Cash Flow − CapEx === FCF)",
      expectedValue: computedFcf,
      actualValue: best.fcf.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `OCF (${formatCapAllocMoney(best.ocf!.val, ccy)}) − CapEx (${formatCapAllocMoney(best.capex!.val, ccy)}) = ${formatCapAllocMoney(computedFcf, ccy)} vs Stated FCF ${formatCapAllocMoney(best.fcf.val, ccy)}.`,
      refs: [best.ocf!.ref, best.capex!.ref, best.fcf.ref],
    });
  }

  if (effectiveFcf !== undefined && best.netIncome && best.netIncome.val > 0) {
    const fcfConv = (effectiveFcf / best.netIncome.val) * 100;
    baseMetrics.fcfConversionPct = fcfConv;
    if (best.fcfConversionReported) {
      const diff = best.fcfConversionReported.val - fcfConv;
      const ok = Math.abs(diff) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "CAP_FCF_DEPLOYMENT",
        sheetName: best.sheetName,
        category: "FCF & Deployment",
        title: "FCF Conversion Proof (Free Cash Flow ÷ Net Income)",
        expectedValue: fcfConv,
        actualValue: best.fcfConversionReported.val,
        variance: diff,
        unit: "PCT",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Computed FCF Conversion = ${fcfConv.toFixed(1)}% vs Reported ${best.fcfConversionReported.val.toFixed(1)}%.`,
        refs: [...(best.fcf ? [best.fcf.ref] : []), best.netIncome.ref, best.fcfConversionReported.ref],
      });
    }
    if (fcfConv < 60) {
      checks.push({
        id: nextId(),
        kind: "CAP_FCF_DEPLOYMENT",
        sheetName: best.sheetName,
        category: "FCF & Deployment",
        title: `Weak FCF Conversion Watch (${fcfConv.toFixed(1)}% < 60%)`,
        expectedValue: 60,
        actualValue: fcfConv,
        variance: fcfConv - 60,
        unit: "PCT",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `Free Cash Flow (${formatCapAllocMoney(effectiveFcf, ccy)}) converts only ${fcfConv.toFixed(1)}% of Net Income (${formatCapAllocMoney(best.netIncome.val, ccy)}).`,
        refs: [...(best.fcf ? [best.fcf.ref] : []), best.netIncome.ref],
      });
    }
  }

  // Capital Returned & Total Deployed Buckets
  const divVal = best.dividendsPaid?.val ?? 0;
  const buyVal = best.shareRepurchases?.val ?? 0;
  const maVal = best.maAcquisitions?.val ?? 0;
  const debtVal = best.debtPaydown?.val ?? 0;
  baseMetrics.dividendsPaid = best.dividendsPaid?.val;
  baseMetrics.shareRepurchases = best.shareRepurchases?.val;
  baseMetrics.maAcquisitions = best.maAcquisitions?.val;
  baseMetrics.debtPaydown = best.debtPaydown?.val;

  const computedCapRet = best.dividendsPaid || best.shareRepurchases ? divVal + buyVal : undefined;
  // RT124-06: Use canonical recomputed Capital Returned for downstream ratios & headline KPIs!
  const effectiveCapRet = computedCapRet ?? best.totalCapitalReturned?.val;
  baseMetrics.totalCapitalReturned = effectiveCapRet;

  if (computedCapRet !== undefined && best.totalCapitalReturned) {
    const diff = best.totalCapitalReturned.val - computedCapRet;
    const ok = Math.abs(diff) <= localMoneyTol(computedCapRet);
    checks.push({
      id: nextId(),
      kind: "CAP_FCF_DEPLOYMENT",
      sheetName: best.sheetName,
      category: "FCF & Deployment",
      title: "Total Capital Returned Footing (Dividends + Share Repurchases)",
      expectedValue: computedCapRet,
      actualValue: best.totalCapitalReturned.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Dividends (${formatCapAllocMoney(divVal, ccy)}) + Buybacks (${formatCapAllocMoney(buyVal, ccy)}) = ${formatCapAllocMoney(computedCapRet, ccy)} vs Stated ${formatCapAllocMoney(best.totalCapitalReturned.val, ccy)}.`,
      refs: [
        ...(best.dividendsPaid ? [best.dividendsPaid.ref] : []),
        ...(best.shareRepurchases ? [best.shareRepurchases.ref] : []),
        best.totalCapitalReturned.ref,
      ],
    });
  }

  const rawBuckets: Array<{ label: string; amount: number; ref?: CapAllocCellRef }> = [];
  if (best.dividendsPaid) rawBuckets.push({ label: "Cash Dividends Paid", amount: best.dividendsPaid.val, ref: best.dividendsPaid.ref });
  if (best.shareRepurchases) rawBuckets.push({ label: "Share Repurchases", amount: best.shareRepurchases.val, ref: best.shareRepurchases.ref });
  if (best.maAcquisitions) rawBuckets.push({ label: "M&A Cash Acquisitions", amount: best.maAcquisitions.val, ref: best.maAcquisitions.ref });
  if (best.debtPaydown) rawBuckets.push({ label: "Debt Paydown", amount: best.debtPaydown.val, ref: best.debtPaydown.ref });

  const computedDeployed = rawBuckets.length > 0 ? rawBuckets.reduce((a, b) => a + b.amount, 0) : undefined;
  const effectiveDeployed = computedDeployed ?? best.totalCapitalDeployed?.val;
  baseMetrics.totalCapitalDeployed = effectiveDeployed;
  // RT124-16: Never let a tampered Total Capital Deployed = 0 blow up sharePct to 30,000,000,000%!
  const deployDenom =
    computedDeployed !== undefined && computedDeployed > 0
      ? computedDeployed
      : effectiveDeployed !== undefined && effectiveDeployed > 0
        ? effectiveDeployed
        : 0;
  const deploymentBuckets: CapAllocBucket[] = rawBuckets.map((b) => ({
    label: b.label,
    amount: b.amount,
    sharePct: deployDenom > 0 ? (b.amount / deployDenom) * 100 : 0,
    ref: b.ref,
  }));

  if (computedDeployed !== undefined && best.totalCapitalDeployed) {
    const diff = best.totalCapitalDeployed.val - computedDeployed;
    const ok = Math.abs(diff) <= localMoneyTol(computedDeployed);
    checks.push({
      id: nextId(),
      kind: "CAP_FCF_DEPLOYMENT",
      sheetName: best.sheetName,
      category: "FCF & Deployment",
      title: "Total Capital Deployed Footing (Dividends + Buybacks + M&A + Debt Paydown)",
      expectedValue: computedDeployed,
      actualValue: best.totalCapitalDeployed.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Sum of deployment buckets (${formatCapAllocMoney(computedDeployed, ccy)}) vs Stated Total Capital Deployed (${formatCapAllocMoney(best.totalCapitalDeployed.val, ccy)}).`,
      refs: [...rawBuckets.filter((b) => b.ref).map((b) => b.ref!), best.totalCapitalDeployed.ref],
    });
  }

  if (effectiveCapRet !== undefined && effectiveFcf !== undefined && effectiveFcf > 0) {
    const capRetFcfPct = (effectiveCapRet / effectiveFcf) * 100;
    baseMetrics.capitalReturnFcfRatioPct = capRetFcfPct;
    if (best.capReturnFcfRatioReported) {
      const diff = best.capReturnFcfRatioReported.val - capRetFcfPct;
      const ok = Math.abs(diff) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "CAP_FCF_DEPLOYMENT",
        sheetName: best.sheetName,
        category: "FCF & Deployment",
        title: "Capital Return Payout Ratio Proof (Total Capital Returned ÷ FCF)",
        expectedValue: capRetFcfPct,
        actualValue: best.capReturnFcfRatioReported.val,
        variance: diff,
        unit: "PCT",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Total Capital Returned (${formatCapAllocMoney(effectiveCapRet, ccy)}) ÷ FCF (${formatCapAllocMoney(effectiveFcf, ccy)}) = ${capRetFcfPct.toFixed(1)}% vs Reported ${best.capReturnFcfRatioReported.val.toFixed(1)}%.`,
        refs: [...(best.totalCapitalReturned ? [best.totalCapitalReturned.ref] : []), ...(best.fcf ? [best.fcf.ref] : []), best.capReturnFcfRatioReported.ref],
      });
    }
    if (capRetFcfPct > 100.5) {
      checks.push({
        id: nextId(),
        kind: "CAP_FCF_DEPLOYMENT",
        sheetName: best.sheetName,
        category: "FCF & Deployment",
        title: `Debt-Funded / Balance-Sheet Capital Return Watch (${capRetFcfPct.toFixed(1)}% of FCF)`,
        expectedValue: 100,
        actualValue: capRetFcfPct,
        variance: capRetFcfPct - 100,
        unit: "PCT",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `Total capital returned (${formatCapAllocMoney(effectiveCapRet, ccy)}) exceeds 100% of Free Cash Flow (${formatCapAllocMoney(effectiveFcf, ccy)}) — funded via cash draw or incremental leverage.`,
        refs: [...(best.totalCapitalReturned ? [best.totalCapitalReturned.ref] : []), ...(best.fcf ? [best.fcf.ref] : [])],
      });
    }
  } else if (effectiveCapRet !== undefined && effectiveCapRet > 0 && effectiveFcf !== undefined && effectiveFcf <= 0) {
    checks.push({
      id: nextId(),
      kind: "CAP_FCF_DEPLOYMENT",
      sheetName: best.sheetName,
      category: "FCF & Deployment",
      title: "Debt-Funded Capital Return Watch (Negative / Zero Free Cash Flow)",
      expectedValue: 0,
      actualValue: effectiveFcf,
      variance: effectiveFcf,
      unit: "MONEY",
      currency: ccy,
      status: "WARNING",
      severity: "AMBER",
      detail: `Company returned ${formatCapAllocMoney(effectiveCapRet, ccy)} to shareholders despite negative/zero Free Cash Flow (${formatCapAllocMoney(effectiveFcf, ccy)}).`,
      refs: [...(best.fcf ? [best.fcf.ref] : [])],
    });
  }

  // 2. Dividend Sustainability, Coverage & Yield Proofs
  const sharePrice = options?.sharePrice !== undefined ? options.sharePrice : best.sharePrice?.val;
  baseMetrics.beginningPrice = best.beginningPrice?.val;
  baseMetrics.sharePrice = sharePrice;
  baseMetrics.repurchasePrice = best.repurchasePrice?.val;
  baseMetrics.dps = best.dps?.val;

  // RT124-12: Prefer explicit weighted-average shares for DPS; otherwise use canonical beginning/recomputed ending shares (never silently cherry-pick!).
  const repPricePre = best.repurchasePrice?.val ?? sharePrice;
  const compSharesRepPre = best.shareRepurchases && repPricePre && repPricePre > 0 ? best.shareRepurchases.val / repPricePre : best.sharesRepurchased?.val;
  const compEndShPre =
    best.beginningShares && compSharesRepPre !== undefined
      ? best.beginningShares.val - compSharesRepPre + (best.sbcSharesIssued?.val ?? 0)
      : best.endingShares?.val;
  const sharesForDps = best.weightedAvgShares?.val ?? best.beginningShares?.val ?? compEndShPre;
  const sharesForDpsRef = best.weightedAvgShares?.ref ?? best.beginningShares?.ref ?? best.endingShares?.ref;
  if (best.dividendsPaid && sharesForDps && sharesForDps > 0) {
    const expectedDps = best.dividendsPaid.val / sharesForDps;
    if (!baseMetrics.dps) baseMetrics.dps = expectedDps;
    if (best.dps) {
      const diff = best.dps.val - expectedDps;
      const ok = Math.abs(diff) <= perShareTol;
      checks.push({
        id: nextId(),
        kind: "CAP_DIVIDEND_SUSTAINABILITY",
        sheetName: best.sheetName,
        category: "Dividend Sustainability",
        title: "Dividend per Share (DPS) Proof (Cash Dividends ÷ Diluted Shares)",
        expectedValue: expectedDps,
        actualValue: best.dps.val,
        variance: diff,
        unit: "PER_SHARE",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Computed DPS = ${formatCapAllocPerShare(expectedDps, ccy)} vs Stated ${formatCapAllocPerShare(best.dps.val, ccy)}.`,
        refs: [best.dividendsPaid.ref, ...(sharesForDpsRef ? [sharesForDpsRef] : []), best.dps.ref],
      });
    }
  }

  const effectiveDps = baseMetrics.dps;
  let computedDivYieldPct: number | undefined;
  if (effectiveDps !== undefined && sharePrice && sharePrice > 0) {
    computedDivYieldPct = (effectiveDps / sharePrice) * 100;
    baseMetrics.dividendYieldPct = computedDivYieldPct;
    if (best.dividendYieldReported) {
      const diff = best.dividendYieldReported.val - computedDivYieldPct;
      const ok = Math.abs(diff) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "CAP_DIVIDEND_SUSTAINABILITY",
        sheetName: best.sheetName,
        category: "Dividend Sustainability",
        title: "Dividend Yield % Proof (Annual DPS ÷ Share Price)",
        expectedValue: computedDivYieldPct,
        actualValue: best.dividendYieldReported.val,
        variance: diff,
        unit: "PCT",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${formatCapAllocPerShare(effectiveDps, ccy)} ÷ ${formatCapAllocPerShare(sharePrice, ccy)} = ${computedDivYieldPct.toFixed(2)}% vs Reported ${best.dividendYieldReported.val.toFixed(2)}%.`,
        refs: [...(best.dps ? [best.dps.ref] : []), ...(best.sharePrice ? [best.sharePrice.ref] : []), best.dividendYieldReported.ref],
      });
    }
  }

  if (best.dividendsPaid && best.netIncome && best.netIncome.val > 0) {
    const earnPayout = (best.dividendsPaid.val / best.netIncome.val) * 100;
    baseMetrics.earningsPayoutPct = earnPayout;
    if (best.earningsPayoutReported) {
      const diff = best.earningsPayoutReported.val - earnPayout;
      const ok = Math.abs(diff) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "CAP_DIVIDEND_SUSTAINABILITY",
        sheetName: best.sheetName,
        category: "Dividend Sustainability",
        title: "Earnings Dividend Payout Ratio Proof (Dividends ÷ Net Income)",
        expectedValue: earnPayout,
        actualValue: best.earningsPayoutReported.val,
        variance: diff,
        unit: "PCT",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Dividends (${formatCapAllocMoney(best.dividendsPaid.val, ccy)}) ÷ Net Income (${formatCapAllocMoney(best.netIncome.val, ccy)}) = ${earnPayout.toFixed(1)}% vs Reported ${best.earningsPayoutReported.val.toFixed(1)}%.`,
        refs: [best.dividendsPaid.ref, best.netIncome.ref, best.earningsPayoutReported.ref],
      });
    }
  }

  if (best.dividendsPaid && best.dividendsPaid.val > 0 && effectiveFcf !== undefined) {
    if (effectiveFcf > 0) {
      const fcfDivPayout = (best.dividendsPaid.val / effectiveFcf) * 100;
      const divCov = effectiveFcf / best.dividendsPaid.val;
      baseMetrics.fcfDividendPayoutPct = fcfDivPayout;
      baseMetrics.dividendCoverageX = divCov;

      if (best.fcfDividendPayoutReported) {
        const diff = best.fcfDividendPayoutReported.val - fcfDivPayout;
        const ok = Math.abs(diff) <= pctTol;
        checks.push({
          id: nextId(),
          kind: "CAP_DIVIDEND_SUSTAINABILITY",
          sheetName: best.sheetName,
          category: "Dividend Sustainability",
          title: "FCF Dividend Payout Ratio Proof (Dividends ÷ FCF)",
          expectedValue: fcfDivPayout,
          actualValue: best.fcfDividendPayoutReported.val,
          variance: diff,
          unit: "PCT",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          detail: `Dividends ÷ FCF = ${fcfDivPayout.toFixed(1)}% vs Reported ${best.fcfDividendPayoutReported.val.toFixed(1)}%.`,
          refs: [best.dividendsPaid.ref, ...(best.fcf ? [best.fcf.ref] : []), best.fcfDividendPayoutReported.ref],
        });
      }

      if (best.dividendCoverageReported) {
        const diff = best.dividendCoverageReported.val - divCov;
        const ok = Math.abs(diff) <= multTol;
        checks.push({
          id: nextId(),
          kind: "CAP_DIVIDEND_SUSTAINABILITY",
          sheetName: best.sheetName,
          category: "Dividend Sustainability",
          title: "FCF Dividend Coverage Proof (FCF ÷ Cash Dividends)",
          expectedValue: divCov,
          actualValue: best.dividendCoverageReported.val,
          variance: diff,
          unit: "MULTIPLE",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          detail: `FCF (${formatCapAllocMoney(effectiveFcf, ccy)}) ÷ Dividends (${formatCapAllocMoney(best.dividendsPaid.val, ccy)}) = ${divCov.toFixed(2)}× vs Reported ${best.dividendCoverageReported.val.toFixed(2)}×.`,
          refs: [...(best.fcf ? [best.fcf.ref] : []), best.dividendsPaid.ref, best.dividendCoverageReported.ref],
        });
      }

      if (fcfDivPayout > 85) {
        checks.push({
          id: nextId(),
          kind: "CAP_DIVIDEND_SUSTAINABILITY",
          sheetName: best.sheetName,
          category: "Dividend Sustainability",
          title: `Dividend Cut Risk Watch (FCF Dividend Payout ${fcfDivPayout.toFixed(1)}% > 85%)`,
          expectedValue: 85,
          actualValue: fcfDivPayout,
          variance: fcfDivPayout - 85,
          unit: "PCT",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          detail: `Cash dividends consume ${fcfDivPayout.toFixed(1)}% of Free Cash Flow (coverage ${divCov.toFixed(2)}×) — thin margin of safety for dividend sustainability.`,
          refs: [best.dividendsPaid.ref, ...(best.fcf ? [best.fcf.ref] : [])],
        });
      }
    } else {
      checks.push({
        id: nextId(),
        kind: "CAP_DIVIDEND_SUSTAINABILITY",
        sheetName: best.sheetName,
        category: "Dividend Sustainability",
        title: "Dividend Sustainability Alert (Uncovered by Negative / Zero FCF)",
        expectedValue: 0,
        actualValue: effectiveFcf,
        variance: effectiveFcf,
        unit: "MONEY",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `Cash dividend (${formatCapAllocMoney(best.dividendsPaid.val, ccy)}) is uncovered by Free Cash Flow (${formatCapAllocMoney(effectiveFcf, ccy)}).`,
        refs: [best.dividendsPaid.ref, ...(best.fcf ? [best.fcf.ref] : [])],
      });
    }
  }

  // 3. Share Buyback Mechanics, SBC Stealth Dilution & Buyback EPS Accretion
  const repPrice = best.repurchasePrice?.val ?? sharePrice;
  baseMetrics.beginningShares = best.beginningShares?.val;
  baseMetrics.sbcSharesIssued = best.sbcSharesIssued?.val;

  const computedSharesRep = best.shareRepurchases && repPrice && repPrice > 0 ? best.shareRepurchases.val / repPrice : undefined;
  const effectiveSharesRep = computedSharesRep ?? best.sharesRepurchased?.val;
  baseMetrics.sharesRepurchased = effectiveSharesRep;

  if (computedSharesRep !== undefined && best.sharesRepurchased) {
    const diff = best.sharesRepurchased.val - computedSharesRep;
    const ok = Math.abs(diff) <= localShareTol(computedSharesRep);
    checks.push({
      id: nextId(),
      kind: "CAP_BUYBACK_ACCRETION",
      sheetName: best.sheetName,
      category: "Buybacks & EPS Accretion",
      title: "Shares Repurchased Proof (Buyback Spend ÷ Avg Repurchase Price)",
      expectedValue: computedSharesRep,
      actualValue: best.sharesRepurchased.val,
      variance: diff,
      unit: "SHARES",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `${formatCapAllocMoney(best.shareRepurchases!.val, ccy)} ÷ ${formatCapAllocPerShare(repPrice!, ccy)} = ${formatCapAllocShares(computedSharesRep)} vs Stated ${formatCapAllocShares(best.sharesRepurchased.val)}.`,
      refs: [best.shareRepurchases!.ref, ...(best.repurchasePrice ? [best.repurchasePrice.ref] : best.sharePrice ? [best.sharePrice.ref] : []), best.sharesRepurchased.ref],
    });
  }

  const sbcSh = best.sbcSharesIssued?.val ?? 0;
  const computedEndSh =
    best.beginningShares && effectiveSharesRep !== undefined ? best.beginningShares.val - effectiveSharesRep + sbcSh : undefined;
  // RT124-06: Use canonical recomputed Ending Diluted Shares for downstream EPS & dilution metrics!
  const effectiveEndSh = computedEndSh ?? best.endingShares?.val;
  baseMetrics.endingShares = effectiveEndSh;

  if (computedEndSh !== undefined && best.endingShares) {
    const diff = best.endingShares.val - computedEndSh;
    const ok = Math.abs(diff) <= localShareTol(best.beginningShares!.val);
    checks.push({
      id: nextId(),
      kind: "CAP_BUYBACK_ACCRETION",
      sheetName: best.sheetName,
      category: "Buybacks & EPS Accretion",
      title: "Diluted Share Count Rollforward (Beg Shares − Repurchased + SBC Issued === End Shares)",
      expectedValue: computedEndSh,
      actualValue: best.endingShares.val,
      variance: diff,
      unit: "SHARES",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `${formatCapAllocShares(best.beginningShares!.val)} − ${formatCapAllocShares(effectiveSharesRep!)} + ${formatCapAllocShares(sbcSh)} = ${formatCapAllocShares(computedEndSh)} vs Stated ${formatCapAllocShares(best.endingShares.val)}.`,
      refs: [
        best.beginningShares!.ref,
        ...(best.sharesRepurchased ? [best.sharesRepurchased.ref] : []),
        ...(best.sbcSharesIssued ? [best.sbcSharesIssued.ref] : []),
        best.endingShares.ref,
      ],
    });
  }

  if (effectiveSharesRep !== undefined && effectiveSharesRep > 0 && best.sbcSharesIssued && best.sbcSharesIssued.val >= effectiveSharesRep) {
    checks.push({
      id: nextId(),
      kind: "CAP_BUYBACK_ACCRETION",
      sheetName: best.sheetName,
      category: "Buybacks & EPS Accretion",
      title: `SBC Stealth Dilution Watch (SBC Issued ${formatCapAllocShares(best.sbcSharesIssued.val)} >= Buyback Shares ${formatCapAllocShares(effectiveSharesRep)})`,
      expectedValue: effectiveSharesRep,
      actualValue: best.sbcSharesIssued.val,
      variance: best.sbcSharesIssued.val - effectiveSharesRep,
      unit: "SHARES",
      currency: ccy,
      status: "WARNING",
      severity: "AMBER",
      detail: `Stock-based compensation share issuance (${formatCapAllocShares(best.sbcSharesIssued.val)}) fully offsets gross share repurchases (${formatCapAllocShares(effectiveSharesRep)}) — zero net share count reduction.`,
      refs: [best.sbcSharesIssued.ref, ...(best.sharesRepurchased ? [best.sharesRepurchased.ref] : [])],
    });
  }

  if (best.beginningShares && effectiveEndSh !== undefined && best.beginningShares.val > 0) {
    baseMetrics.netShareReductionPct = ((best.beginningShares.val - effectiveEndSh) / best.beginningShares.val) * 100;
  }

  // Buyback Yield & Total Shareholder Yield
  const effectiveMcap = best.marketCap?.val ?? (effectiveEndSh && sharePrice ? effectiveEndSh * sharePrice : undefined);
  baseMetrics.marketCap = effectiveMcap;
  let computedBuybackYieldPct: number | undefined;
  if (best.shareRepurchases && effectiveMcap && effectiveMcap > 0) {
    const grossBy = (best.shareRepurchases.val / effectiveMcap) * 100;
    const netBy =
      best.sbcSharesIssued && repPrice
        ? ((best.shareRepurchases.val - best.sbcSharesIssued.val * repPrice) / effectiveMcap) * 100
        : grossBy;
    // RT124-12: Explicitly distinguish Net Buyback Yield vs Gross Buyback Yield by row label (never silently switch!).
    const expectNet = Boolean(best.buybackYieldReported?.isNet);
    computedBuybackYieldPct = expectNet ? netBy : grossBy;
    baseMetrics.buybackYieldPct = computedBuybackYieldPct;
    if (best.buybackYieldReported) {
      const diff = best.buybackYieldReported.val - computedBuybackYieldPct;
      const ok = Math.abs(diff) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "CAP_BUYBACK_ACCRETION",
        sheetName: best.sheetName,
        category: "Buybacks & EPS Accretion",
        title: expectNet
          ? "Net Buyback Yield % Proof ((Repurchases − SBC Issuance) ÷ Market Cap)"
          : "Buyback Yield % Proof (Share Repurchases ÷ Market Cap)",
        expectedValue: computedBuybackYieldPct,
        actualValue: best.buybackYieldReported.val,
        variance: diff,
        unit: "PCT",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Computed ${expectNet ? "Net " : ""}Buyback Yield = ${computedBuybackYieldPct.toFixed(2)}% vs Reported ${best.buybackYieldReported.val.toFixed(2)}%.`,
        refs: [best.shareRepurchases.ref, ...(best.marketCap ? [best.marketCap.ref] : []), best.buybackYieldReported.ref],
      });
    }
  }

  // Buyback EPS Accretion / (Dilution) Proof
  const fundingRate = options?.fundingRatePct !== undefined ? options.fundingRatePct : best.fundingRatePct?.val;
  const taxRateExplicit = options?.taxRatePct !== undefined ? options.taxRatePct : best.taxRatePct?.val;
  const taxRate = taxRateExplicit ?? 25;
  if (taxRateExplicit === undefined && best.netIncome && best.shareRepurchases && fundingRate !== undefined) {
    warnings.push("Marginal tax rate not found on schedule; defaulted to 25.0% for after-tax buyback funding cost.");
  }
  baseMetrics.fundingRatePct = fundingRate;
  baseMetrics.taxRatePct = taxRateExplicit;
  baseMetrics.standaloneEps = best.standaloneEps?.val;

  const standaloneEpsVal =
    best.standaloneEps?.val ?? (best.netIncome && best.beginningShares && best.beginningShares.val > 0 ? best.netIncome.val / best.beginningShares.val : undefined);
  baseMetrics.standaloneEps = standaloneEpsVal;

  if (best.netIncome && best.shareRepurchases && fundingRate !== undefined) {
    const afterTaxCost = best.shareRepurchases.val * (fundingRate / 100) * (1 - taxRate / 100);
    const compPfNi = best.netIncome.val - afterTaxCost;
    // RT124-06: Always use canonical recomputed Pro Forma NI & Pro Forma EPS downstream (never let tampered values mask accretion breaks)!
    baseMetrics.proFormaNetIncome = compPfNi;
    if (best.proFormaNetIncome) {
      const diff = best.proFormaNetIncome.val - compPfNi;
      const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(best.netIncome.val), Math.abs(compPfNi)));
      checks.push({
        id: nextId(),
        kind: "CAP_BUYBACK_ACCRETION",
        sheetName: best.sheetName,
        category: "Buybacks & EPS Accretion",
        title: "Post-Buyback Pro Forma Net Income Proof (Standalone NI − After-Tax Funding Cost)",
        expectedValue: compPfNi,
        actualValue: best.proFormaNetIncome.val,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Standalone NI (${formatCapAllocMoney(best.netIncome.val, ccy)}) − After-Tax Funding Cost (${formatCapAllocMoney(afterTaxCost, ccy)}) = ${formatCapAllocMoney(compPfNi, ccy)} vs Stated ${formatCapAllocMoney(best.proFormaNetIncome.val, ccy)}.`,
        refs: [best.netIncome.ref, best.shareRepurchases.ref, best.proFormaNetIncome.ref],
      });
    }

    const effPfNi = compPfNi;
    if (effectiveEndSh && effectiveEndSh > 0) {
      const compPfEps = effPfNi / effectiveEndSh;
      baseMetrics.proFormaEps = compPfEps;
      if (best.proFormaEps) {
        const diff = best.proFormaEps.val - compPfEps;
        const ok = Math.abs(diff) <= perShareTol;
        checks.push({
          id: nextId(),
          kind: "CAP_BUYBACK_ACCRETION",
          sheetName: best.sheetName,
          category: "Buybacks & EPS Accretion",
          title: "Post-Buyback Pro Forma EPS Proof (Pro Forma NI ÷ Ending Diluted Shares)",
          expectedValue: compPfEps,
          actualValue: best.proFormaEps.val,
          variance: diff,
          unit: "PER_SHARE",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          detail: `${formatCapAllocMoney(effPfNi, ccy)} ÷ ${formatCapAllocShares(effectiveEndSh)} = ${formatCapAllocPerShare(compPfEps, ccy)} vs Stated ${formatCapAllocPerShare(best.proFormaEps.val, ccy)}.`,
          refs: [...(best.proFormaNetIncome ? [best.proFormaNetIncome.ref] : []), ...(best.endingShares ? [best.endingShares.ref] : []), best.proFormaEps.ref],
        });
      }

      if (standaloneEpsVal !== undefined && Math.abs(standaloneEpsVal) > 1e-6) {
        const effPfEps = compPfEps;
        const accrDollar = effPfEps - standaloneEpsVal;
        const accrPct = (accrDollar / Math.abs(standaloneEpsVal)) * 100;
        baseMetrics.buybackEpsAccretionDollar = accrDollar;
        baseMetrics.buybackEpsAccretionPct = accrPct;

        if (best.buybackAccretionDollar) {
          const diff = best.buybackAccretionDollar.val - accrDollar;
          const ok = Math.abs(diff) <= perShareTol;
          checks.push({
            id: nextId(),
            kind: "CAP_BUYBACK_ACCRETION",
            sheetName: best.sheetName,
            category: "Buybacks & EPS Accretion",
            title: "Buyback EPS Accretion / (Dilution) $ Proof (Pro Forma EPS − Standalone EPS)",
            expectedValue: accrDollar,
            actualValue: best.buybackAccretionDollar.val,
            variance: diff,
            unit: "PER_SHARE",
            currency: ccy,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            detail: `${formatCapAllocPerShare(effPfEps, ccy)} − ${formatCapAllocPerShare(standaloneEpsVal, ccy)} = ${formatCapAllocPerShare(accrDollar, ccy)} vs Stated ${formatCapAllocPerShare(best.buybackAccretionDollar.val, ccy)}.`,
            refs: [...(best.proFormaEps ? [best.proFormaEps.ref] : []), ...(best.standaloneEps ? [best.standaloneEps.ref] : []), best.buybackAccretionDollar.ref],
          });
        }
        if (best.buybackAccretionPct) {
          const diff = best.buybackAccretionPct.val - accrPct;
          const ok = Math.abs(diff) <= pctTol;
          checks.push({
            id: nextId(),
            kind: "CAP_BUYBACK_ACCRETION",
            sheetName: best.sheetName,
            category: "Buybacks & EPS Accretion",
            title: "Buyback EPS Accretion / (Dilution) % Proof",
            expectedValue: accrPct,
            actualValue: best.buybackAccretionPct.val,
            variance: diff,
            unit: "PCT",
            currency: ccy,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            detail: `Computed EPS Accretion = ${accrPct >= 0 ? "+" : ""}${accrPct.toFixed(2)}% vs Stated ${best.buybackAccretionPct.val >= 0 ? "+" : ""}${best.buybackAccretionPct.val.toFixed(2)}%.`,
            refs: [best.buybackAccretionPct.ref],
          });
        }
      }
    }
  }

  // 4. Total Shareholder Yield, TSR & ROIC − WACC Spread Proofs
  const effDivY = computedDivYieldPct ?? best.dividendYieldReported?.val;
  const effBuyY = computedBuybackYieldPct ?? best.buybackYieldReported?.val;
  if (effDivY !== undefined && effBuyY !== undefined) {
    const totShYield = effDivY + effBuyY;
    baseMetrics.totalShareholderYieldPct = totShYield;
    if (best.totalShareholderYieldReported) {
      const diff = best.totalShareholderYieldReported.val - totShYield;
      const ok = Math.abs(diff) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "CAP_TSR_ROIC_SPREAD",
        sheetName: best.sheetName,
        category: "TSR & ROIC Spread",
        title: "Total Shareholder Yield Proof (Dividend Yield % + Buyback Yield %)",
        expectedValue: totShYield,
        actualValue: best.totalShareholderYieldReported.val,
        variance: diff,
        unit: "PCT",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${effDivY.toFixed(2)}% + ${effBuyY.toFixed(2)}% = ${totShYield.toFixed(2)}% vs Stated ${best.totalShareholderYieldReported.val.toFixed(2)}%.`,
        refs: [
          ...(best.dividendYieldReported ? [best.dividendYieldReported.ref] : []),
          ...(best.buybackYieldReported ? [best.buybackYieldReported.ref] : []),
          best.totalShareholderYieldReported.ref,
        ],
      });
    }
  }

  if (best.beginningPrice && best.beginningPrice.val > 0 && sharePrice !== undefined) {
    const tsr = (((sharePrice - best.beginningPrice.val) + (effectiveDps ?? 0)) / best.beginningPrice.val) * 100;
    baseMetrics.computedTsrPct = tsr;
    baseMetrics.reportedTsrPct = best.reportedTsrPct?.val;
    if (best.reportedTsrPct) {
      const diff = best.reportedTsrPct.val - tsr;
      const ok = Math.abs(diff) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "CAP_TSR_ROIC_SPREAD",
        sheetName: best.sheetName,
        category: "TSR & ROIC Spread",
        title: "Total Shareholder Return (TSR) Proof (((End Price − Beg Price) + DPS) ÷ Beg Price)",
        expectedValue: tsr,
        actualValue: best.reportedTsrPct.val,
        variance: diff,
        unit: "PCT",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Computed TSR = ${tsr >= 0 ? "+" : ""}${tsr.toFixed(2)}% vs Reported ${best.reportedTsrPct.val >= 0 ? "+" : ""}${best.reportedTsrPct.val.toFixed(2)}%.`,
        refs: [best.beginningPrice.ref, ...(best.sharePrice ? [best.sharePrice.ref] : []), ...(best.dps ? [best.dps.ref] : []), best.reportedTsrPct.ref],
      });
    }
  }

  if (best.roicPct && best.waccPct) {
    const spread = best.roicPct.val - best.waccPct.val;
    baseMetrics.roicPct = best.roicPct.val;
    baseMetrics.waccPct = best.waccPct.val;
    baseMetrics.roicWaccSpreadPct = spread;
    if (best.roicWaccSpreadReported) {
      const diff = best.roicWaccSpreadReported.val - spread;
      const ok = Math.abs(diff) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "CAP_TSR_ROIC_SPREAD",
        sheetName: best.sheetName,
        category: "TSR & ROIC Spread",
        title: "ROIC − WACC Economic Value Creation Spread Proof",
        expectedValue: spread,
        actualValue: best.roicWaccSpreadReported.val,
        variance: diff,
        unit: "PCT",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `ROIC (${best.roicPct.val.toFixed(2)}%) − WACC (${best.waccPct.val.toFixed(2)}%) = ${spread >= 0 ? "+" : ""}${spread.toFixed(2)}% vs Stated ${best.roicWaccSpreadReported.val.toFixed(2)}%.`,
        refs: [best.roicPct.ref, best.waccPct.ref, best.roicWaccSpreadReported.ref],
      });
    }
    if (spread < 0) {
      checks.push({
        id: nextId(),
        kind: "CAP_TSR_ROIC_SPREAD",
        sheetName: best.sheetName,
        category: "TSR & ROIC Spread",
        title: `Value Destruction Watch (ROIC ${best.roicPct.val.toFixed(1)}% < WACC ${best.waccPct.val.toFixed(1)}%)`,
        expectedValue: best.waccPct.val,
        actualValue: best.roicPct.val,
        variance: spread,
        unit: "PCT",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `Return on Invested Capital (${best.roicPct.val.toFixed(1)}%) trails WACC (${best.waccPct.val.toFixed(1)}%) by ${Math.abs(spread).toFixed(1)} pp — reinvesting capital below hurdle rate destroys intrinsic value.`,
        refs: [best.roicPct.ref, best.waccPct.ref],
      });
    }
  }

  if (checks.length === 0) {
    return {
      engine: "Crossfoot Capital Allocation, Buyback EPS Accretion, Dividend Sustainability & TSR Engine",
      version: CROSSFOOT_VERSION,
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      metrics: baseMetrics,
      deploymentBuckets,
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No Institutional Capital Allocation, Share Buyback, Dividend Sustainability, or TSR checks could be proven."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CapitalAllocationReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  const rawScore = Math.max(0, Math.min(100, Math.round(100 - failCount * 22 - warningCount * 7)));
  const capGrade: CapitalAllocationMetrics["capGrade"] =
    rawScore >= 97 ? "A+" : rawScore >= 90 ? "A" : rawScore >= 80 ? "B" : rawScore >= 70 ? "C" : rawScore >= 60 ? "D" : "F";
  baseMetrics.capScore = rawScore;
  baseMetrics.capGrade = capGrade;

  return {
    engine: "Crossfoot Capital Allocation, Buyback EPS Accretion, Dividend Sustainability & TSR Engine",
    version: CROSSFOOT_VERSION,
    sourceName,
    evaluatedAtIso,
    overallStatus,
    metrics: baseMetrics,
    deploymentBuckets,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

export function renderCapitalAllocationMarkdown(
  report: CapitalAllocationReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency;
  const lines: string[] = [];
  lines.push("# Crossfoot Institutional Capital Allocation, Buyback EPS Accretion & TSR Audit Memo");
  lines.push("");
  lines.push(`- **Company / Board Deck:** ${escMd(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy || engagement?.reviewer) {
    lines.push(`- **Prepared By / Reviewer:** ${escMd(engagement?.preparedBy ?? "—")} / ${escMd(engagement?.reviewer ?? "—")}`);
  }
  lines.push(`- **Capital Allocation Score:** **${m.capScore}/100 (Grade ${m.capGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`);
  lines.push(
    `- **Key Metrics:** FCF ${m.freeCashFlow !== undefined ? formatCapAllocMoney(m.freeCashFlow, ccy) : "—"} · Capital Returned ${m.totalCapitalReturned !== undefined ? formatCapAllocMoney(m.totalCapitalReturned, ccy) : "—"} · Shareholder Yield ${m.totalShareholderYieldPct !== undefined ? `${m.totalShareholderYieldPct.toFixed(2)}%` : "—"} · Buyback Accretion ${m.buybackEpsAccretionPct !== undefined ? `${m.buybackEpsAccretionPct >= 0 ? "+" : ""}${m.buybackEpsAccretionPct.toFixed(2)}%` : "—"}`,
  );
  lines.push("");

  if (report.checks.length > 0) {
    lines.push("## Capital Allocation, Dividend, Buyback & TSR Checks");
    lines.push("| ID | Category | Check | Expected | Actual | Variance | Status | Detail |");
    lines.push("| --- | --- | --- | ---: | ---: | ---: | :---: | --- |");
    const fmt = (v: number | undefined, u: CapAllocAuditCheck["unit"], c: string, isVar: boolean) => {
      if (v === undefined || !Number.isFinite(v)) return "—";
      const cleanV = Math.abs(v) < 1e-9 ? 0 : v;
      const sgn = isVar && cleanV > 0.0049 ? "+" : "";
      if (u === "PCT") return isVar ? `${sgn}${cleanV.toFixed(2)} pp` : `${cleanV.toFixed(2)}%`;
      if (u === "MULTIPLE") return `${sgn}${cleanV.toFixed(2)}×`;
      if (u === "PER_SHARE") return `${sgn}${formatCapAllocPerShare(cleanV, c)}`;
      if (u === "SHARES") return `${sgn}${formatCapAllocShares(cleanV)}`;
      return `${sgn}${formatCapAllocMoney(cleanV, c)}`;
    };
    for (const c of report.checks) {
      lines.push(
        `| ${escMd(c.id)} | ${escMd(c.category)} | ${escMd(c.title)} | ${escMd(fmt(c.expectedValue, c.unit, c.currency, false))} | ${escMd(fmt(c.actualValue, c.unit, c.currency, false))} | ${escMd(fmt(c.variance, c.unit, c.currency, true))} | **${c.status === "WARNING" ? "WATCH" : c.status}** | ${escMd(c.detail)} |`,
      );
    }
    lines.push("");
  }

  if (report.deploymentBuckets.length > 0) {
    lines.push("## Capital Deployment Mix");
    lines.push("| Deployment Bucket | Amount | % of Deployed |");
    lines.push("| --- | ---: | ---: |");
    for (const b of report.deploymentBuckets) {
      lines.push(`| ${escMd(b.label)} | ${escMd(formatCapAllocMoney(b.amount, ccy))} | ${b.sharePct.toFixed(1)}% |`);
    }
    lines.push("");
  }

  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic Capital Allocation, Buyback EPS Accretion & TSR verifier)._`);
  return lines.join("\n");
}
