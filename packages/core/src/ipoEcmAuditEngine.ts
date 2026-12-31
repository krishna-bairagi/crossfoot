/**
 * Crossfoot v13.3.0 — Enterprise Platform Super-Engine #11:
 * Institutional IPO & Equity Capital Markets (ECM) Valuation, Greenshoe (15% Overallotment),
 * SEC Reg S-K Item 506 Immediate Dilution, Use-of-Proceeds & Lock-Up Float Audit Engine!
 *
 * Deterministically audits S-1 / F-1 IPO Prospectuses, Pricing Committee Decks & Bookrunner ECM Models
 * (Excel .xlsx/.csv/.tsv & PDF filings):
 *  1. Filing Price Range Midpoint Proof (IPO-1): (Low + High) / 2 === Offer / Midpoint Price
 *  2. Primary, Secondary & Base Offering Gross Proceeds Proofs (IPO-2..IPO-4)
 *  3. Greenshoe (15% Overallotment) Cap & Full Offering Proof (IPO-5..IPO-6):
 *     - Enforces standard 15.0% FINRA/SEC Greenshoe cap (flags > 15.05% as FAIL)
 *     - Total Offering incl. Full Greenshoe === Base Gross Proceeds + Greenshoe Proceeds
 *  4. Underwriting Discount (Gross Spread) & Net Proceeds to Issuer (IPO-7..IPO-8):
 *     - Net Proceeds to Issuer === Primary Gross Proceeds − Underwriting Discount − Offering Expenses
 *     - Explicitly catches S-1 leakage of Secondary Selling Stockholder Proceeds into Issuer Net Proceeds!
 *  5. Use of Proceeds Footing (IPO-9): Sum of stated Uses === Net Proceeds to Issuer
 *  6. Post-IPO Diluted Share Count, Market Cap, Free Float & Lock-Up Overhang (IPO-10..IPO-12):
 *     - Post-IPO Basic Shares === Pre-IPO Shares + Primary New Shares (catches Secondary share double-count!)
 *     - Post-IPO Fully Diluted Shares === Post-IPO Basic Shares + TSM Options / RSUs / Warrants
 *     - Public Free Float % & Low Float (< 10%) / Insider Lock-Up Overhang (> 85%) Watches
 *  7. Post-IPO Pro Forma Balance Sheet (Cash/Debt), Enterprise Value & Valuation Multiples (IPO-13..IPO-15)
 *  8. SEC Reg S-K Item 506 Immediate Book Value Dilution Proof (IPO-16):
 *     - Pro Forma NTBV = Pre-IPO NTBV + Net Proceeds to Issuer
 *     - Pro Forma NTBV / Share & Immediate Dilution / Share to New Public Investors
 *  9. Full-Sheet Fail-Closed Formula Error Scan (IPO_EVAL_ERROR)!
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

export type IpoCheckKind =
  | "IPO_OFFERING_PROCEEDS"
  | "IPO_GREENSHOE_CAP"
  | "IPO_NET_PROCEEDS_USES"
  | "IPO_SHARES_FLOAT"
  | "IPO_VALUATION_EV"
  | "IPO_ITEM506_DILUTION"
  | "IPO_EVAL_ERROR";

export type IpoCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface IpoCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface IpoAuditCheck {
  id: string;
  kind: IpoCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PER_SHARE" | "SHARES" | "PCT" | "MULTIPLE";
  currency: string;
  status: IpoCheckStatus;
  severity: AuditSeverity;
  detail: string;
  refs: IpoCellRef[];
}

export interface IpoUseOfProceedsItem {
  label: string;
  amount: number;
  sharePct: number;
  ref?: IpoCellRef;
}

export interface IpoEcmMetrics {
  currency: string;
  priceRangeLow?: number;
  priceRangeHigh?: number;
  offerPrice?: number;
  primaryShares?: number;
  secondaryShares?: number;
  baseOfferingShares?: number;
  greenshoeShares?: number;
  greenshoeRatioPct?: number;
  primaryGrossProceeds?: number;
  secondaryGrossProceeds?: number;
  baseGrossProceeds?: number;
  greenshoeGrossProceeds?: number;
  totalGrossProceedsInclShoe?: number;
  grossSpreadPct?: number;
  underwritingDiscount?: number;
  offeringExpenses?: number;
  netProceedsToIssuer?: number;
  preIpoShares?: number;
  tsmDilutiveShares?: number;
  postIpoBasicShares?: number;
  postIpoDilutedShares?: number;
  postIpoMarketCap?: number;
  publicFreeFloatPct?: number;
  insiderLockupPct?: number;
  preIpoCash?: number;
  preIpoDebt?: number;
  debtRepayment?: number;
  proFormaCash?: number;
  proFormaDebt?: number;
  proFormaEv?: number;
  ltmRevenue?: number;
  ntmRevenue?: number;
  ltmEbitda?: number;
  ntmEbitda?: number;
  evToLtmRevX?: number;
  evToNtmRevX?: number;
  evToLtmEbitdaX?: number;
  evToNtmEbitdaX?: number;
  preIpoNtbv?: number;
  proFormaNtbv?: number;
  proFormaNtbvPerShare?: number;
  immediateDilutionPerShare?: number;
  immediateDilutionPct?: number;
  ipoScore: number;
  ipoGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface IpoEcmAuditReport {
  engine: "Crossfoot IPO & ECM Valuation, Greenshoe, Dilution & Use-of-Proceeds Engine";
  version: string;
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: IpoEcmMetrics;
  usesOfProceeds: IpoUseOfProceedsItem[];
  checks: IpoAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface IpoEcmAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface IpoEcmAuditOptions {
  currency?: string;
  materiality?: number;
  offerPrice?: number;
  grossSpreadPct?: number;
  maxGreenshoePct?: number;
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

export function formatIpoMoney(value: number, currency = "USD"): string {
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

export function formatIpoPerShare(value: number, currency = "USD"): string {
  if (!Number.isFinite(value)) return "—";
  const ccy = currency.toUpperCase();
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const neg = value < 0;
  const abs = Math.abs(value);
  const body = ZERO_DEC_CCY.has(ccy) ? Math.round(abs).toLocaleString("en-US") : abs.toFixed(2);
  return neg ? `-${sym}${body}` : `${sym}${body}`;
}

export function formatIpoShares(value: number): string {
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
  // RT123-15: Check prefixed dollar currencies (NZ$, MX$, NT$, C$, A$, HK$, S$, R$) BEFORE bare `$`!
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
  // RT123-02: Strip standalone `shares in millions/thousands/billions` clauses BEFORE detecting money scale
  // (while preserving combined `($ and shares in millions)` where a currency token precedes `and shares`)!
  const stripped = text
    .toLowerCase()
    .replace(/\b(?<!and\s+)shares?\s+in\s+(?:billions?|millions?|thousands?)\b/gi, " ");
  if (
    /\b(?:in|expressed in)\s+(?:us\$|c\$|a\$|nz\$|mx\$|nt\$|hk\$|s\$|r\$|€|£|\$|usd|eur|gbp|cad|aud|hkd|sgd|chf|jpy|inr|brl|krw)?\s*billions?\b|\(\s*(?:us\$|c\$|a\$|nz\$|mx\$|nt\$|hk\$|s\$|€|£|\$|usd|eur|gbp|cad|aud|chf|jpy)\s*(?:bn?|billions?)\s*\)/i.test(
      stripped,
    )
  ) {
    return 1e9;
  }
  if (
    /\b(?:in|expressed in)\s+(?:us\$|c\$|a\$|nz\$|mx\$|nt\$|hk\$|s\$|r\$|€|£|\$|usd|eur|gbp|cad|aud|hkd|sgd|chf|jpy|inr|brl|krw)?\s*millions?\b|\(\s*(?:us\$|c\$|a\$|nz\$|mx\$|nt\$|hk\$|s\$|€|£|\$|usd|eur|gbp|cad|aud|chf|jpy)\s*(?:mm?|millions?)\s*\)/i.test(
      stripped,
    )
  ) {
    return 1e6;
  }
  if (
    /\b(?:in|expressed in)\s+(?:us\$|c\$|a\$|nz\$|mx\$|nt\$|hk\$|s\$|r\$|€|£|\$|usd|eur|gbp|cad|aud|hkd|sgd|chf|jpy|inr|brl|krw)?\s*thousands?\b|\(\s*(?:us\$|c\$|a\$|nz\$|mx\$|nt\$|hk\$|s\$|€|£|\$|usd|eur|gbp|cad|aud|chf|jpy)\s*(?:k|thousands?)\s*\)|\(\s*(?:[$€£¥]?\s*)?000s?\s*\)/i.test(
      stripped,
    )
  ) {
    return 1e3;
  }
  return 1;
}

function detectBannerShareScale(text: string, moneyScale: number): { scale: number; explicit: boolean } {
  const t = text.toLowerCase();
  if (/\bshares?\s+(?:and\s+[^,)]+\s+)?in\s+billions?\b|\(\s*shares?\s+in\s+billions?\s*\)|\b(?:and\s+)?shares?\s+in\s+billions?\b/i.test(t)) {
    return { scale: 1e9, explicit: true };
  }
  if (/\bshares?\s+(?:and\s+[^,)]+\s+)?in\s+millions?\b|\(\s*shares?\s+in\s+millions?\s*\)|\b(?:and\s+)?shares?\s+in\s+millions?\b/i.test(t)) {
    return { scale: 1e6, explicit: true };
  }
  if (/\bshares?\s+(?:and\s+[^,)]+\s+)?in\s+thousands?\b|\(\s*shares?\s+in\s+thousands?\s*\)|\b(?:and\s+)?shares?\s+in\s+thousands?\b/i.test(t)) {
    return { scale: 1e3, explicit: true };
  }
  // RT123-03: Explicit "except share and per share data" means shares are raw unscaled units (1)!
  if (/\bexcept\s+shares?\b/i.test(t)) {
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

function parseIpoCell(
  cell: XlsxCellModel | undefined,
  kind: "MONEY" | "PER_SHARE" | "SHARES" | "PCT" | "MULTIPLE",
  moneyScale: number,
  shareScale: number,
  explicitShareScale: boolean,
  rowLabel = "",
  isSpreadPct = false,
): { value: number } | undefined {
  if (!cell) return undefined;
  const rawVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (rawVal === undefined || rawVal === null || typeof rawVal === "boolean") return undefined;

  // RT123-03: Support optional "in " inside row-level share unit tags like "(in thousands)", "(in millions)", "(in billions)"!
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
      // RT123-13: On Gross Spread %, plain 0.5 means 0.5% (not 50%!), while < 0.25 (e.g. 0.06) is fractional decimal 6%;
      // on Float/Dilution/Greenshoe, exact 1 means 100%!
      if (isSpreadPct) {
        if (Math.abs(rawVal) < 0.25 && rawVal !== 0) return { value: rawVal * 100 };
        return { value: rawVal };
      }
      if (Math.abs(rawVal) <= 1 && rawVal !== 0) return { value: rawVal * 100 };
      return { value: rawVal };
    }
    if (kind === "PER_SHARE" || kind === "MULTIPLE") return { value: rawVal };
    if (kind === "SHARES") {
      // RT123-03: If banner didn't mention shares & row has no unit tag, raw numbers >= 100,000 (e.g. 15,000,000) are raw share counts!
      const effShareScale = !hasExplicitRowShare && !explicitShareScale && Math.abs(rawVal) >= 100_000 ? 1 : rowShareScale;
      return { value: rawVal * effShareScale };
    }
    return { value: rawVal * moneyScale };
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
    const hadMultiple = /[x×]$/i.test(inner);
    if (hadMultiple) inner = inner.slice(0, -1).trim();
    inner = inner.replace(/\s*(?:shs?|shares?)$/i, "").trim();
    inner = inner.replace(/^(?:US\$|C\$|A\$|NZ\$|HK\$|S\$|R\$|MX\$|NT\$|CHF|EUR|GBP|USD|JPY|CAD|AUD|SEK|NOK|DKK|INR|KRW|PLN|AED|SAR|[$€£¥₹₩])\s*/i, "");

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

    const pfn = parseFinancialNumber(inner, { locale: "AUTO", bannerScale: 1n });
    if (!pfn) return undefined;
    const parsed = Number(pfn.valueMicro) / 1_000_000;
    if (!Number.isFinite(parsed)) return undefined;
    const signed = neg ? -Math.abs(parsed) : Math.abs(parsed);

    if (kind === "PCT") {
      if (hadPercent) return { value: signed };
      if (isSpreadPct) {
        if (Math.abs(signed) < 0.25 && signed !== 0) return { value: signed * 100 };
        return { value: signed };
      }
      if (Math.abs(signed) <= 1 && signed !== 0) return { value: signed * 100 };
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

interface ParsedIpoSheet {
  sheetName: string;
  currency: string;
  moneyScale: number;
  shareScale: number;
  score: number;
  explicitIpoSignals: number;
  errorRefs: Array<{ ref: IpoCellRef; code: string }>;
  // Offering & Pricing
  priceRangeLow?: { val: number; ref: IpoCellRef };
  priceRangeHigh?: { val: number; ref: IpoCellRef };
  offerPrice?: { val: number; ref: IpoCellRef };
  primaryShares?: { val: number; ref: IpoCellRef };
  secondaryShares?: { val: number; ref: IpoCellRef };
  baseOfferingShares?: { val: number; ref: IpoCellRef };
  greenshoeShares?: { val: number; ref: IpoCellRef };
  greenshoePctReported?: { val: number; ref: IpoCellRef };
  primaryGrossProceeds?: { val: number; ref: IpoCellRef };
  secondaryGrossProceeds?: { val: number; ref: IpoCellRef };
  baseGrossProceeds?: { val: number; ref: IpoCellRef };
  greenshoeGrossProceeds?: { val: number; ref: IpoCellRef };
  totalGrossProceedsInclShoe?: { val: number; ref: IpoCellRef };
  grossSpreadPct?: { val: number; ref: IpoCellRef };
  underwritingDiscount?: { val: number; ref: IpoCellRef };
  offeringExpenses?: { val: number; ref: IpoCellRef };
  netProceedsToIssuer?: { val: number; ref: IpoCellRef };
  // Use of Proceeds
  usesOfProceeds: Array<{ label: string; val: number; ref: IpoCellRef }>;
  statedTotalUses?: { val: number; ref: IpoCellRef };
  debtRepayment?: { val: number; ref: IpoCellRef };
  // Shares & Float
  preIpoShares?: { val: number; ref: IpoCellRef };
  tsmDilutiveShares?: { val: number; ref: IpoCellRef };
  postIpoBasicShares?: { val: number; ref: IpoCellRef };
  postIpoDilutedShares?: { val: number; ref: IpoCellRef };
  postIpoMarketCap?: { val: number; ref: IpoCellRef };
  publicFreeFloatPct?: { val: number; ref: IpoCellRef };
  insiderLockupPct?: { val: number; ref: IpoCellRef };
  // Pro Forma Balance Sheet & Multiples
  preIpoCash?: { val: number; ref: IpoCellRef };
  preIpoDebt?: { val: number; ref: IpoCellRef };
  proFormaCash?: { val: number; ref: IpoCellRef };
  proFormaDebt?: { val: number; ref: IpoCellRef };
  proFormaEv?: { val: number; ref: IpoCellRef };
  ltmRevenue?: { val: number; ref: IpoCellRef };
  ntmRevenue?: { val: number; ref: IpoCellRef };
  ltmEbitda?: { val: number; ref: IpoCellRef };
  ntmEbitda?: { val: number; ref: IpoCellRef };
  evToLtmRevX?: { val: number; ref: IpoCellRef };
  evToNtmRevX?: { val: number; ref: IpoCellRef };
  evToLtmEbitdaX?: { val: number; ref: IpoCellRef };
  evToNtmEbitdaX?: { val: number; ref: IpoCellRef };
  // Reg S-K Item 506 Dilution
  preIpoNtbv?: { val: number; ref: IpoCellRef };
  proFormaNtbv?: { val: number; ref: IpoCellRef };
  proFormaNtbvPerShare?: { val: number; ref: IpoCellRef };
  immediateDilutionPerShare?: { val: number; ref: IpoCellRef };
  immediateDilutionPct?: { val: number; ref: IpoCellRef };
}

function extractSheetIpo(
  sheet: XlsxSheetModel,
  forcedCurrency?: string,
  opts?: { disableBannerScale?: boolean },
): ParsedIpoSheet {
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
    rows.push({ rowNum: r, label, labelLower: label.toLowerCase(), sheet: sheet.name, cellsByCol: rm });
  }

  // Detect header row with explicit priority rank (RT123-10: Midpoint > Offer/IPO > Base/Pro Forma > Actual; ignore Notes/Comments!)
  let headerRow: number | undefined;
  let preferredCol: number | undefined;
  let bestColRank = 0;
  for (const row of rows.slice(0, 8)) {
    let score = 0;
    let rowBestCol: number | undefined;
    let rowBestRank = 0;
    for (const [col, cell] of [...row.cellsByCol.entries()].sort((a, b) => a[0] - b[0])) {
      if (col === 1) continue;
      const v = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof v === "string") {
        const txt = cleanText(v);
        if (!txt || /\b(?:notes?|comments?|refs?|sources?|desc|description|variance|diff)\b/i.test(txt)) continue;
        let rank = 0;
        if (/\b(?:midpoint|mid)\b/i.test(txt)) rank = 4;
        else if (/\b(?:ipo|offer(?:ing)?|pricing)\b/i.test(txt)) rank = 3;
        else if (/\b(?:base|pro\s*forma)\b/i.test(txt)) rank = 2;
        else if (/\b(?:actual|amount|value)\b/i.test(txt)) rank = 1;
        if (rank > 0) {
          score += 2;
          if (rank > rowBestRank) {
            rowBestRank = rank;
            rowBestCol = col;
          }
        }
      }
    }
    if (score >= 2 && rowBestRank > bestColRank) {
      headerRow = row.rowNum;
      preferredCol = rowBestCol;
      bestColRank = rowBestRank;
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

  const out: ParsedIpoSheet = {
    sheetName: sheet.name,
    currency,
    moneyScale,
    shareScale,
    score: 0,
    explicitIpoSignals: 0,
    errorRefs: [],
    usesOfProceeds: [],
  };

  // Full-sheet fail-closed error scan across ALL rows
  for (const row of rows) {
    for (const [col, cell] of row.cellsByCol.entries()) {
      const code = isErrorCode(cell.evaluatedValue) || isErrorCode(cell.cachedValue);
      if (code) {
        out.errorRefs.push({
          ref: { sheet: sheet.name, address: `${colToLetters(col)}${row.rowNum}`, label: row.label },
          code,
        });
      }
    }
  }

  const pick = (
    row: ExtractedRow,
    kind: "MONEY" | "PER_SHARE" | "SHARES" | "PCT" | "MULTIPLE",
    isSpreadPct = false,
  ): { val: number; ref: IpoCellRef } | undefined => {
    const tryCol = (c: number) => {
      const parsed = parseIpoCell(row.cellsByCol.get(c), kind, moneyScale, shareScale, explicitShareScale, row.label, isSpreadPct);
      if (!parsed) return undefined;
      return {
        val: parsed.value,
        ref: { sheet: sheet.name, address: `${colToLetters(c)}${row.rowNum}`, label: row.label },
      };
    };
    if (preferredCol !== undefined) {
      const r = tryCol(preferredCol);
      if (r) return r;
    }
    for (let c = 2; c <= maxCol; c++) {
      const r = tryCol(c);
      if (r) return r;
    }
    return undefined;
  };

  let domainSignals = 0;
  let explicitIpoSignals = 0;
  if (/\b(?:ipo|initial\s+public\s+offering|s-1|f-1|ecm|greenshoe|overallotment|underwriting|prospectus|item\s*506)\b/i.test(bannerText)) {
    domainSignals += 3;
    explicitIpoSignals += 2;
  }

  let inUsesSection = false;

  for (const row of rows) {
    if (headerRow !== undefined && row.rowNum <= headerRow) continue;
    const lbl = row.label;
    const low = row.labelLower;
    if (!lbl) continue;

    // Check section header transitions (RT123-08: reset inUsesSection on ANY value-less section header row!)
    const anyVal = pick(row, "MONEY");
    if (!anyVal) {
      if (/\buse\s+of\s+proceeds\b/i.test(low)) {
        inUsesSection = true;
        domainSignals += 2;
        explicitIpoSignals += 2;
        continue;
      }
      if (/\b(?:post[\s-]*ipo|item\s*506|offering\s*summary)\b/i.test(low)) explicitIpoSignals += 1;
      inUsesSection = false;
      continue;
    }

    // 1. Price Range Low / High & Offer Price
    if (/\b(?:filing\s*)?(?:price\s*range|ipo\s*price)\s*(?:low|bottom|min)\b|\blow\s*(?:of\s*)?(?:filing\s*|price\s*)?range\b/i.test(low)) {
      const v = pick(row, "PER_SHARE");
      if (v && !out.priceRangeLow) {
        out.priceRangeLow = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:filing\s*)?(?:price\s*range|ipo\s*price)\s*(?:high|top|max)\b|\bhigh\s*(?:of\s*)?(?:filing\s*|price\s*)?range\b/i.test(low)) {
      const v = pick(row, "PER_SHARE");
      if (v && !out.priceRangeHigh) {
        out.priceRangeHigh = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:ipo\s*(?:offer\s*)?price|offer(?:ing)?\s*price(?:\s*per\s*share)?|midpoint\s*(?:offer\s*)?price|price\s*to\s*public)\b/i.test(low) && !/\b(?:range|low|high)\b/i.test(low)) {
      const v = pick(row, "PER_SHARE");
      if (v && !out.offerPrice) {
        out.offerPrice = v;
        domainSignals += 3;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    }
    // 2. Offering Shares (Primary, Secondary, Base, Greenshoe)
    else if (/\b(?:primary\s*(?:offering\s*)?shares?|new\s*shares?\s*issued\s*in\s*ipo)\b/i.test(low) && !/\b(?:proceeds|gross|net|%|pct)\b/i.test(low)) {
      const v = pick(row, "SHARES");
      if (v && !out.primaryShares) {
        out.primaryShares = v;
        domainSignals += 3;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:secondary\s*(?:offering\s*)?shares?|selling\s*(?:stockholder|shareholder)s?\s*shares?)\b/i.test(low) && !/\b(?:proceeds|gross|net|%|pct)\b/i.test(low)) {
      const v = pick(row, "SHARES");
      if (v && !out.secondaryShares) {
        out.secondaryShares = v;
        domainSignals += 3;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:total\s*base\s*offering\s*shares?|base\s*offering\s*shares?|total\s*shares?\s*offered(?:\s*\(?ex[\s-]*shoe\)?)?)\b/i.test(low)) {
      const v = pick(row, "SHARES");
      if (v && !out.baseOfferingShares) {
        out.baseOfferingShares = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:greenshoe|green\s*shoe|over[\s-]*allotment(?:\s*option)?)\s*(?:%|pct\b|ratio\b|as\s*a?\s*%)/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.greenshoePctReported) {
        out.greenshoePctReported = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:greenshoe|green\s*shoe|over[\s-]*allotment(?:\s*option)?)\s*shares?\b/i.test(low)) {
      const v = pick(row, "SHARES");
      if (v && !out.greenshoeShares) {
        out.greenshoeShares = v;
        domainSignals += 3;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    }
    // 3. Gross Proceeds, Underwriting Spread, Expenses & Net Proceeds
    else if (/\b(?:primary\s*(?:gross\s*)?proceeds|gross\s*proceeds\s*to\s*(?:company|issuer))\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.primaryGrossProceeds) {
        out.primaryGrossProceeds = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:secondary\s*(?:gross\s*)?proceeds|proceeds\s*to\s*selling\s*(?:stockholder|shareholder)s?)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.secondaryGrossProceeds) {
        out.secondaryGrossProceeds = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:total\s*offering\s*(?:gross\s*)?proceeds\s*(?:incl\.?|with|including)\s*(?:full\s*)?(?:greenshoe|shoe|over[\s-]*allotment)|gross\s*proceeds\s*(?:incl\.?|including)\s*(?:full\s*)?(?:greenshoe|shoe))\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.totalGrossProceedsInclShoe) {
        out.totalGrossProceedsInclShoe = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:greenshoe|green\s*shoe|over[\s-]*allotment(?:\s*option)?)\s*(?:gross\s*)?proceeds\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.greenshoeGrossProceeds) {
        out.greenshoeGrossProceeds = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:total\s*base\s*(?:offering\s*)?(?:gross\s*)?proceeds|base\s*offering\s*(?:size|gross\s*proceeds)|total\s*gross\s*offering\s*proceeds)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.baseGrossProceeds) {
        out.baseGrossProceeds = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:gross\s*spread|underwriting\s*(?:discount|spread|commission|fee))\s*(?:%|pct|rate)?\b/i.test(low) && (/%|pct|rate|spread/i.test(low) || !/\(\$|amount|dollar/i.test(low)) && !out.grossSpreadPct && (/\bspread\b|%|pct|rate/i.test(low))) {
      const v = pick(row, "PCT", true);
      if (v) {
        out.grossSpreadPct = v;
        domainSignals += 2;
        explicitIpoSignals += 2;
      }
      inUsesSection = false;
    } else if (/\b(?:underwriting\s*(?:discount|discounts?\s*(?:&|and)\s*commissions?|fees?)|gross\s*spread\s*\(\$\))\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.underwritingDiscount) {
        out.underwritingDiscount = { val: Math.abs(v.val), ref: v.ref };
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:(?:estimated\s*)?(?:ipo\s*|other\s*)?offering\s*(?:expenses?|fees|costs))\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.offeringExpenses) {
        out.offeringExpenses = { val: Math.abs(v.val), ref: v.ref };
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:net\s*(?:ipo\s*)?proceeds(?:\s*to\s*(?:the\s*)?(?:company|issuer))?)\b/i.test(low) && !/\buse\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.netProceedsToIssuer) {
        out.netProceedsToIssuer = v;
        domainSignals += 3;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    }
    // 4. Total Uses of Proceeds (RT123-08: also close inUsesSection on "Total Uses" or "Total" while inside Uses!)
    else if (/\b(?:total\s*use(?:s)?\s*of\s*proceeds)\b/i.test(low) || (inUsesSection && /^(?:total|total\s+uses?)\b/i.test(low))) {
      const v = pick(row, "MONEY");
      if (v && !out.statedTotalUses) {
        out.statedTotalUses = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    }
    // 5. Share Count, Market Cap, Free Float & Lock-Up
    else if (/\b(?:pre[\s-]*ipo\s*(?:basic\s*)?shares?(?:\s*outstanding)?|existing\s*shares?\s*outstanding)\b/i.test(low)) {
      const v = pick(row, "SHARES");
      if (v && !out.preIpoShares) {
        out.preIpoShares = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:tsm\s*(?:dilutive\s*)?(?:options?|shares?)|dilutive\s*(?:options?|rsus?|warrants?|shares?)|options?\s*\/\s*rsus?\s*(?:\(?tsm\)?)?)\b/i.test(low)) {
      const v = pick(row, "SHARES");
      if (v && !out.tsmDilutiveShares) {
        out.tsmDilutiveShares = v;
      }
      inUsesSection = false;
    } else if (/\b(?:post[\s-]*ipo\s*(?:fully\s*)?diluted\s*shares?(?:\s*outstanding)?)\b/i.test(low)) {
      const v = pick(row, "SHARES");
      if (v && !out.postIpoDilutedShares) {
        out.postIpoDilutedShares = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:post[\s-]*ipo\s*(?:basic\s*)?shares?(?:\s*outstanding)?)\b/i.test(low)) {
      const v = pick(row, "SHARES");
      if (v && !out.postIpoBasicShares) {
        out.postIpoBasicShares = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:post[\s-]*ipo\s*(?:equity\s*value|market\s*cap(?:italization)?)|implied\s*ipo\s*market\s*cap(?:italization)?|ipo\s*market\s*cap)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.postIpoMarketCap) {
        out.postIpoMarketCap = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:public\s*(?:free\s*)?float|free\s*float)\b/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.publicFreeFloatPct) {
        out.publicFreeFloatPct = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:insider|sponsor|founder|existing\s*holders?)\s*(?:lock[\s-]*up|ownership|retained)\b|\block[\s-]*up\s*(?:ownership|shares?)(?:\s*%)?/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.insiderLockupPct) {
        out.insiderLockupPct = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    }
    // 6. Pro Forma Balance Sheet & Enterprise Value / Multiples
    else if (/\b(?:pre[\s-]*ipo\s*cash(?:\s*(?:&|and)\s*cash\s*equivalents?)?)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.preIpoCash) out.preIpoCash = v;
      inUsesSection = false;
    } else if (/\b(?:pre[\s-]*ipo\s*(?:total\s*)?debt)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.preIpoDebt) out.preIpoDebt = { val: Math.abs(v.val), ref: v.ref };
      inUsesSection = false;
    } else if (/\b(?:post[\s-]*ipo|pro\s*forma)\s*cash(?:\s*(?:&|and)\s*cash\s*equivalents?)?\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.proFormaCash) out.proFormaCash = v;
      inUsesSection = false;
    } else if (/\b(?:post[\s-]*ipo|pro\s*forma)\s*(?:total\s*)?debt\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.proFormaDebt) out.proFormaDebt = { val: Math.abs(v.val), ref: v.ref };
      inUsesSection = false;
    } else if (/\b(?:post[\s-]*ipo|pro\s*forma|implied\s*ipo)\s*(?:enterprise\s*value|\bev\b)\b/i.test(low) && !/\//.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.proFormaEv) {
        out.proFormaEv = v;
        domainSignals += 2;
      }
      inUsesSection = false;
    } else if (/\b(?:ev\s*\/\s*ltm\s*rev|enterprise\s*value\s*\/\s*ltm\s*rev)/i.test(low)) {
      const v = pick(row, "MULTIPLE");
      if (v && !out.evToLtmRevX) out.evToLtmRevX = v;
      inUsesSection = false;
    } else if (/\b(?:ev\s*\/\s*(?:ntm|fwd|forward)\s*rev|enterprise\s*value\s*\/\s*(?:ntm|fwd)\s*rev)/i.test(low)) {
      const v = pick(row, "MULTIPLE");
      if (v && !out.evToNtmRevX) out.evToNtmRevX = v;
      inUsesSection = false;
    } else if (/\b(?:ev\s*\/\s*ltm\s*(?:adj\.?\s*)?ebitda)/i.test(low)) {
      const v = pick(row, "MULTIPLE");
      if (v && !out.evToLtmEbitdaX) out.evToLtmEbitdaX = v;
      inUsesSection = false;
    } else if (/\b(?:ev\s*\/\s*(?:ntm|fwd|forward)\s*(?:adj\.?\s*)?ebitda)/i.test(low)) {
      const v = pick(row, "MULTIPLE");
      if (v && !out.evToNtmEbitdaX) out.evToNtmEbitdaX = v;
      inUsesSection = false;
    } else if (/\b(?:ltm\s*revenue|ltm\s*net\s*sales)\b/i.test(low) && !/\//.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.ltmRevenue) out.ltmRevenue = v;
      inUsesSection = false;
    } else if (/\b(?:(?:ntm|fwd|forward)\s*revenue)\b/i.test(low) && !/\//.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.ntmRevenue) out.ntmRevenue = v;
      inUsesSection = false;
    } else if (/\b(?:ltm\s*(?:adj\.?\s*)?ebitda)\b/i.test(low) && !/\//.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.ltmEbitda) out.ltmEbitda = v;
      inUsesSection = false;
    } else if (/\b(?:(?:ntm|fwd|forward)\s*(?:adj\.?\s*)?ebitda)\b/i.test(low) && !/\//.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.ntmEbitda) out.ntmEbitda = v;
      inUsesSection = false;
    }
    // 7. Reg S-K Item 506 Immediate Book Value Dilution
    else if (/\b(?:pre[\s-]*ipo|historical)\s*(?:net\s*tangible\s*book\s*value|ntbv)\b/i.test(low) && !/\bper\s*share\b|\/sh/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.preIpoNtbv) {
        out.preIpoNtbv = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:pro\s*forma|post[\s-]*ipo|as\s*adjusted)\s*(?:net\s*tangible\s*book\s*value|ntbv)\s*(?:per\s*share|\/\s*sh(?:are)?)\b/i.test(low)) {
      const v = pick(row, "PER_SHARE");
      if (v && !out.proFormaNtbvPerShare) {
        out.proFormaNtbvPerShare = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:pro\s*forma|post[\s-]*ipo|as\s*adjusted)\s*(?:net\s*tangible\s*book\s*value|ntbv)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.proFormaNtbv) {
        out.proFormaNtbv = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:immediate\s*)?dilution\s*(?:%|pct\b|as\s*a?\s*%)/i.test(low)) {
      const v = pick(row, "PCT");
      if (v && !out.immediateDilutionPct) {
        out.immediateDilutionPct = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    } else if (/\b(?:immediate\s*)?dilution\s*(?:per\s*share|\/\s*sh(?:are)?|to\s*new\s*(?:public\s*)?investors?)\b/i.test(low)) {
      const v = pick(row, "PER_SHARE");
      if (v && !out.immediateDilutionPerShare) {
        out.immediateDilutionPerShare = v;
        domainSignals += 2;
        explicitIpoSignals += 1;
      }
      inUsesSection = false;
    }
    // 8. Use of Proceeds Line Items (RT123-08: skip Note:/Footnote rows inside Uses!)
    else if (inUsesSection) {
      if (/^(?:notes?|footnote|source|memo)\b[:.\s]?/i.test(low)) continue;
      const v = pick(row, "MONEY");
      if (v) {
        out.usesOfProceeds.push({ label: lbl, val: v.val, ref: v.ref });
        if (/\b(?:debt\s*repayment|repay(?:ment)?\s*of\s*debt|paydown|debt\s*paydown|deleveraging)\b/i.test(low) && !out.debtRepayment) {
          out.debtRepayment = { val: Math.abs(v.val), ref: v.ref };
        }
      }
    } else if (/\b(?:debt\s*repayment|repay(?:ment)?\s*of\s*debt|ipo\s*debt\s*paydown)\b/i.test(low)) {
      const v = pick(row, "MONEY");
      if (v && !out.debtRepayment) out.debtRepayment = { val: Math.abs(v.val), ref: v.ref };
    }
  }

  out.score = domainSignals;
  out.explicitIpoSignals = explicitIpoSignals;
  return out;
}

function extractPdfIpo(pdfDoc: PdfExtractionResult, forcedCurrency?: string): ParsedIpoSheet | undefined {
  let best: ParsedIpoSheet | undefined;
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
    const parsed = extractSheetIpo(synthSheet, currency, { disableBannerScale: true });
    if (!best || parsed.score > best.score) best = parsed;
  }
  return best;
}

export function runIpoEcmAudit(
  input: IpoEcmAuditInput,
  options?: IpoEcmAuditOptions,
): IpoEcmAuditReport {
  const evaluatedAtIso = new Date().toISOString();
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "workbook";
  const maxGreenshoePct =
    options?.maxGreenshoePct !== undefined && Number.isFinite(options.maxGreenshoePct) && options.maxGreenshoePct >= 0
      ? options.maxGreenshoePct
      : 15.0;

  let best: ParsedIpoSheet | undefined;
  if (input.xlsxModel) {
    for (const s of input.xlsxModel.sheets) {
      const cand = extractSheetIpo(s, options?.currency);
      if (!best || cand.score > best.score) best = cand;
    }
  }
  // RT123-12 + RT123-14: Fall back to input.pdfDoc when xlsxModel has no IPO data; require explicitIpoSignals >= 2 to prevent M&A Tender Offer false positives!
  if ((!best || best.explicitIpoSignals < 2 || best.score < 3) && input.pdfDoc) {
    const pdfCand = extractPdfIpo(input.pdfDoc, options?.currency);
    if (pdfCand && pdfCand.explicitIpoSignals >= 2 && pdfCand.score >= 3) {
      best = pdfCand;
    }
  }

  const baseMetrics: IpoEcmMetrics = {
    currency: (options?.currency || best?.currency || "USD").toUpperCase(),
    ipoScore: 0,
    ipoGrade: "N/A",
  };

  if (!best || best.explicitIpoSignals < 2 || best.score < 3) {
    return {
      engine: "Crossfoot IPO & ECM Valuation, Greenshoe, Dilution & Use-of-Proceeds Engine",
      version: CROSSFOOT_VERSION,
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      metrics: baseMetrics,
      usesOfProceeds: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No Institutional IPO / S-1 Offering, Greenshoe, Use-of-Proceeds, or Reg S-K Item 506 Dilution table detected."],
    };
  }

  const ccy = baseMetrics.currency;
  const checks: IpoAuditCheck[] = [];
  const warnings: string[] = [];
  let seq = 1;
  const nextId = () => `IPO-${seq++}`;

  // RT123-06: Per-check local tolerance capped at $2M / 100K shares so giant $100B IPOs NEVER mask $200M Net Proceeds errors!
  const localMoneyTol = (refVal: number) =>
    options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? Math.max(options.materiality, 1e-6)
      : Math.max(Math.min(Math.abs(refVal) * 0.0025, 2_000_000), 1);
  const localShareTol = (refVal: number) => Math.max(Math.min(Math.abs(refVal) * 0.002, 100_000), 1);
  const perShareTol = 0.025; // 2.5 cents per share rounding tolerance
  const pctTol = 0.25; // 25 bps rounding tolerance
  const multTol = 0.15; // 0.15x multiple rounding tolerance

  // 0. Fail-Closed Formula Error Scan
  if (best.errorRefs.length > 0) {
    const uniq = best.errorRefs.slice(0, 12);
    checks.push({
      id: nextId(),
      kind: "IPO_EVAL_ERROR",
      sheetName: best.sheetName,
      category: "Formula Integrity",
      title: `Spreadsheet Formula Errors Detected on IPO / ECM Schedule (${best.errorRefs.length})`,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Fail-closed gate: ${uniq.map((e) => `${e.ref.sheet}!${e.ref.address} (${e.code})`).join(", ")}.`,
      refs: uniq.map((e) => e.ref),
    });
  }

  // 1. Offer Price Positivity & Price Range Midpoint Proofs (RT123-14!)
  const offerPrice = options?.offerPrice !== undefined ? options.offerPrice : best.offerPrice?.val;
  baseMetrics.priceRangeLow = best.priceRangeLow?.val;
  baseMetrics.priceRangeHigh = best.priceRangeHigh?.val;
  baseMetrics.offerPrice = offerPrice;

  if (offerPrice !== undefined && offerPrice <= 0) {
    checks.push({
      id: nextId(),
      kind: "IPO_OFFERING_PROCEEDS",
      sheetName: best.sheetName,
      category: "Offering Pricing",
      title: "Invalid Non-Positive IPO Offer Price",
      expectedValue: 0.01,
      actualValue: offerPrice,
      variance: offerPrice,
      unit: "PER_SHARE",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `IPO Offer Price (${formatIpoPerShare(offerPrice, ccy)}) must be strictly positive.`,
      refs: best.offerPrice ? [best.offerPrice.ref] : [],
    });
  }

  if (best.priceRangeLow && best.priceRangeHigh) {
    if (best.priceRangeLow.val > best.priceRangeHigh.val) {
      checks.push({
        id: nextId(),
        kind: "IPO_OFFERING_PROCEEDS",
        sheetName: best.sheetName,
        category: "Offering Pricing",
        title: "Inverted Filing Price Range (Low > High)",
        expectedValue: best.priceRangeHigh.val,
        actualValue: best.priceRangeLow.val,
        variance: best.priceRangeLow.val - best.priceRangeHigh.val,
        unit: "PER_SHARE",
        currency: ccy,
        status: "FAIL",
        severity: "RED",
        detail: `Filing Price Range Low (${formatIpoPerShare(best.priceRangeLow.val, ccy)}) exceeds High (${formatIpoPerShare(best.priceRangeHigh.val, ccy)}).`,
        refs: [best.priceRangeLow.ref, best.priceRangeHigh.ref],
      });
    } else if (offerPrice !== undefined && offerPrice > 0) {
      const mid = (best.priceRangeLow.val + best.priceRangeHigh.val) / 2;
      const diff = offerPrice - mid;
      const ok = Math.abs(diff) <= perShareTol;
      checks.push({
        id: nextId(),
        kind: "IPO_OFFERING_PROCEEDS",
        sheetName: best.sheetName,
        category: "Offering Pricing",
        title: "Filing Price Range Midpoint Proof ((Low + High) ÷ 2 === Offer Price)",
        expectedValue: mid,
        actualValue: offerPrice,
        variance: diff,
        unit: "PER_SHARE",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `(${formatIpoPerShare(best.priceRangeLow.val, ccy)} + ${formatIpoPerShare(best.priceRangeHigh.val, ccy)}) ÷ 2 = ${formatIpoPerShare(mid, ccy)} vs Offer Price ${formatIpoPerShare(offerPrice, ccy)}.`,
        refs: [best.priceRangeLow.ref, best.priceRangeHigh.ref, ...(best.offerPrice ? [best.offerPrice.ref] : [])],
      });
    }
  }

  // 2. Primary, Secondary & Base Offering Shares + Gross Proceeds
  const primSh = best.primaryShares?.val;
  const secSh = best.secondaryShares?.val ?? 0;
  const computedBaseSh = primSh !== undefined ? primSh + secSh : best.secondaryShares ? secSh : undefined;
  const effectiveBaseSh = best.baseOfferingShares?.val ?? computedBaseSh;
  baseMetrics.primaryShares = primSh;
  baseMetrics.secondaryShares = best.secondaryShares?.val;
  baseMetrics.baseOfferingShares = effectiveBaseSh;

  if (computedBaseSh !== undefined && best.baseOfferingShares) {
    const diff = best.baseOfferingShares.val - computedBaseSh;
    const ok = Math.abs(diff) <= localShareTol(computedBaseSh);
    checks.push({
      id: nextId(),
      kind: "IPO_OFFERING_PROCEEDS",
      sheetName: best.sheetName,
      category: "Offering Size",
      title: "Base Offering Shares Footing (Primary + Secondary === Total Base Shares)",
      expectedValue: computedBaseSh,
      actualValue: best.baseOfferingShares.val,
      variance: diff,
      unit: "SHARES",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Primary (${formatIpoShares(primSh ?? 0)}) + Secondary (${formatIpoShares(secSh)}) = ${formatIpoShares(computedBaseSh)} vs Stated Base Shares ${formatIpoShares(best.baseOfferingShares.val)}.`,
      refs: [...(best.primaryShares ? [best.primaryShares.ref] : []), ...(best.secondaryShares ? [best.secondaryShares.ref] : []), best.baseOfferingShares.ref],
    });
  }

  const computedPrimGross = primSh !== undefined && offerPrice !== undefined ? primSh * offerPrice : undefined;
  const effectivePrimGross = best.primaryGrossProceeds?.val ?? computedPrimGross;
  baseMetrics.primaryGrossProceeds = effectivePrimGross;

  if (computedPrimGross !== undefined && best.primaryGrossProceeds) {
    const diff = best.primaryGrossProceeds.val - computedPrimGross;
    const ok = Math.abs(diff) <= localMoneyTol(computedPrimGross);
    checks.push({
      id: nextId(),
      kind: "IPO_OFFERING_PROCEEDS",
      sheetName: best.sheetName,
      category: "Offering Size",
      title: "Primary Gross Proceeds Proof (Primary Shares × Offer Price)",
      expectedValue: computedPrimGross,
      actualValue: best.primaryGrossProceeds.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `${formatIpoShares(primSh!)} × ${formatIpoPerShare(offerPrice!, ccy)} = ${formatIpoMoney(computedPrimGross, ccy)} vs Stated Primary Gross Proceeds ${formatIpoMoney(best.primaryGrossProceeds.val, ccy)}.`,
      refs: [best.primaryShares!.ref, ...(best.offerPrice ? [best.offerPrice.ref] : []), best.primaryGrossProceeds.ref],
    });
  }

  const computedSecGross = best.secondaryShares && offerPrice !== undefined ? best.secondaryShares.val * offerPrice : undefined;
  const effectiveSecGross = best.secondaryGrossProceeds?.val ?? computedSecGross ?? 0;
  baseMetrics.secondaryGrossProceeds = best.secondaryGrossProceeds?.val ?? computedSecGross;

  if (computedSecGross !== undefined && best.secondaryGrossProceeds) {
    const diff = best.secondaryGrossProceeds.val - computedSecGross;
    const ok = Math.abs(diff) <= localMoneyTol(computedSecGross);
    checks.push({
      id: nextId(),
      kind: "IPO_OFFERING_PROCEEDS",
      sheetName: best.sheetName,
      category: "Offering Size",
      title: "Secondary Gross Proceeds Proof (Secondary Shares × Offer Price)",
      expectedValue: computedSecGross,
      actualValue: best.secondaryGrossProceeds.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `${formatIpoShares(best.secondaryShares!.val)} × ${formatIpoPerShare(offerPrice!, ccy)} = ${formatIpoMoney(computedSecGross, ccy)} vs Stated Secondary Proceeds ${formatIpoMoney(best.secondaryGrossProceeds.val, ccy)}.`,
      refs: [best.secondaryShares!.ref, ...(best.offerPrice ? [best.offerPrice.ref] : []), best.secondaryGrossProceeds.ref],
    });
  }

  const computedBaseGross = effectiveBaseSh !== undefined && offerPrice !== undefined ? effectiveBaseSh * offerPrice : undefined;
  const effectiveBaseGross = best.baseGrossProceeds?.val ?? computedBaseGross;
  baseMetrics.baseGrossProceeds = effectiveBaseGross;

  if (computedBaseGross !== undefined && best.baseGrossProceeds) {
    const diff = best.baseGrossProceeds.val - computedBaseGross;
    const ok = Math.abs(diff) <= localMoneyTol(computedBaseGross);
    checks.push({
      id: nextId(),
      kind: "IPO_OFFERING_PROCEEDS",
      sheetName: best.sheetName,
      category: "Offering Size",
      title: "Total Base Offering Gross Proceeds Proof (Base Shares × Offer Price)",
      expectedValue: computedBaseGross,
      actualValue: best.baseGrossProceeds.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `${formatIpoShares(effectiveBaseSh!)} × ${formatIpoPerShare(offerPrice!, ccy)} = ${formatIpoMoney(computedBaseGross, ccy)} vs Stated Base Gross Proceeds ${formatIpoMoney(best.baseGrossProceeds.val, ccy)}.`,
      refs: [
        ...(best.baseOfferingShares ? [best.baseOfferingShares.ref] : best.primaryShares ? [best.primaryShares.ref] : []),
        ...(best.offerPrice ? [best.offerPrice.ref] : []),
        best.baseGrossProceeds.ref,
      ],
    });
  }

  // 3. Greenshoe (15% Overallotment Option) Cap, Ratio Reconciliation & Full Offering Proof
  const shoeSh = best.greenshoeShares?.val;
  baseMetrics.greenshoeShares = shoeSh;
  if (shoeSh !== undefined && effectiveBaseSh && effectiveBaseSh > 0) {
    const shoeRatioPct = (shoeSh / effectiveBaseSh) * 100;
    baseMetrics.greenshoeRatioPct = shoeRatioPct;
    const okCap = shoeRatioPct <= maxGreenshoePct + 0.05;
    checks.push({
      id: nextId(),
      kind: "IPO_GREENSHOE_CAP",
      sheetName: best.sheetName,
      category: "Greenshoe / Overallotment",
      title: `Greenshoe Overallotment Cap Proof (${shoeRatioPct.toFixed(1)}% vs ${maxGreenshoePct.toFixed(1)}% FINRA/SEC Limit)`,
      expectedValue: maxGreenshoePct,
      actualValue: shoeRatioPct,
      variance: shoeRatioPct - maxGreenshoePct,
      unit: "PCT",
      currency: ccy,
      status: okCap ? "PASS" : "FAIL",
      severity: okCap ? "GREEN" : "RED",
      detail: `Greenshoe (${formatIpoShares(shoeSh)}) is ${shoeRatioPct.toFixed(2)}% of Base Offering (${formatIpoShares(effectiveBaseSh)}); standard FINRA/SEC overallotment cap is ${maxGreenshoePct.toFixed(1)}%.`,
      refs: [best.greenshoeShares!.ref, ...(best.baseOfferingShares ? [best.baseOfferingShares.ref] : best.primaryShares ? [best.primaryShares.ref] : [])],
    });
    // RT123-05: Reconcile stated Greenshoe % row against computed Greenshoe ratio!
    if (best.greenshoePctReported) {
      const diffPct = best.greenshoePctReported.val - shoeRatioPct;
      const okPct = Math.abs(diffPct) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "IPO_GREENSHOE_CAP",
        sheetName: best.sheetName,
        category: "Greenshoe / Overallotment",
        title: "Stated Greenshoe % Reconciliation (Greenshoe Shares ÷ Base Shares)",
        expectedValue: shoeRatioPct,
        actualValue: best.greenshoePctReported.val,
        variance: diffPct,
        unit: "PCT",
        currency: ccy,
        status: okPct ? "PASS" : "FAIL",
        severity: okPct ? "GREEN" : "RED",
        detail: `Computed Greenshoe % = ${shoeRatioPct.toFixed(2)}% vs Stated ${best.greenshoePctReported.val.toFixed(2)}%.`,
        refs: [best.greenshoeShares!.ref, best.greenshoePctReported.ref],
      });
    }
  }

  const computedShoeGross = shoeSh !== undefined && offerPrice !== undefined ? shoeSh * offerPrice : undefined;
  const effectiveShoeGross = best.greenshoeGrossProceeds?.val ?? computedShoeGross;
  baseMetrics.greenshoeGrossProceeds = effectiveShoeGross;

  if (effectiveBaseGross !== undefined && effectiveShoeGross !== undefined && best.totalGrossProceedsInclShoe) {
    const expectedFull = effectiveBaseGross + effectiveShoeGross;
    const diff = best.totalGrossProceedsInclShoe.val - expectedFull;
    const ok = Math.abs(diff) <= localMoneyTol(expectedFull);
    baseMetrics.totalGrossProceedsInclShoe = best.totalGrossProceedsInclShoe.val;
    checks.push({
      id: nextId(),
      kind: "IPO_GREENSHOE_CAP",
      sheetName: best.sheetName,
      category: "Greenshoe / Overallotment",
      title: "Total Offering Size incl. Full Greenshoe (Base Gross + Greenshoe Gross)",
      expectedValue: expectedFull,
      actualValue: best.totalGrossProceedsInclShoe.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Base (${formatIpoMoney(effectiveBaseGross, ccy)}) + Greenshoe (${formatIpoMoney(effectiveShoeGross, ccy)}) = ${formatIpoMoney(expectedFull, ccy)} vs Stated ${formatIpoMoney(best.totalGrossProceedsInclShoe.val, ccy)}.`,
      refs: [
        ...(best.baseGrossProceeds ? [best.baseGrossProceeds.ref] : []),
        ...(best.greenshoeGrossProceeds ? [best.greenshoeGrossProceeds.ref] : best.greenshoeShares ? [best.greenshoeShares.ref] : []),
        best.totalGrossProceedsInclShoe.ref,
      ],
    });
  }

  // 4. Underwriting Discount (Gross Spread) & Net Proceeds to Issuer (RT123-04: supports 100% Secondary & Combined S-1 Total Discount!)
  const spreadPct = options?.grossSpreadPct !== undefined ? options.grossSpreadPct : best.grossSpreadPct?.val;
  baseMetrics.grossSpreadPct = spreadPct;

  const isSecondaryOnly = (primSh ?? 0) === 0 && secSh > 0;
  const computedPrimUwDisc = effectivePrimGross !== undefined && spreadPct !== undefined ? effectivePrimGross * (spreadPct / 100) : undefined;
  const computedBaseUwDisc = effectiveBaseGross !== undefined && spreadPct !== undefined ? effectiveBaseGross * (spreadPct / 100) : undefined;

  let uwBasisLabel = "Primary Gross";
  let uwBasisGross = effectivePrimGross;
  let expectedUwDisc = computedPrimUwDisc;
  let isCombinedCoverDiscount = false;

  if (isSecondaryOnly && computedBaseUwDisc !== undefined) {
    uwBasisLabel = "Secondary Gross";
    uwBasisGross = effectiveBaseGross;
    expectedUwDisc = computedBaseUwDisc;
  } else if (
    best.underwritingDiscount &&
    computedPrimUwDisc !== undefined &&
    computedBaseUwDisc !== undefined &&
    effectiveSecGross > 0 &&
    Math.abs(best.underwritingDiscount.val - computedBaseUwDisc) < Math.abs(best.underwritingDiscount.val - computedPrimUwDisc) &&
    Math.abs(best.underwritingDiscount.val - computedBaseUwDisc) <= localMoneyTol(computedBaseUwDisc)
  ) {
    uwBasisLabel = "Total Base Gross";
    uwBasisGross = effectiveBaseGross;
    expectedUwDisc = computedBaseUwDisc;
    isCombinedCoverDiscount = true;
  }

  const effectiveUwDisc = best.underwritingDiscount?.val ?? expectedUwDisc;
  baseMetrics.underwritingDiscount = effectiveUwDisc;
  baseMetrics.offeringExpenses = best.offeringExpenses?.val;

  if (expectedUwDisc !== undefined && best.underwritingDiscount) {
    const diff = best.underwritingDiscount.val - expectedUwDisc;
    const ok = Math.abs(diff) <= localMoneyTol(expectedUwDisc);
    checks.push({
      id: nextId(),
      kind: "IPO_NET_PROCEEDS_USES",
      sheetName: best.sheetName,
      category: "Net Proceeds & Spread",
      title: `Underwriting Discount Proof (${uwBasisLabel} × ${spreadPct!.toFixed(2)}% Gross Spread)`,
      expectedValue: expectedUwDisc,
      actualValue: best.underwritingDiscount.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `${formatIpoMoney(uwBasisGross!, ccy)} × ${spreadPct!.toFixed(2)}% = ${formatIpoMoney(expectedUwDisc, ccy)} vs Stated Underwriting Discount ${formatIpoMoney(best.underwritingDiscount.val, ccy)}.`,
      refs: [
        ...(best.primaryGrossProceeds ? [best.primaryGrossProceeds.ref] : []),
        ...(best.grossSpreadPct ? [best.grossSpreadPct.ref] : []),
        best.underwritingDiscount.ref,
      ],
    });
  }

  if (spreadPct !== undefined && spreadPct > 8.5) {
    checks.push({
      id: nextId(),
      kind: "IPO_NET_PROCEEDS_USES",
      sheetName: best.sheetName,
      category: "Net Proceeds & Spread",
      title: `Elevated Underwriting Gross Spread Watch (${spreadPct.toFixed(2)}% > 8.5%)`,
      expectedValue: 8.5,
      actualValue: spreadPct,
      variance: spreadPct - 8.5,
      unit: "PCT",
      currency: ccy,
      status: "WARNING",
      severity: "AMBER",
      detail: `Underwriting gross spread (${spreadPct.toFixed(2)}%) exceeds typical institutional ECM band (1.5%–7.0% for mid/large-cap IPOs).`,
      refs: best.grossSpreadPct ? [best.grossSpreadPct.ref] : [],
    });
  }

  const issuerUwDisc = isSecondaryOnly ? 0 : isCombinedCoverDiscount && computedPrimUwDisc !== undefined ? computedPrimUwDisc : effectiveUwDisc;
  const computedNetProceeds = isSecondaryOnly
    ? 0
    : effectivePrimGross !== undefined && issuerUwDisc !== undefined
      ? effectivePrimGross - issuerUwDisc - (best.offeringExpenses?.val ?? 0)
      : undefined;
  const effectiveNetProceeds = best.netProceedsToIssuer?.val ?? computedNetProceeds;
  baseMetrics.netProceedsToIssuer = effectiveNetProceeds;

  if (computedNetProceeds !== undefined && best.netProceedsToIssuer) {
    const diff = best.netProceedsToIssuer.val - computedNetProceeds;
    const tolNet = localMoneyTol(Math.max(Math.abs(computedNetProceeds), Math.abs(effectivePrimGross ?? 0)));
    const ok = Math.abs(diff) <= tolNet;
    const secLeakHint =
      !ok && effectiveSecGross > 0 && Math.abs(diff - effectiveSecGross) <= Math.max(tolNet * 2, effectiveSecGross * 0.02)
        ? " — CRITICAL S-1 BUG: Secondary selling stockholder proceeds appear leaked into Issuer Net Proceeds!"
        : ".";
    checks.push({
      id: nextId(),
      kind: "IPO_NET_PROCEEDS_USES",
      sheetName: best.sheetName,
      category: "Net Proceeds & Spread",
      title: "Net Proceeds to Issuer Proof (Primary Gross − Issuer Underwriting Discount − Offering Expenses)",
      expectedValue: computedNetProceeds,
      actualValue: best.netProceedsToIssuer.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `${formatIpoMoney(effectivePrimGross ?? 0, ccy)} − ${formatIpoMoney(issuerUwDisc ?? 0, ccy)} − ${formatIpoMoney(best.offeringExpenses?.val ?? 0, ccy)} = ${formatIpoMoney(computedNetProceeds, ccy)} vs Stated Net Proceeds ${formatIpoMoney(best.netProceedsToIssuer.val, ccy)}${secLeakHint}`,
      refs: [
        ...(best.primaryGrossProceeds ? [best.primaryGrossProceeds.ref] : []),
        ...(best.underwritingDiscount ? [best.underwritingDiscount.ref] : []),
        ...(best.offeringExpenses ? [best.offeringExpenses.ref] : []),
        best.netProceedsToIssuer.ref,
      ],
    });
  }

  // 5. Use of Proceeds Footing & Net Proceeds Tie-Out (RT123-09: split atomic footing vs tie-out + RT123-14 negative use check!)
  const sumUses = best.usesOfProceeds.length > 0 ? best.usesOfProceeds.reduce((a, b) => a + b.val, 0) : undefined;
  const usesDenom = Math.max(Math.abs(effectiveNetProceeds ?? sumUses ?? 1), 1);
  const usesList: IpoUseOfProceedsItem[] = best.usesOfProceeds.map((u) => ({
    label: u.label,
    amount: u.val,
    sharePct: (u.val / usesDenom) * 100,
    ref: u.ref,
  }));

  const negUses = best.usesOfProceeds.filter((u) => u.val < 0);
  if (negUses.length > 0) {
    checks.push({
      id: nextId(),
      kind: "IPO_NET_PROCEEDS_USES",
      sheetName: best.sheetName,
      category: "Use of Proceeds",
      title: `Negative Use of Proceeds Line Item Detected (${negUses.length})`,
      expectedValue: 0,
      actualValue: negUses[0]!.val,
      variance: negUses[0]!.val,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Use of Proceeds line "${negUses[0]!.label}" (${formatIpoMoney(negUses[0]!.val, ccy)}) is negative — uses of IPO proceeds must be non-negative allocations.`,
      refs: negUses.map((u) => u.ref),
    });
  }

  if (sumUses !== undefined && best.statedTotalUses) {
    const diffFoot = best.statedTotalUses.val - sumUses;
    const okFoot = Math.abs(diffFoot) <= localMoneyTol(sumUses);
    checks.push({
      id: nextId(),
      kind: "IPO_NET_PROCEEDS_USES",
      sheetName: best.sheetName,
      category: "Use of Proceeds",
      title: "Use of Proceeds Schedule Footing (Sum of Line Items === Stated Total Uses)",
      expectedValue: sumUses,
      actualValue: best.statedTotalUses.val,
      variance: diffFoot,
      unit: "MONEY",
      currency: ccy,
      status: okFoot ? "PASS" : "FAIL",
      severity: okFoot ? "GREEN" : "RED",
      detail: `Sum of ${usesList.length} use lines (${formatIpoMoney(sumUses, ccy)}) vs Stated Total Use of Proceeds (${formatIpoMoney(best.statedTotalUses.val, ccy)}); variance ${formatIpoMoney(diffFoot, ccy)}.`,
      refs: [...usesList.filter((u) => u.ref).map((u) => u.ref!), best.statedTotalUses.ref],
    });
  }

  if (sumUses !== undefined && effectiveNetProceeds !== undefined) {
    const diffNet = sumUses - effectiveNetProceeds;
    const okNetTie = Math.abs(diffNet) <= localMoneyTol(effectiveNetProceeds);
    checks.push({
      id: nextId(),
      kind: "IPO_NET_PROCEEDS_USES",
      sheetName: best.sheetName,
      category: "Use of Proceeds",
      title: "Use of Proceeds Tie-Out (Sum of Stated Uses === Net Proceeds to Issuer)",
      expectedValue: effectiveNetProceeds,
      actualValue: sumUses,
      variance: diffNet,
      unit: "MONEY",
      currency: ccy,
      status: okNetTie ? "PASS" : "FAIL",
      severity: okNetTie ? "GREEN" : "RED",
      detail: `Sum of ${usesList.length} uses (${formatIpoMoney(sumUses, ccy)}) vs Net Proceeds to Issuer (${formatIpoMoney(effectiveNetProceeds, ccy)}); variance ${formatIpoMoney(diffNet, ccy)}.`,
      refs: [...usesList.filter((u) => u.ref).map((u) => u.ref!), ...(best.netProceedsToIssuer ? [best.netProceedsToIssuer.ref] : [])],
    });
  }

  // 6. Post-IPO Shares, Market Cap, Free Float & Lock-Up Overhang
  baseMetrics.preIpoShares = best.preIpoShares?.val;
  baseMetrics.tsmDilutiveShares = best.tsmDilutiveShares?.val;

  const computedPostBasic = best.preIpoShares && primSh !== undefined ? best.preIpoShares.val + primSh : undefined;
  const effectivePostBasic = best.postIpoBasicShares?.val ?? computedPostBasic;
  baseMetrics.postIpoBasicShares = effectivePostBasic;

  if (computedPostBasic !== undefined && best.postIpoBasicShares) {
    const diff = best.postIpoBasicShares.val - computedPostBasic;
    const tolSh = localShareTol(computedPostBasic);
    const ok = Math.abs(diff) <= tolSh;
    const secDoubleHint =
      !ok && secSh > 0 && Math.abs(diff - secSh) <= Math.max(tolSh * 2, secSh * 0.02)
        ? " — CRITICAL S-1 BUG: Secondary shares were double-counted as new dilutive shares!"
        : ".";
    checks.push({
      id: nextId(),
      kind: "IPO_SHARES_FLOAT",
      sheetName: best.sheetName,
      category: "Share Count & Float",
      title: "Post-IPO Basic Shares Proof (Pre-IPO Shares + Primary New Shares)",
      expectedValue: computedPostBasic,
      actualValue: best.postIpoBasicShares.val,
      variance: diff,
      unit: "SHARES",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Pre-IPO (${formatIpoShares(best.preIpoShares!.val)}) + Primary (${formatIpoShares(primSh!)}) = ${formatIpoShares(computedPostBasic)} vs Stated ${formatIpoShares(best.postIpoBasicShares.val)}${secDoubleHint}`,
      refs: [best.preIpoShares!.ref, best.primaryShares!.ref, best.postIpoBasicShares.ref],
    });
  }

  const computedPostDiluted =
    effectivePostBasic !== undefined && best.tsmDilutiveShares ? effectivePostBasic + best.tsmDilutiveShares.val : undefined;
  const effectivePostDiluted = best.postIpoDilutedShares?.val ?? computedPostDiluted ?? effectivePostBasic;
  baseMetrics.postIpoDilutedShares = effectivePostDiluted;

  if (computedPostDiluted !== undefined && best.postIpoDilutedShares) {
    const diff = best.postIpoDilutedShares.val - computedPostDiluted;
    const ok = Math.abs(diff) <= localShareTol(computedPostDiluted);
    checks.push({
      id: nextId(),
      kind: "IPO_SHARES_FLOAT",
      sheetName: best.sheetName,
      category: "Share Count & Float",
      title: "Post-IPO Fully Diluted Shares Proof (Post-IPO Basic + TSM Dilutive Shares)",
      expectedValue: computedPostDiluted,
      actualValue: best.postIpoDilutedShares.val,
      variance: diff,
      unit: "SHARES",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Post-IPO Basic (${formatIpoShares(effectivePostBasic!)}) + TSM Dilutive (${formatIpoShares(best.tsmDilutiveShares!.val)}) = ${formatIpoShares(computedPostDiluted)} vs Stated ${formatIpoShares(best.postIpoDilutedShares.val)}.`,
      refs: [
        ...(best.postIpoBasicShares ? [best.postIpoBasicShares.ref] : []),
        best.tsmDilutiveShares!.ref,
        best.postIpoDilutedShares.ref,
      ],
    });
  }

  // RT123-16: Support BOTH Fully Diluted and Basic Market Cap presentations!
  const computedMcapDiluted = effectivePostDiluted !== undefined && offerPrice !== undefined ? effectivePostDiluted * offerPrice : undefined;
  const computedMcapBasic = effectivePostBasic !== undefined && offerPrice !== undefined ? effectivePostBasic * offerPrice : undefined;
  const statedMcapLabel = best.postIpoMarketCap?.ref.label?.toLowerCase() ?? "";
  const useBasicMcap =
    best.postIpoMarketCap !== undefined &&
    computedMcapBasic !== undefined &&
    computedMcapDiluted !== undefined &&
    !/\bdiluted\b/.test(statedMcapLabel) &&
    Math.abs(best.postIpoMarketCap.val - computedMcapBasic) < Math.abs(best.postIpoMarketCap.val - computedMcapDiluted);
  const computedMcap = useBasicMcap ? computedMcapBasic : computedMcapDiluted;
  const mcapShareBasis = useBasicMcap ? effectivePostBasic : effectivePostDiluted;
  const effectiveMcap = best.postIpoMarketCap?.val ?? computedMcap;
  baseMetrics.postIpoMarketCap = effectiveMcap;

  if (computedMcap !== undefined && best.postIpoMarketCap) {
    const diff = best.postIpoMarketCap.val - computedMcap;
    const ok = Math.abs(diff) <= localMoneyTol(computedMcap);
    checks.push({
      id: nextId(),
      kind: "IPO_VALUATION_EV",
      sheetName: best.sheetName,
      category: "Valuation & EV",
      title: `Post-IPO Market Capitalization Proof (${useBasicMcap ? "Basic" : "Fully Diluted"} Shares × Offer Price)`,
      expectedValue: computedMcap,
      actualValue: best.postIpoMarketCap.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `${formatIpoShares(mcapShareBasis!)} × ${formatIpoPerShare(offerPrice!, ccy)} = ${formatIpoMoney(computedMcap, ccy)} vs Stated Market Cap ${formatIpoMoney(best.postIpoMarketCap.val, ccy)}.`,
      refs: [
        ...(best.postIpoDilutedShares ? [best.postIpoDilutedShares.ref] : best.postIpoBasicShares ? [best.postIpoBasicShares.ref] : []),
        ...(best.offerPrice ? [best.offerPrice.ref] : []),
        best.postIpoMarketCap.ref,
      ],
    });
  }

  if (effectiveBaseSh !== undefined && effectivePostBasic && effectivePostBasic > 0) {
    const floatPctBasic = (effectiveBaseSh / effectivePostBasic) * 100;
    const floatPctDiluted = effectivePostDiluted && effectivePostDiluted > 0 ? (effectiveBaseSh / effectivePostDiluted) * 100 : floatPctBasic;
    const computedFloatPct =
      best.publicFreeFloatPct && Math.abs(best.publicFreeFloatPct.val - floatPctDiluted) < Math.abs(best.publicFreeFloatPct.val - floatPctBasic)
        ? floatPctDiluted
        : floatPctBasic;
    baseMetrics.publicFreeFloatPct = computedFloatPct;
    baseMetrics.insiderLockupPct = 100 - computedFloatPct;

    if (best.publicFreeFloatPct) {
      const diff = best.publicFreeFloatPct.val - computedFloatPct;
      const ok = Math.abs(diff) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "IPO_SHARES_FLOAT",
        sheetName: best.sheetName,
        category: "Share Count & Float",
        title: "Public Free Float % Proof (Base Offering Shares ÷ Post-IPO Shares)",
        expectedValue: computedFloatPct,
        actualValue: best.publicFreeFloatPct.val,
        variance: diff,
        unit: "PCT",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Computed Free Float = ${computedFloatPct.toFixed(1)}% vs Stated ${best.publicFreeFloatPct.val.toFixed(1)}%.`,
        refs: [best.publicFreeFloatPct.ref],
      });
    }

    // RT123-05: Reconcile stated Insider Lock-Up / Retained Ownership % against 100% - Free Float %!
    if (best.insiderLockupPct) {
      const expectedLockup = 100 - computedFloatPct;
      const diffLock = best.insiderLockupPct.val - expectedLockup;
      const okLock = Math.abs(diffLock) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "IPO_SHARES_FLOAT",
        sheetName: best.sheetName,
        category: "Share Count & Float",
        title: "Insider Lock-Up Ownership % Reconciliation (100% − Free Float %)",
        expectedValue: expectedLockup,
        actualValue: best.insiderLockupPct.val,
        variance: diffLock,
        unit: "PCT",
        currency: ccy,
        status: okLock ? "PASS" : "FAIL",
        severity: okLock ? "GREEN" : "RED",
        detail: `Expected Insider Lock-Up Ownership = ${expectedLockup.toFixed(1)}% vs Stated ${best.insiderLockupPct.val.toFixed(1)}%.`,
        refs: [best.insiderLockupPct.ref],
      });
    }

    if (computedFloatPct < 10) {
      checks.push({
        id: nextId(),
        kind: "IPO_SHARES_FLOAT",
        sheetName: best.sheetName,
        category: "Share Count & Float",
        title: `Low Public Free Float / Lock-Up Overhang Watch (${computedFloatPct.toFixed(1)}% Float · ${(100 - computedFloatPct).toFixed(1)}% Locked Up)`,
        expectedValue: 10,
        actualValue: computedFloatPct,
        variance: computedFloatPct - 10,
        unit: "PCT",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `Public free float (${computedFloatPct.toFixed(1)}%) is below 10% — elevated post-IPO volatility and 180-day lock-up expiration overhang (${(100 - computedFloatPct).toFixed(1)}%).`,
        refs: best.publicFreeFloatPct ? [best.publicFreeFloatPct.ref] : [],
      });
    }
  }

  // 7. Post-IPO Pro Forma Balance Sheet, Enterprise Value & Valuation Multiples
  const debtRepay = best.debtRepayment?.val ?? 0;
  baseMetrics.preIpoCash = best.preIpoCash?.val;
  baseMetrics.preIpoDebt = best.preIpoDebt?.val;
  baseMetrics.debtRepayment = best.debtRepayment?.val;

  const computedPfCash = best.preIpoCash && effectiveNetProceeds !== undefined ? best.preIpoCash.val + effectiveNetProceeds - debtRepay : undefined;
  const effectivePfCash = best.proFormaCash?.val ?? computedPfCash;
  baseMetrics.proFormaCash = effectivePfCash;

  if (computedPfCash !== undefined && best.proFormaCash) {
    const diff = best.proFormaCash.val - computedPfCash;
    const ok = Math.abs(diff) <= localMoneyTol(computedPfCash);
    checks.push({
      id: nextId(),
      kind: "IPO_VALUATION_EV",
      sheetName: best.sheetName,
      category: "Valuation & EV",
      title: "Post-IPO Pro Forma Cash Proof (Pre-IPO Cash + Net Proceeds − Debt Repayment)",
      expectedValue: computedPfCash,
      actualValue: best.proFormaCash.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Pre-IPO Cash (${formatIpoMoney(best.preIpoCash!.val, ccy)}) + Net Proceeds (${formatIpoMoney(effectiveNetProceeds!, ccy)}) − Debt Repaid (${formatIpoMoney(debtRepay, ccy)}) = ${formatIpoMoney(computedPfCash, ccy)} vs Stated ${formatIpoMoney(best.proFormaCash.val, ccy)}.`,
      refs: [best.preIpoCash!.ref, ...(best.netProceedsToIssuer ? [best.netProceedsToIssuer.ref] : []), best.proFormaCash.ref],
    });
  }

  // RT123-07: Fail when Debt Repayment exceeds Pre-IPO Debt instead of silently clamping to 0!
  const computedPfDebt = best.preIpoDebt ? best.preIpoDebt.val - debtRepay : undefined;
  const effectivePfDebt = best.proFormaDebt?.val ?? (computedPfDebt !== undefined ? Math.max(0, computedPfDebt) : undefined);
  baseMetrics.proFormaDebt = effectivePfDebt;

  if (best.preIpoDebt && debtRepay > best.preIpoDebt.val + localMoneyTol(best.preIpoDebt.val)) {
    checks.push({
      id: nextId(),
      kind: "IPO_VALUATION_EV",
      sheetName: best.sheetName,
      category: "Valuation & EV",
      title: "Over-Repayment Error: IPO Debt Repayment Exceeds Pre-IPO Debt",
      expectedValue: best.preIpoDebt.val,
      actualValue: debtRepay,
      variance: debtRepay - best.preIpoDebt.val,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Scheduled Debt Repayment (${formatIpoMoney(debtRepay, ccy)}) exceeds Pre-IPO Total Debt (${formatIpoMoney(best.preIpoDebt.val, ccy)}) by ${formatIpoMoney(debtRepay - best.preIpoDebt.val, ccy)}.`,
      refs: [best.preIpoDebt.ref, ...(best.debtRepayment ? [best.debtRepayment.ref] : [])],
    });
  } else if (computedPfDebt !== undefined && best.proFormaDebt) {
    const diff = best.proFormaDebt.val - computedPfDebt;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(best.preIpoDebt!.val), Math.abs(computedPfDebt)));
    checks.push({
      id: nextId(),
      kind: "IPO_VALUATION_EV",
      sheetName: best.sheetName,
      category: "Valuation & EV",
      title: "Post-IPO Pro Forma Debt Proof (Pre-IPO Debt − Debt Repayment)",
      expectedValue: computedPfDebt,
      actualValue: best.proFormaDebt.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Pre-IPO Debt (${formatIpoMoney(best.preIpoDebt!.val, ccy)}) − Debt Repaid (${formatIpoMoney(debtRepay, ccy)}) = ${formatIpoMoney(computedPfDebt, ccy)} vs Stated ${formatIpoMoney(best.proFormaDebt.val, ccy)}.`,
      refs: [best.preIpoDebt!.ref, best.proFormaDebt.ref],
    });
  }

  const computedEv =
    effectiveMcap !== undefined && (effectivePfDebt !== undefined || effectivePfCash !== undefined)
      ? effectiveMcap + (effectivePfDebt ?? 0) - (effectivePfCash ?? 0)
      : undefined;
  const effectiveEv = best.proFormaEv?.val ?? computedEv;
  baseMetrics.proFormaEv = effectiveEv;

  if (computedEv !== undefined && best.proFormaEv) {
    const diff = best.proFormaEv.val - computedEv;
    const ok = Math.abs(diff) <= localMoneyTol(computedEv);
    checks.push({
      id: nextId(),
      kind: "IPO_VALUATION_EV",
      sheetName: best.sheetName,
      category: "Valuation & EV",
      title: "Post-IPO Enterprise Value Proof (Market Cap + Pro Forma Debt − Pro Forma Cash)",
      expectedValue: computedEv,
      actualValue: best.proFormaEv.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Market Cap (${formatIpoMoney(effectiveMcap!, ccy)}) + Debt (${formatIpoMoney(effectivePfDebt ?? 0, ccy)}) − Cash (${formatIpoMoney(effectivePfCash ?? 0, ccy)}) = ${formatIpoMoney(computedEv, ccy)} vs Stated EV ${formatIpoMoney(best.proFormaEv.val, ccy)}.`,
      refs: [
        ...(best.postIpoMarketCap ? [best.postIpoMarketCap.ref] : []),
        ...(best.proFormaDebt ? [best.proFormaDebt.ref] : []),
        ...(best.proFormaCash ? [best.proFormaCash.ref] : []),
        best.proFormaEv.ref,
      ],
    });
  }

  // EV Multiples
  const checkMultiple = (
    title: string,
    denom: { val: number; ref: IpoCellRef } | undefined,
    reported: { val: number; ref: IpoCellRef } | undefined,
    setter: (v: number) => void,
  ) => {
    if (effectiveEv !== undefined && denom && denom.val > 0) {
      const comp = effectiveEv / denom.val;
      setter(comp);
      if (reported) {
        const diff = reported.val - comp;
        const ok = Math.abs(diff) <= multTol;
        checks.push({
          id: nextId(),
          kind: "IPO_VALUATION_EV",
          sheetName: best!.sheetName,
          category: "Valuation & EV",
          title,
          expectedValue: comp,
          actualValue: reported.val,
          variance: diff,
          unit: "MULTIPLE",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          detail: `Computed ${comp.toFixed(2)}× vs Reported ${reported.val.toFixed(2)}× (var ${diff >= 0 ? "+" : ""}${diff.toFixed(2)}×).`,
          refs: [...(best!.proFormaEv ? [best!.proFormaEv.ref] : []), denom.ref, reported.ref],
        });
      }
    }
  };
  baseMetrics.ltmRevenue = best.ltmRevenue?.val;
  baseMetrics.ntmRevenue = best.ntmRevenue?.val;
  baseMetrics.ltmEbitda = best.ltmEbitda?.val;
  baseMetrics.ntmEbitda = best.ntmEbitda?.val;
  checkMultiple("EV / LTM Revenue Multiple Proof", best.ltmRevenue, best.evToLtmRevX, (v) => (baseMetrics.evToLtmRevX = v));
  checkMultiple("EV / NTM Revenue Multiple Proof", best.ntmRevenue, best.evToNtmRevX, (v) => (baseMetrics.evToNtmRevX = v));
  checkMultiple("EV / LTM EBITDA Multiple Proof", best.ltmEbitda, best.evToLtmEbitdaX, (v) => (baseMetrics.evToLtmEbitdaX = v));
  checkMultiple("EV / NTM EBITDA Multiple Proof", best.ntmEbitda, best.evToNtmEbitdaX, (v) => (baseMetrics.evToNtmEbitdaX = v));

  // 8. SEC Reg S-K Item 506 Immediate Book Value Dilution Proof
  baseMetrics.preIpoNtbv = best.preIpoNtbv?.val;
  const computedPfNtbv = best.preIpoNtbv && effectiveNetProceeds !== undefined ? best.preIpoNtbv.val + effectiveNetProceeds : undefined;
  const effectivePfNtbv = best.proFormaNtbv?.val ?? computedPfNtbv;
  baseMetrics.proFormaNtbv = effectivePfNtbv;

  if (computedPfNtbv !== undefined && best.proFormaNtbv) {
    const diff = best.proFormaNtbv.val - computedPfNtbv;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(computedPfNtbv), Math.abs(effectiveNetProceeds ?? 0)));
    checks.push({
      id: nextId(),
      kind: "IPO_ITEM506_DILUTION",
      sheetName: best.sheetName,
      category: "Reg S-K Item 506 Dilution",
      title: "Pro Forma Net Tangible Book Value (Pre-IPO NTBV + Net Proceeds)",
      expectedValue: computedPfNtbv,
      actualValue: best.proFormaNtbv.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Pre-IPO NTBV (${formatIpoMoney(best.preIpoNtbv!.val, ccy)}) + Net Proceeds (${formatIpoMoney(effectiveNetProceeds!, ccy)}) = ${formatIpoMoney(computedPfNtbv, ccy)} vs Stated ${formatIpoMoney(best.proFormaNtbv.val, ccy)}.`,
      refs: [best.preIpoNtbv!.ref, ...(best.netProceedsToIssuer ? [best.netProceedsToIssuer.ref] : []), best.proFormaNtbv.ref],
    });
  }

  const ntbvShareDenom = effectivePostBasic ?? effectivePostDiluted;
  const computedNtbvPs = effectivePfNtbv !== undefined && ntbvShareDenom && ntbvShareDenom > 0 ? effectivePfNtbv / ntbvShareDenom : undefined;
  const effectiveNtbvPs = best.proFormaNtbvPerShare?.val ?? computedNtbvPs;
  baseMetrics.proFormaNtbvPerShare = effectiveNtbvPs;

  if (computedNtbvPs !== undefined && best.proFormaNtbvPerShare) {
    const diff = best.proFormaNtbvPerShare.val - computedNtbvPs;
    const ok = Math.abs(diff) <= perShareTol;
    checks.push({
      id: nextId(),
      kind: "IPO_ITEM506_DILUTION",
      sheetName: best.sheetName,
      category: "Reg S-K Item 506 Dilution",
      title: "Pro Forma NTBV per Share Proof (Pro Forma NTBV ÷ Post-IPO Basic Shares)",
      expectedValue: computedNtbvPs,
      actualValue: best.proFormaNtbvPerShare.val,
      variance: diff,
      unit: "PER_SHARE",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `${formatIpoMoney(effectivePfNtbv!, ccy)} ÷ ${formatIpoShares(ntbvShareDenom!)} = ${formatIpoPerShare(computedNtbvPs, ccy)} vs Stated ${formatIpoPerShare(best.proFormaNtbvPerShare.val, ccy)}.`,
      refs: [...(best.proFormaNtbv ? [best.proFormaNtbv.ref] : []), best.proFormaNtbvPerShare.ref],
    });
  }

  if (offerPrice !== undefined && effectiveNtbvPs !== undefined) {
    const computedDilPs = offerPrice - effectiveNtbvPs;
    const computedDilPct = offerPrice > 0 ? (computedDilPs / offerPrice) * 100 : undefined;
    baseMetrics.immediateDilutionPerShare = computedDilPs;
    baseMetrics.immediateDilutionPct = computedDilPct;

    if (best.immediateDilutionPerShare) {
      const diff = best.immediateDilutionPerShare.val - computedDilPs;
      const ok = Math.abs(diff) <= perShareTol;
      checks.push({
        id: nextId(),
        kind: "IPO_ITEM506_DILUTION",
        sheetName: best.sheetName,
        category: "Reg S-K Item 506 Dilution",
        title: "SEC Item 506 Immediate Dilution per Share (Offer Price − Pro Forma NTBV/Sh)",
        expectedValue: computedDilPs,
        actualValue: best.immediateDilutionPerShare.val,
        variance: diff,
        unit: "PER_SHARE",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${formatIpoPerShare(offerPrice, ccy)} − ${formatIpoPerShare(effectiveNtbvPs, ccy)} = ${formatIpoPerShare(computedDilPs, ccy)} vs Stated ${formatIpoPerShare(best.immediateDilutionPerShare.val, ccy)}.`,
        refs: [...(best.offerPrice ? [best.offerPrice.ref] : []), ...(best.proFormaNtbvPerShare ? [best.proFormaNtbvPerShare.ref] : []), best.immediateDilutionPerShare.ref],
      });
    }

    // RT123-05: Reconcile stated Immediate Dilution % against computed dilution %!
    if (best.immediateDilutionPct && computedDilPct !== undefined) {
      const diffDilPct = best.immediateDilutionPct.val - computedDilPct;
      const okDilPct = Math.abs(diffDilPct) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "IPO_ITEM506_DILUTION",
        sheetName: best.sheetName,
        category: "Reg S-K Item 506 Dilution",
        title: "SEC Item 506 Immediate Dilution % Reconciliation (Dilution/Sh ÷ Offer Price)",
        expectedValue: computedDilPct,
        actualValue: best.immediateDilutionPct.val,
        variance: diffDilPct,
        unit: "PCT",
        currency: ccy,
        status: okDilPct ? "PASS" : "FAIL",
        severity: okDilPct ? "GREEN" : "RED",
        detail: `Computed Immediate Dilution % = ${computedDilPct.toFixed(1)}% vs Stated ${best.immediateDilutionPct.val.toFixed(1)}%.`,
        refs: [best.immediateDilutionPct.ref],
      });
    }

    if (computedDilPct !== undefined && computedDilPct > 85) {
      checks.push({
        id: nextId(),
        kind: "IPO_ITEM506_DILUTION",
        sheetName: best.sheetName,
        category: "Reg S-K Item 506 Dilution",
        title: `Steep Immediate Book Value Dilution Watch (${computedDilPct.toFixed(1)}% of Offer Price)`,
        expectedValue: 85,
        actualValue: computedDilPct,
        variance: computedDilPct - 85,
        unit: "PCT",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `New public investors experience ${computedDilPct.toFixed(1)}% immediate net tangible book value dilution (${formatIpoPerShare(computedDilPs, ccy)} / sh vs ${formatIpoPerShare(offerPrice, ccy)} offer price).`,
        refs: best.immediateDilutionPerShare ? [best.immediateDilutionPerShare.ref] : [],
      });
    }
  }

  if (checks.length === 0) {
    return {
      engine: "Crossfoot IPO & ECM Valuation, Greenshoe, Dilution & Use-of-Proceeds Engine",
      version: CROSSFOOT_VERSION,
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      metrics: baseMetrics,
      usesOfProceeds: usesList,
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No Institutional IPO / S-1 Offering, Greenshoe, Use-of-Proceeds, or Reg S-K Item 506 Dilution checks could be proven."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: IpoEcmAuditReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  const rawScore = Math.max(0, Math.min(100, Math.round(100 - failCount * 22 - warningCount * 7)));
  const ipoGrade: IpoEcmMetrics["ipoGrade"] =
    rawScore >= 97 ? "A+" : rawScore >= 90 ? "A" : rawScore >= 80 ? "B" : rawScore >= 70 ? "C" : rawScore >= 60 ? "D" : "F";
  baseMetrics.ipoScore = rawScore;
  baseMetrics.ipoGrade = ipoGrade;

  return {
    engine: "Crossfoot IPO & ECM Valuation, Greenshoe, Dilution & Use-of-Proceeds Engine",
    version: CROSSFOOT_VERSION,
    sourceName,
    evaluatedAtIso,
    overallStatus,
    metrics: baseMetrics,
    usesOfProceeds: usesList,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

export function renderIpoEcmMarkdown(
  report: IpoEcmAuditReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency;
  const lines: string[] = [];
  lines.push("# Crossfoot Institutional IPO & ECM Valuation, Greenshoe & Reg S-K Item 506 Audit Memo");
  lines.push("");
  lines.push(`- **Issuer / Offering:** ${escMd(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Filing / Pricing Date:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy || engagement?.reviewer) {
    lines.push(`- **Prepared By / Reviewer:** ${escMd(engagement?.preparedBy ?? "—")} / ${escMd(engagement?.reviewer ?? "—")}`);
  }
  lines.push(`- **IPO Audit Score:** **${m.ipoScore}/100 (Grade ${m.ipoGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`);
  lines.push(
    `- **Key Offering Metrics:** Offer Price ${m.offerPrice !== undefined ? formatIpoPerShare(m.offerPrice, ccy) : "—"} · Base Gross ${m.baseGrossProceeds !== undefined ? formatIpoMoney(m.baseGrossProceeds, ccy) : "—"} · Net Proceeds ${m.netProceedsToIssuer !== undefined ? formatIpoMoney(m.netProceedsToIssuer, ccy) : "—"} · Market Cap ${m.postIpoMarketCap !== undefined ? formatIpoMoney(m.postIpoMarketCap, ccy) : "—"} · Free Float ${m.publicFreeFloatPct !== undefined ? `${m.publicFreeFloatPct.toFixed(1)}%` : "—"}`,
  );
  lines.push("");

  if (report.checks.length > 0) {
    lines.push("## IPO Offering, Greenshoe, Valuation & Item 506 Dilution Checks");
    lines.push("| ID | Category | Check | Expected | Actual | Variance | Status | Detail |");
    lines.push("| --- | --- | --- | ---: | ---: | ---: | :---: | --- |");
    const fmt = (v: number | undefined, u: IpoAuditCheck["unit"], c: string, isVar: boolean) => {
      if (v === undefined || !Number.isFinite(v)) return "—";
      const sgn = isVar && v > 0 ? "+" : "";
      if (u === "PCT") return isVar ? `${sgn}${v.toFixed(2)} pp` : `${v.toFixed(1)}%`;
      if (u === "MULTIPLE") return `${sgn}${v.toFixed(2)}×`;
      if (u === "PER_SHARE") return `${sgn}${formatIpoPerShare(v, c)}`;
      if (u === "SHARES") return `${sgn}${formatIpoShares(v)}`;
      return `${sgn}${formatIpoMoney(v, c)}`;
    };
    for (const c of report.checks) {
      lines.push(
        `| ${escMd(c.id)} | ${escMd(c.category)} | ${escMd(c.title)} | ${escMd(fmt(c.expectedValue, c.unit, c.currency, false))} | ${escMd(fmt(c.actualValue, c.unit, c.currency, false))} | ${escMd(fmt(c.variance, c.unit, c.currency, true))} | **${c.status === "WARNING" ? "WATCH" : c.status}** | ${escMd(c.detail)} |`,
      );
    }
    lines.push("");
  }

  if (report.usesOfProceeds.length > 0) {
    lines.push("## Use of Net Proceeds Schedule");
    lines.push("| Use of Proceeds | Amount | % of Net Proceeds |");
    lines.push("| --- | ---: | ---: |");
    for (const u of report.usesOfProceeds) {
      lines.push(`| ${escMd(u.label)} | ${escMd(formatIpoMoney(u.amount, ccy))} | ${u.sharePct.toFixed(1)}% |`);
    }
    lines.push("");
  }

  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic IPO / ECM S-1 valuation, Greenshoe & Reg S-K Item 506 dilution verifier)._`);
  return lines.join("\n");
}
