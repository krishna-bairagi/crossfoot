/**
 * Crossfoot v10.0.0 — Institutional Financial Exchanges, Derivatives Clearinghouses & Market Infrastructure Audit Engine (#78)
 *
 * Zero-upload, browser-native institutional auditor covering global multi-asset exchanges,
 * derivatives clearinghouses, fixed-income/FX electronic venues & market-data infrastructure:
 *   - US Derivatives, Equities & Options Exchanges: CME Group (CME), Intercontinental Exchange (ICE),
 *     Nasdaq (NDAQ), Cboe Global Markets (CBOE)
 *   - Electronic Fixed-Income & Credit Venues: Tradeweb (TW), MarketAxess (MKTX)
 *   - Global Multi-Asset Exchanges & CCPs: Deutsche Börse (DB1, EUR), London Stock Exchange Group (LSEG, GBP),
 *     Hong Kong Exchanges & Clearing (HKEX, HKD), TMX Group (X, CAD), Euronext (ENX, EUR),
 *     B3 (B3SA3, BRL), Japan Exchange Group (JPX, JPY), Singapore Exchange (SGX, SGD)
 *
 * Verifies 20 deterministic institutional accounting & market-structure proofs + multi-period carryforwards:
 *   1. Total Volume Bridge: Average Daily Volume (ADV) × Trading Days = Total Contracts / Volume
 *   2. Clearing & Transaction Fee Proof: Total Contracts (or ADV × Trading Days) × Rate Per Contract (RPC) = Clearing & Transaction Fees
 *   3. Notional Trading / Capture Yield Proof: Cash Equities / Fixed Income Trading Volume × Capture Yield (bps or $/M) = Execution / Trading Fees
 *   4. Gross Revenue Mix Bridge: Clearing & Transaction + Market Data & Analytics + Listings & Issuer Services + Market Tech / Access (+ Other) = Total Gross Revenue
 *   5. Net Revenue Bridge (SEC 10-K / IFRS): Total Gross Revenue − Transaction-Based Expenses (Liquidity Payments / Section 31 / Routing & Rebates) = Net Revenue
 *   6. Non-Transaction / Recurring Revenue Mix %: (Market Data + Listings + Market Tech) ÷ Net Revenue (or Gross Revenue)
 *   7. Listed Companies / Issuers Rollforward & Multi-Period Carryforward: Beg + New Listings/IPOs − Delistings = End Listed Companies
 *   8. Open Interest Multi-Period Carryforward (when Beg & End OI present)
 *   9. Operating Expense Sum Bridge: Compensation + Tech & Comms + D&A + Other OpEx = Total Operating Expenses
 *  10. Operating Income (EBIT) Bridge: Net Revenue (or Gross Revenue) − Total OpEx (or OpEx sum) = Operating Income (with SG&A/Comp sign-flip guard)
 *  11. Operating (EBIT) Margin % Proof: EBIT ÷ Net Revenue (or Gross Revenue)
 *  12. Adjusted EBITDA Bridge: EBIT + D&A (+ optional SBC) = Adjusted EBITDA
 *  13. Adjusted EBITDA Margin % Proof: Adj. EBITDA ÷ Net Revenue (or Gross Revenue)
 *  14. Free Cash Flow Bridge: Operating Cash Flow − CapEx = Free Cash Flow
 *  15. FCF Margin % Proof: FCF ÷ Net Revenue (or Gross Revenue)
 *  16. FCF Conversion % Proof: FCF ÷ Adj. EBITDA (or Adj. Net Income)
 *  17. Corporate Net Debt Bridge: Total Corporate Debt − Unrestricted Corporate Cash & Cash Equivalents = Net Debt (strictly excludes clearing member performance bonds!)
 *  18. Net Leverage Proof: Net Debt ÷ Annualized Adj. EBITDA = Net Leverage (x)
 *  19. Clearinghouse (CCP) Safeguard Pool Proof: Clearing Member Margin / Performance Bonds + Guaranty / Default Fund = Total Clearing Safeguard Pool
 *  20. + 5 Peer-Tiered AMBER Institutional Risk Watches (Non-Txn Mix < 30% [20% pure derivatives], EBIT Margin < 45% [35% multi-asset/tech],
 *      EBITDA Margin < 50% [42% multi-asset/tech], FCF Conversion < 65%, Net Leverage > 3.5x)
 */

import type { EngagementMetadata, PdfExtractionResult, XlsxCellModel, XlsxSheetModel, XlsxWorkbookModel } from "./types.ts";

export type ExchCheckStatus = "PASS" | "WARNING" | "FAIL";
export type ExchCheckUnit =
  | "CURRENCY"
  | "PERCENT"
  | "CONTRACTS"
  | "DAYS"
  | "PER_CONTRACT"
  | "BPS"
  | "ISSUERS"
  | "MULTIPLE";

export interface ExchCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface ExchAuditCheck {
  id: string;
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  accountKey: string;
  label: string;
  expected: number | string;
  actual: number | string;
  variance?: number;
  unit: ExchCheckUnit;
  status: ExchCheckStatus;
  detail: string;
  refs: ExchCellRef[];
}

export interface ExchPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  moneyTol: number;
  advContracts?: number;
  notionalAdv?: number;
  notionalAdvCcy?: string;
  tradingDays?: number;
  totalContracts?: number;
  rpc?: number;
  rpcCcy?: string;
  notionalVolume?: number;
  notionalVolumeCcy?: string;
  captureYieldBps?: number;
  clearingTxnRev?: number;
  clearingTxnRevCcy?: string;
  marketDataRev?: number;
  marketDataRevCcy?: string;
  listingsRev?: number;
  listingsRevCcy?: string;
  marketTechRev?: number;
  marketTechRevCcy?: string;
  otherRev?: number;
  otherRevCcy?: string;
  grossRevenue?: number;
  grossRevenueCcy?: string;
  txnBasedExp?: number;
  txnBasedExpCcy?: string;
  netRevenue?: number;
  netRevenueCcy?: string;
  nonTxnMixPct?: number;
  begListedCos?: number;
  newListings?: number;
  delistings?: number;
  endListedCos?: number;
  begOpenInterest?: number;
  endOpenInterest?: number;
  compExpense?: number;
  compExpenseCcy?: string;
  techCommExpense?: number;
  techCommExpenseCcy?: string;
  daExpense?: number;
  daExpenseCcy?: string;
  sbcExpense?: number;
  sbcExpenseCcy?: string;
  otherOpex?: number;
  otherOpexCcy?: string;
  totalOpex?: number;
  totalOpexCcy?: string;
  ebit?: number;
  ebitCcy?: string;
  ebitMarginPct?: number;
  adjEbitda?: number;
  adjEbitdaCcy?: string;
  adjEbitdaMarginPct?: number;
  adjNetIncome?: number;
  adjNetIncomeCcy?: string;
  ocf?: number;
  ocfCcy?: string;
  capex?: number;
  capexCcy?: string;
  fcf?: number;
  fcfCcy?: string;
  fcfMarginPct?: number;
  fcfConversionPct?: number;
  totalDebt?: number;
  totalDebtCcy?: string;
  cashEquiv?: number;
  cashEquivCcy?: string;
  netDebt?: number;
  netDebtCcy?: string;
  netLeverageX?: number;
  clearingMarginDeposits?: number;
  clearingMarginDepositsCcy?: string;
  guarantyFund?: number;
  guarantyFundCcy?: string;
  totalSafeguardPool?: number;
  totalSafeguardPoolCcy?: string;
}

export interface ExchAuditMetrics {
  periodCount: number;
  primaryCurrency: string;
  latestAdvContracts?: number;
  latestRpc?: number;
  latestRpcCurrency?: string;
  latestGrossRevenue?: number;
  latestGrossRevenueCurrency?: string;
  latestNetRevenue?: number;
  latestNetRevenueCurrency?: string;
  latestNonTxnMixPct?: number;
  latestEbit?: number;
  latestEbitCurrency?: string;
  latestEbitMarginPct?: number;
  latestAdjEbitda?: number;
  latestAdjEbitdaCurrency?: string;
  latestAdjEbitdaMarginPct?: number;
  latestFcf?: number;
  latestFcfCurrency?: string;
  latestFcfConversionPct?: number;
  latestNetDebt?: number;
  latestNetDebtCurrency?: string;
  latestNetLeverageX?: number;
  latestEndListedCos?: number;
  latestTotalSafeguardPool?: number;
  latestSafeguardPoolCurrency?: string;
}

export interface ExchAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  checks: ExchAuditCheck[];
  schedule: ExchPeriodSchedule[];
  metrics: ExchAuditMetrics;
  warnings: string[];
}

export interface ExchAuditOptions {
  materiality?: number;
  currency?: string;
}

export function formatExchMoney(value: number, currency = "USD"): string {
  const symMap: Record<string, string> = {
    USD: "$",
    EUR: "€",
    GBP: "£",
    CHF: "CHF ",
    JPY: "¥",
    HKD: "HK$",
    CAD: "C$",
    AUD: "A$",
    SGD: "S$",
    BRL: "R$",
    CNY: "CN¥",
    INR: "₹",
    KRW: "₩",
    SEK: "SEK ",
    NOK: "NOK ",
    DKK: "DKK ",
  };
  const sym = symMap[currency.toUpperCase()] ?? `${currency.toUpperCase()} `;
  const sign = value < 0 ? "-" : "";
  const abs = Math.abs(value);
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

export function formatExchCount(value: number): string {
  const sign = value < 0 ? "-" : "";
  const abs = Math.abs(value);
  if (abs >= 1e9) return `${sign}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${Math.round(abs).toLocaleString("en-US")}`;
}

function colToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const r = (c - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out;
}

const CCY_TOK =
  "(?:(?:US|HK|NZ|MX|C|A|R|S)\\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)";

function cellEffectiveValue(cell: XlsxCellModel | undefined): string | number | boolean | null | undefined {
  if (!cell) return undefined;
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

function cellErrorCode(cell: XlsxCellModel | undefined): string | undefined {
  if (!cell) return undefined;
  if (cell.formula && cell.staleCheckStatus === "EVAL_ERROR") {
    return typeof cell.evaluatedValue === "string" && cell.evaluatedValue.startsWith("#")
      ? cell.evaluatedValue
      : "#ERROR!";
  }
  const v = cellEffectiveValue(cell);
  if (typeof v === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|ERROR!)$/i.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return undefined;
}

function cellHasRealPercentFmt(cell: XlsxCellModel | undefined): boolean {
  const fmt = cell?.numFmt;
  if (!fmt) return false;
  const cleaned = fmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return cleaned.includes("%");
}

function inferCurrencyFromText(text: string): string | undefined {
  const t = text;
  if (/\bEUR\b|€|\beuros?\b/i.test(t)) return "EUR";
  if (/\bGBP\b|£|\bpounds?\s+sterling\b/i.test(t)) return "GBP";
  if (/\bCHF\b|\bswiss\s+francs?\b/i.test(t)) return "CHF";
  if (/\bHKD\b|(?<![A-Za-z])HK\$/i.test(t)) return "HKD";
  if (/\bSGD\b|(?<![A-Za-z])S\$/i.test(t)) return "SGD";
  if (/\bBRL\b|(?<![A-Za-z])R\$/i.test(t)) return "BRL";
  if (/\bCAD\b|(?<![A-Za-z])C\$/i.test(t)) return "CAD";
  if (/\bAUD\b|(?<![A-Za-z])A\$/i.test(t)) return "AUD";
  if (/\bJPY\b|¥|\byen\b/i.test(t)) return "JPY";
  if (/\bCNY\b|\bRMB\b|CN¥/i.test(t)) return "CNY";
  if (/\bINR\b|₹/i.test(t)) return "INR";
  if (/\bKRW\b|₩/i.test(t)) return "KRW";
  if (/\bSEK\b/i.test(t)) return "SEK";
  if (/\bNOK\b/i.test(t)) return "NOK";
  if (/\bDKK\b/i.test(t)) return "DKK";
  if (/\bUSD\b|(?<![A-Za-z])US\$|\$|\bdollars?\b/i.test(t)) return "USD";
  return undefined;
}

function inferCurrencyFromNumFmt(fmt: string | undefined): string | undefined {
  if (!fmt) return undefined;
  const bracket = fmt.match(/\[\$([^-\]]+)/);
  if (bracket?.[1]) {
    const sym = bracket[1].trim();
    if (sym === "€" || /^EUR$/i.test(sym)) return "EUR";
    if (sym === "£" || /^GBP$/i.test(sym)) return "GBP";
    if (/^CHF$/i.test(sym)) return "CHF";
    if (/^HK\$|HKD$/i.test(sym)) return "HKD";
    if (/^S\$|SGD$/i.test(sym)) return "SGD";
    if (/^R\$|BRL$/i.test(sym)) return "BRL";
    if (/^C\$|CAD$/i.test(sym)) return "CAD";
    if (/^A\$|AUD$/i.test(sym)) return "AUD";
    if (sym === "¥" || /^JPY$/i.test(sym)) return "JPY";
    if (sym === "$" || /^US\$|USD$/i.test(sym)) return "USD";
  }
  const unquoted = fmt.replace(/"[^"]*"/g, "");
  if (unquoted.includes("€")) return "EUR";
  if (unquoted.includes("£")) return "GBP";
  if (unquoted.includes("¥")) return "JPY";
  if (unquoted.includes("$")) return "USD";
  return undefined;
}

function resolveCellCurrency(cellCcy?: string, rowLabelCcy?: string, sectionCcy?: string): string {
  if (cellCcy) return cellCcy;
  if (rowLabelCcy) return rowLabelCcy;
  return sectionCcy ?? "USD";
}

interface ParsedCellNum {
  value?: number;
  hadPercentSign?: boolean;
  hadBps?: boolean;
  hadMultipleX?: boolean;
  hadPerMillion?: boolean;
  hadCents?: boolean;
  inlineScale?: number;
  currency?: string;
  isZeroDash?: boolean;
}

function parseNumericWithCurrency(cell: XlsxCellModel | undefined, isEuLocale: boolean): ParsedCellNum {
  const v = cellEffectiveValue(cell);
  const fmtCcy = inferCurrencyFromNumFmt(cell?.numFmt);
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, currency: fmtCcy };
  }
  if (typeof v === "string") {
    let s = v.trim();
    if (!s || /^[-–—]+$/.test(s) || /^n\/?a$/i.test(s) || /^n\/?m$/i.test(s)) {
      return /^[-–—]$/.test(s) ? { value: 0, isZeroDash: true, currency: fmtCcy } : {};
    }
    const strCcy = inferCurrencyFromText(s) ?? fmtCcy;
    let neg = false;
    if (s.startsWith("(") && s.endsWith(")")) {
      neg = true;
      s = s.slice(1, -1).trim();
    }
    let hadPercentSign = false;
    if (s.endsWith("%")) {
      hadPercentSign = true;
      s = s.slice(0, -1).trim();
    }
    let hadBps = false;
    if (/\bbps$/i.test(s) || /\bbasis\s+points?$/i.test(s)) {
      hadBps = true;
      s = s.replace(/\s*(?:bps|basis\s+points?)$/i, "").trim();
    }
    let hadMultipleX = false;
    if (/x$/i.test(s) && !/[a-z]x$/i.test(s)) {
      hadMultipleX = true;
      s = s.slice(0, -1).trim();
    }
    // RT90-10 & RT90-11: Strip per-million ("/M", "/MM", "per million") and per-contract/cents suffixes cleanly!
    let hadPerMillion = false;
    if (/(?:\/\s*(?:MM|M|Mn)|\bper\s+million)$/i.test(s)) {
      hadPerMillion = true;
      s = s.replace(/\s*(?:\/\s*(?:MM|M|Mn)|\bper\s+million)$/i, "").trim();
    }
    let hadCents = false;
    if (/(?:¢|cents?(?:\s*\/\s*contract)?|pence|p\s*\/\s*contract|c\s*\/\s*contract)$/i.test(s)) {
      hadCents = true;
      s = s.replace(/\s*(?:¢|cents?(?:\s*\/\s*contract)?|pence|p\s*\/\s*contract|c\s*\/\s*contract)$/i, "").trim();
    }
    let inlineScale: number | undefined;
    if (!hadPercentSign && !hadBps && !hadMultipleX && !hadPerMillion && !hadCents) {
      const mScale = s.match(/([0-9.,\s]+)\s*(T|Tn|B|Bn|M|MM|Mn|K)$/i);
      if (mScale) {
        const suf = mScale[2]!.toUpperCase();
        if (suf === "T" || suf === "TN") inlineScale = 1e12;
        else if (suf === "B" || suf === "BN") inlineScale = 1e9;
        else if (suf === "M" || suf === "MM" || suf === "MN") inlineScale = 1e6;
        else if (suf === "K") inlineScale = 1e3;
        s = s.slice(0, s.length - mScale[2]!.length).trim();
      }
    }
    s = s
      .replace(/^(?:(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR|[$€£¥₹₩])\s*/i, "")
      .replace(/\s*(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR|[$€£¥₹₩])$/i, "")
      .trim();
    if (/^[-−]/.test(s)) {
      neg = !neg;
      s = s.slice(1).trim();
    }
    s = s.replace(/[\s'\u00A0]/g, "");
    if (/^\d{1,3}(?:\.\d{3})+(?:,\d+)?$/.test(s)) {
      s = s.replace(/\./g, "").replace(",", ".");
    } else if (hadPercentSign && /^\d+,\d{1,4}$/.test(s)) {
      s = s.replace(",", ".");
    } else if (/^[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+)?$/.test(s)) {
      s = s.replace(/,/g, "");
    } else if (isEuLocale && /^\d+,\d+$/.test(s)) {
      s = s.replace(",", ".");
    } else if (isEuLocale && /^\d{1,3}\.\d{3}$/.test(s)) {
      s = s.replace(".", "");
    } else if (/^\d+,\d{1,2}$/.test(s) || /^0,\d+$/.test(s)) {
      s = s.replace(",", ".");
    } else {
      s = s.replace(/,/g, "");
    }
    if (/^[+-]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(s)) {
      const n = Number(s);
      if (Number.isFinite(n)) {
        return {
          value: neg ? -n : n,
          hadPercentSign,
          hadBps,
          hadMultipleX,
          hadPerMillion,
          hadCents,
          inlineScale,
          currency: strCcy,
        };
      }
    }
  }
  return {};
}

function inferMoneyScaleFromText(text: string): number | undefined {
  const t = text;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)?(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:trillions?|tn|T)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?trillions?\\b|\\(\\s*(?:in\\s+)?(?:trillions?|tn)\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD|SGD|BRL)\\s*(?:trillions?|tn|T)\\b`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:billions?|bn|B)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?billions?\\b|\\(\\s*(?:in\\s+)?(?:billions?|bn)\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD|SGD|BRL)\\s*(?:billions?|bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:millions?|mm|mn|M)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?millions?\\b|\\(\\s*(?:in\\s+)?(?:millions?|mm|mn)\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD|SGD|BRL)\\s*(?:millions?|mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:thousands?|'?000s?|K)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:thousands?|'?000s?)\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD|SGD|BRL)\\s*(?:thousands?|K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferCountScaleFromText(label: string): number {
  if (/\(\s*(?:in\s+)?(?:billions?(?:\s+of)?(?:\s*(?:contracts?|shares?|lots?|trades?|issuers?|companies))?|B(?:\s*(?:contracts?|shares?))?|bn)\s*\)|\bin\s+billions?\b/i.test(label)) return 1e9;
  if (/\(\s*(?:in\s+)?(?:millions?(?:\s+of)?(?:\s*(?:contracts?|shares?|lots?|trades?|issuers?|companies))?|M(?:\s*(?:contracts?|shares?))?|MM|Mn)\s*\)|\bin\s+millions?\b/i.test(label)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?(?:\s+of)?(?:\s*(?:contracts?|shares?|lots?|trades?|issuers?|companies))?|K(?:\s*(?:contracts?|shares?))?|'?000s?(?:\s*(?:contracts?|shares?))?)\s*\)|\bin\s+thousands?\b/i.test(label)) return 1e3;
  return 1;
}

interface PeriodKindInfo {
  kind: "FY" | "LTM" | "Q" | "H" | "YTD" | "OTHER";
  year: number;
  sub: number;
  months: number;
  weeks?: number;
}

function parseExplicitDateParts(label: string): { y: number; m: number; d: number; ms: number } | null {
  const s = label.trim();
  const iso = s.match(/\b((?:19|20)\d{2})-(\d{1,2})-(\d{1,2})\b/);
  if (iso) {
    const y = Number(iso[1]);
    const m = Number(iso[2]);
    const d = Number(iso[3]);
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      const dt = new Date(Date.UTC(y, m - 1, d));
      if (dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d) return { y, m, d, ms: dt.getTime() };
    }
  }
  const monMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
  };
  const mdy = s.match(/\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+((?:19|20)\d{2})\b/i);
  if (mdy) {
    const m = monMap[mdy[1]!.toLowerCase().slice(0, 3)]!;
    const d = Number(mdy[2]);
    const y = Number(mdy[3]);
    const dt = new Date(Date.UTC(y, m - 1, d));
    if (dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d) return { y, m, d, ms: dt.getTime() };
  }
  return null;
}

function parsePeriodInfo(label: string): PeriodKindInfo {
  const s = label.trim();
  const wkMatch = s.match(/\(\s*(5[23])[- ]?(?:weeks?|wks?)\s*\)|\b(5[23])[- ]?(?:weeks?|wks?)\b/i);
  const weeks = wkMatch ? Number(wkMatch[1] ?? wkMatch[2]) : undefined;
  const q1 =
    s.match(/\bQ([1-4])\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?\b/i) ??
    s.match(/\b([1-4])Q\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?\b/i) ??
    s.match(/\b(?:FY\s*)?(\d{2,4})\s*[-/ ]?\s*Q([1-4])[AEFP]?\b/i);
  if (q1) {
    const isQFirst = /^(?:Q[1-4]|[1-4]Q)/i.test(q1[0]);
    const q = Number(isQFirst ? q1[1] : q1[2]);
    const yRaw = Number(isQFirst ? q1[2] : q1[1]);
    return { kind: "Q", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: q, months: 3 };
  }
  const hFirst = s.match(/\b(?:([12])H|H([12]))\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?\b/i);
  if (hFirst) {
    const h = Number(hFirst[1] ?? hFirst[2]);
    const yRaw = Number(hFirst[3]);
    return { kind: "H", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: h, months: 6 };
  }
  const hSecond = s.match(/\b(?:FY\s*)?(\d{2,4})\s*[-/ ]?\s*(?:([12])H|H([12]))[AEFP]?\b/i);
  if (hSecond) {
    const yRaw = Number(hSecond[1]);
    const h = Number(hSecond[2] ?? hSecond[3]);
    return { kind: "H", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: h, months: 6 };
  }
  const mNum = s.match(/\b(3|6|9|12)M\s*['’]?(\d{2,4})[AEFP]?\b/i);
  if (mNum) {
    const m = Number(mNum[1]);
    const yRaw = Number(mNum[2]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    if (m === 12) return { kind: "FY", year, sub: 0, months: 12, weeks };
    return { kind: m === 3 ? "Q" : m === 6 ? "H" : "YTD", year, sub: m === 3 ? 1 : m === 6 ? 1 : 3, months: m };
  }
  const ytd = s.match(/\bYTD\s*['’]?(\d{2,4})[AEFP]?\b/i);
  if (ytd) {
    const yRaw = Number(ytd[1]);
    return { kind: "YTD", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: 0, months: 0 };
  }
  const ltm = s.match(/\b(?:LTM|TTM)\s*['’]?(\d{2,4})[AEFP]?\b/i);
  if (ltm) {
    const yRaw = Number(ltm[1]);
    return { kind: "LTM", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: 0, months: 12, weeks };
  }
  const fySlashFull = s.match(/\b(?:FY\s*)?((?:19|20)\d{2})\/(\d{2})\b/i);
  if (fySlashFull) {
    const yStart = Number(fySlashFull[1]);
    const century = Math.floor(yStart / 100) * 100;
    const endTwo = Number(fySlashFull[2]);
    const yEnd = endTwo < yStart % 100 ? century + 100 + endTwo : century + endTwo;
    return { kind: "FY", year: yEnd, sub: 0, months: 12, weeks };
  }
  const fySlash = s.match(/\bFY\s*['’]?(\d{2})\/(\d{2})\b/i);
  if (fySlash) return { kind: "FY", year: 2000 + Number(fySlash[2]), sub: 0, months: 12, weeks };
  const fy = s.match(/\b(?:FY|CY)\s*['’]?(\d{2,4})[AEFP]?\b/i) ?? s.match(/\b((?:19|20)\d{2})[AEFP]?\b/);
  if (fy) {
    const yRaw = Number(fy[1]);
    return { kind: "FY", year: yRaw < 100 ? 2000 + yRaw : yRaw, sub: 0, months: 12, weeks };
  }
  return { kind: "OTHER", year: 0, sub: 0, months: 12, weeks };
}

function periodChronoKey(label: string, fallbackCol: number): number {
  const dp = parseExplicitDateParts(label);
  if (dp) return dp.y * 10000 + dp.m * 100 + dp.d;
  const info = parsePeriodInfo(label);
  if (info.year > 0) {
    const subRank = info.kind === "Q" ? info.sub * 300 : info.kind === "H" ? info.sub * 600 : info.kind === "YTD" ? 950 : 1299;
    return info.year * 10000 + subRank;
  }
  return fallbackCol;
}

function isPeriodHeader(text: string): boolean {
  const t = text.trim();
  if (!t || t.length > 65) return false;
  if (/\b(?:note|metric|item|line|description|account|category|total|variance|change|diff|delta|yoy|qoq|bps)\b/i.test(t)) return false;
  const tBase = t
    .replace(/\s*\(\s*(?:audited|unaudited|actual|actuals|est\.?|estimated|restated|preliminary|pro\s+forma|5[23][- ]?(?:weeks?|wks?))\s*\)\s*$/i, "")
    .trim();
  if (/^(?:FY|CY|LTM|TTM|3M|6M|9M|12M|YTD)\s*['’]?\d{2,4}(?:\/\d{2})?[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:Q[1-4]|[1-4]Q|[12]H|H[12])\s*['’]?(?:FY\s*)?\d{2,4}[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:19|20)\d{2}(?:\/\d{2})?[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[- ]['’]?\d{2,4}$/i.test(tBase)) return true;
  if (/^(?:FY|CY)?\s*\d{2,4}\s*[-/ ]?\s*(?:Q[1-4]|[12]H|H[12])[AEFP]?$/i.test(tBase)) return true;
  if (/^(?:(?:fiscal\s+)?year|three\s+months|six\s+months|nine\s+months|twelve\s+months|quarter|5[23][- ]?(?:weeks?|wks?))\s+ended\b/i.test(tBase)) return true;
  const strippedDate = tBase.replace(/^(?:as\s+(?:of|at)\s+|ended\s+)/i, "").trim();
  if (/^(?:(?:19|20)\d{2}-\d{1,2}-\d{1,2}|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+\d{1,2},?\s+(?:19|20)\d{2})$/i.test(strippedDate)) {
    return parseExplicitDateParts(strippedDate) !== null;
  }
  return false;
}

type ExchKey =
  | "ADV_CONTRACTS"
  | "NOTIONAL_ADV"
  | "TRADING_DAYS"
  | "TOTAL_CONTRACTS"
  | "RPC"
  | "NOTIONAL_VOLUME"
  | "CAPTURE_YIELD_BPS"
  | "CLEARING_TXN_REV"
  | "MARKET_DATA_REV"
  | "LISTINGS_REV"
  | "MARKET_TECH_REV"
  | "OTHER_REV"
  | "GROSS_REVENUE"
  | "TXN_BASED_EXP"
  | "NET_REVENUE"
  | "NON_TXN_MIX_PCT"
  | "BEG_LISTED_COS"
  | "NEW_LISTINGS"
  | "DELISTINGS"
  | "END_LISTED_COS"
  | "BEG_OPEN_INTEREST"
  | "END_OPEN_INTEREST"
  | "COMP_EXPENSE"
  | "TECH_COMM_EXPENSE"
  | "DA_EXPENSE"
  | "SBC_EXPENSE"
  | "OTHER_OPEX"
  | "TOTAL_OPEX"
  | "EBIT"
  | "EBIT_MARGIN_PCT"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "ADJ_NET_INCOME"
  | "OCF"
  | "CAPEX"
  | "FCF"
  | "FCF_MARGIN_PCT"
  | "FCF_CONVERSION_PCT"
  | "TOTAL_DEBT"
  | "CASH_EQUIV"
  | "NET_DEBT"
  | "NET_LEVERAGE_X"
  | "CLEARING_MARGIN_DEPOSITS"
  | "GUARANTY_FUND"
  | "TOTAL_SAFEGUARD_POOL";

interface ClassifiedExchRow {
  key: ExchKey;
  priority: number;
  additive?: boolean;
}

function classifyExchRow(rawLabel: string): ClassifiedExchRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 165) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|delta\s+vs|variance|intercompany|eliminations?)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b/i.test(l);
  const hasBpsMarker = /\(\s*bps\s*\)|\bbps\b|\bbasis\s+points?\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isConsolidated = /\bconsolidated\b/i.test(l);
  const isNonGaap = /\b(?:pro\s+forma|illustrative)\b/i.test(l);
  const prio = isNonGaap ? 1 : isTotal ? 3 : 2;
  const hasMoneyScaleMarker = new RegExp(
    `\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])\\b|\\b(?:(?:amounts?|dollars?|euros?)\\s+in\\s+(?:${CCY_TOK}\\s*)?|in\\s+${CCY_TOK}\\s*)(?:trillions?|millions?|billions?|thousands?)\\b`,
    "i",
  ).test(l);
  const hasLargeMoneyScaleMarker = new RegExp(
    `\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:trillions?|billions?|millions?|tn|bn|mm|mn|[TBM])\\b|\\b(?:(?:amounts?|dollars?|euros?)\\s+in\\s+(?:${CCY_TOK}\\s*)?|in\\s+${CCY_TOK}\\s*)(?:trillions?|millions?|billions?)\\b`,
    "i",
  ).test(l);
  const isGrowthOrChange = /\b(?:growth|change|yoy|qoq)\b/i.test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR),?\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|(?:dollars?|euros?)\s+in\s+(?:trillions?|billions?|millions?|thousands?)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)(?:\s+of\s+(?:contracts?|shares?|issuers?|companies))?|trillions?|billions?|millions?|thousands?|tn|bn|'?000s?|actuals?|exact|unscaled|gaap|non[- ]gaap|%|bps|basis\s+points?|x|contracts?|shares?|days?|issuers?|companies|\$\/contract|\$\/M|M|MM|Mn|B|T|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();
  const isMemoOrSubItem = /\b(?:of\s+which|including|incl\.?|memo)\b/i.test(lClean);
  const isSegmentOrNonOp =
    /\b(?:segment|division|unit|non[- ]operating|other\s+operating\s+income|noncontrolling|minority|attributable\s+to\s+noncontrolling)\b/i.test(lClean) ||
    /^(?:derivatives|equities|options|fixed\s+income|capital\s+access|financial\s+technology|exchanges|mortgage\s+technology)\s+(?:segment\s+)?(?:total\s+)?(?:revenues?|operating\s+income|ebit\b|ebitda\b)/i.test(lClean);

  // 1. Ratios, Yields, RPC & Margins
  if (
    (
      /(?:^|[\s(])(?:(?:non[- ]?transaction(?:al)?|recurring|market\s+data\s+(?:and|&)\s+tech(?:nology)?)\s+(?:revenue\s+)?(?:mix|share|%))(?=$|[\s,;:])/i.test(lClean) ||
      (hasPctMarker && /\b(?:non[- ]?transaction(?:al)?|recurring)\s+revenues?\b/i.test(lClean))
    ) &&
    !hasMoneyScaleMarker &&
    !isGrowthOrChange
  ) {
    return { key: "NON_TXN_MIX_PCT", priority: prio };
  }
  if (/\b(?:(?:average\s+)?rate\s+per\s+contract|\brpc\b|fee\s+per\s+contract|revenue\s+per\s+contract)\b/i.test(lClean) && !hasPctMarker && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "RPC", priority: prio };
  }
  if (/\b(?:(?:net\s+)?(?:capture\s+rate|capture\s+yield|fee\s+capture|execution\s+(?:fee\s+)?yield|trading\s+fee\s+yield|variable\s+transaction\s+fee\s+per\s+million|\bfpm\b))\b/i.test(lClean) && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "CAPTURE_YIELD_BPS", priority: prio };
  }
  if (/\b(?:(?:adjusted\s+|adj\.?\s+)?(?:operating|ebit)\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    const isAdj = /\b(?:adjusted|adj\.?|non[- ]gaap)\b/i.test(l);
    return { key: "EBIT_MARGIN_PCT", priority: isNonGaap || isAdj ? 1 : prio };
  }
  if (/\b(?:(?:adjusted\s+|adj\.?\s+)?ebitda\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "ADJ_EBITDA_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:(?:fcf|free\s+cash\s+flow)\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "FCF_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:(?:fcf|free\s+cash\s+flow)\s+conversion(?:\s+rate)?)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "FCF_CONVERSION_PCT", priority: prio };
  }
  if (/\b(?:net\s+(?:debt\s*(?:\/|to)\s*(?:adj\.?\s*)?ebitda|leverage(?:\s+ratio)?))\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "NET_LEVERAGE_X", priority: prio };
  }

  // 2. Market Volume Drivers (ADV, Notional ADV, Trading Days, Total Contracts, Notional Volume, Open Interest, Listed Companies)
  const isNotVolMetric = /\b(?:revenues?|sales?|fees?|income|costs?|expenses?|yield|bps|rate|margin|rpc\b)\b/i.test(lClean);
  if (!isNotVolMetric && !hasPctMarker && !hasBpsMarker && !isGrowthOrChange) {
    if (/\b(?:(?:total\s+|consolidated\s+|notional\s+)?(?:average\s+daily\s+volume|avg\.?\s+daily\s+volume|\badv\b)(?:\s+contracts?)?)\b/i.test(lClean)) {
      // RT90-10: Route currency/money-scaled ADV (Tradeweb/MarketAxess "$B"/"$M"/"$T" notional ADV) to NOTIONAL_ADV!
      const isMoneyAdv = hasMoneyScaleMarker || /\bnotional\b/i.test(lClean) || Boolean(inferCurrencyFromText(l));
      return { key: isMoneyAdv ? "NOTIONAL_ADV" : "ADV_CONTRACTS", priority: prio };
    }
    if (/\b(?:trading\s+days?|business\s+days?|settlement\s+days?)\b/i.test(lClean) && !hasMoneyScaleMarker) {
      return { key: "TRADING_DAYS", priority: prio };
    }
    if (/\b(?:total\s+(?:contracts?(?:\s+traded)?|derivatives?\s+volume|cleared\s+contracts?|options?\s+(?:and|&)\s+futures?\s+volume)|contracts?\s+traded)\b/i.test(lClean) && !hasMoneyScaleMarker) {
      return { key: "TOTAL_CONTRACTS", priority: prio };
    }
    if (/\b(?:(?:total\s+)?(?:notional|cash\s+equities?|fixed\s+income|credit|bond|treasury|fx)\s+(?:trading\s+)?volume|notional\s+value\s+traded|order\s+book\s+turnover|total\s+notional\s+traded)\b/i.test(lClean)) {
      return { key: "NOTIONAL_VOLUME", priority: prio };
    }
    if (/\b(?:beginning|opening|beg\.?)\s+open\s+interest\b/i.test(lClean) && !hasMoneyScaleMarker) {
      return { key: "BEG_OPEN_INTEREST", priority: prio };
    }
    if (/\b(?:(?:ending|end\.?|period[- ]end)\s+open\s+interest|^open\s+interest$)\b/i.test(lClean) && !hasMoneyScaleMarker) {
      return { key: "END_OPEN_INTEREST", priority: prio };
    }
    if (/\b(?:beginning|opening|beg\.?)\s+(?:listed\s+(?:companies|issuers|entities)|listings?)\b/i.test(lClean) && !hasMoneyScaleMarker) {
      return { key: "BEG_LISTED_COS", priority: prio };
    }
    if (/\b(?:new\s+(?:listings?|ipos?(?:\s+and\s+listings?)?)|listed\s+company\s+additions?)\b/i.test(lClean) && !hasMoneyScaleMarker) {
      return { key: "NEW_LISTINGS", priority: prio };
    }
    if (/\b(?:delistings?|delisted\s+(?:companies|issuers)|removed\s+listings?)\b/i.test(lClean) && !hasMoneyScaleMarker) {
      return { key: "DELISTINGS", priority: prio };
    }
    if (/\b(?:(?:ending|end\.?|total)\s+listed\s+(?:companies|issuers|entities)|listed\s+company\s+count)\b/i.test(lClean) && !hasMoneyScaleMarker) {
      return { key: "END_LISTED_COS", priority: prio };
    }
  }

  // 3. Clearinghouse (CCP) Safeguard / Margin Deposits (BEFORE corporate Cash so member deposits NEVER hijack corporate Cash!)
  if (!hasPctMarker && !hasBpsMarker && !isGrowthOrChange) {
    // RT90-08: Support CME exact caption "Cash performance bonds and guaranty fund contributions" without requiring leading "total"!
    if (
      /\b(?:(?:total\s+)?(?:clearing\s+)?(?:safeguard\s+pool|clearing\s+member\s+deposits?\s+(?:and|&)\s+guaranty\s+funds?|(?:cash\s+)?performance\s+bonds?\s+(?:and|&)\s+(?:guaranty|default)\s+funds?(?:\s+contributions?)?)|clearinghouse\s+safeguard\s+pool)\b/i.test(lClean)
    ) {
      return { key: "TOTAL_SAFEGUARD_POOL", priority: prio };
    }
    if (/\b(?:(?:clearing\s+member\s+)?(?:cash\s+)?(?:performance\s+bonds?|margin\s+deposits?|initial\s+margin\s+deposits?|collateral\s+deposits?)|cash\s+collateral\s+(?:from|held\s+for)\s+clearing\s+members?)\b/i.test(lClean)) {
      return { key: "CLEARING_MARGIN_DEPOSITS", priority: prio };
    }
    if (/\b(?:(?:clearing\s+)?(?:guaranty|default)\s+fund(?:\s+(?:contributions?|deposits?|pool))?)\b/i.test(lClean)) {
      return { key: "GUARANTY_FUND", priority: prio };
    }
  }

  // 4. Net Revenue (BEFORE TXN_BASED_EXP & isNonRevGuard so Nasdaq/ICE/Cboe "Revenues, less transaction-based expenses" / "Revenues less cost of revenues" NEVER get hijacked!)
  if (
    !isSegmentOrNonOp &&
    !isMemoOrSubItem &&
    !hasPctMarker &&
    !hasBpsMarker &&
    !isGrowthOrChange &&
    /\b(?:(?:total\s+|consolidated\s+)?(?:net\s+revenues?|revenues?,?\s+less\s+(?:transaction[- ]based\s+expenses?|cost\s+of\s+revenues?))|revenues?,?\s+net\s+of\s+transaction(?:[- ]based\s+expenses?)?)\b/i.test(lClean)
  ) {
    return { key: "NET_REVENUE", priority: isNonGaap ? 1 : isConsolidated ? 4 : isTotal ? 3 : prio };
  }

  // 5. Transaction-Based Expenses (Liquidity Payments/Rebates, Section 31 Fees, Brokerage/Clearance/Exchange Fees, Routing & Clearing) — BEFORE Gross Revenue!
  if (
    !isMemoOrSubItem &&
    !/\brevenues?,?\s+(?:less|net\s+of)\b/i.test(lClean) &&
    /\b(?:transaction[- ]based\s+(?:expenses?|costs?)|liquidity\s+(?:payments?|rebates?)|section\s+31\s+fees?|brokerage,?\s+clearance\s+(?:and|&)\s+exchange\s+fees?|routing\s+(?:and|&)\s+clearing(?:\s+(?:costs?|expenses?|fees?))?|volume\s+rebates?\s+(?:and|&)\s+fees?|cost\s+of\s+revenues?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !isGrowthOrChange
  ) {
    return { key: "TXN_BASED_EXP", priority: prio, additive: !isTotal };
  }

  // 6. Gross Revenue & Revenue Streams (with RT90-07 & RT90-09 exact 10-K/20-F labels)
  const isNonRevGuard = /\b(?:cost\s+of|profit|margin|operating\s+income|net\s+income|pre[- ]?tax\s+income|ebit|ebitda|expense|mix|share|per\s+contract|rpc\b|yield|volume|days?\b|open\s+interest|safeguard|guaranty|performance\s+bonds?)\b/i.test(lClean);
  if (!isNonRevGuard && !hasPctMarker && !hasBpsMarker && !isGrowthOrChange) {
    if (
      !isSegmentOrNonOp &&
      !isMemoOrSubItem &&
      /\b(?:total\s+(?:consolidated\s+)?(?:gross\s+|operating\s+)?revenues?|consolidated\s+(?:gross\s+|operating\s+)?revenues?|^(?:gross\s+|operating\s+)?revenues?$)\b/i.test(lClean) &&
      !/\b(?:clearing|transaction|market\s+data|listings?|issuer|technology|other|net\s+revenues?|regulatory)\b/i.test(l)
    ) {
      return { key: "GROSS_REVENUE", priority: isNonGaap ? 1 : isConsolidated ? 4 : isTotal ? 3 : prio };
    }
    if (!isMemoOrSubItem && /\b(?:(?:clearing\s+(?:and|&)\s+(?:transaction|settlement)|transaction\s+(?:and|&)\s+clearing|trading\s+(?:and|&)\s+clearing|execution\s+(?:and|&)\s+clearing|transaction|trading|execution)\s+(?:fees?|revenues?))\b/i.test(lClean)) {
      return { key: "CLEARING_TXN_REV", priority: prio, additive: !isTotal };
    }
    if (
      !isMemoOrSubItem &&
      /\b(?:(?:market\s+data(?:\s+(?:and|&)\s+(?:information(?:\s+services?)?|analytics|indices?|connectivity))?|data\s+(?:and|&)\s+(?:analytics|indices?|feeds?)|information\s+services?)(?:\s+(?:fees?|revenues?))?|fixed\s+income\s+(?:and|&)\s+data\s+services?(?:\s+(?:fees?|revenues?))?)\b/i.test(lClean) &&
      !/\b(?:costs?|expenses?)\b/i.test(lClean)
    ) {
      return { key: "MARKET_DATA_REV", priority: prio, additive: !isTotal };
    }
    if (!isMemoOrSubItem && /\b(?:(?:listings?|listing\s+(?:and|&)\s+issuer\s+services?|corporate\s+services?|issuer\s+services?)\s+(?:fees?|revenues?))\b/i.test(lClean)) {
      return { key: "LISTINGS_REV", priority: prio, additive: !isTotal };
    }
    if (!isMemoOrSubItem && /\b(?:(?:market\s+technology|financial\s+technology|access\s+(?:and|&)\s+capacity|connectivity|co[- ]location|software\s+(?:and|&)\s+workflow)\s+(?:fees?|revenues?))\b/i.test(lClean)) {
      return { key: "MARKET_TECH_REV", priority: prio, additive: !isTotal };
    }
    if (
      !isMemoOrSubItem &&
      !/\blicensing\b.*\bfee\s+agreements?\b/i.test(lClean) &&
      /\b(?:other\s+(?:operating\s+|market\s+)?(?:revenues?|fees?)|regulatory\s+fees?)\b/i.test(lClean)
    ) {
      return { key: "OTHER_REV", priority: prio, additive: !isTotal };
    }
  }

  // 7. Operating Expenses, EBIT, Adj. EBITDA, Adj. Net Income, Cash Flow & Corporate Net Debt
  if (!isSegmentOrNonOp && /\b(?:(?:total\s+|consolidated\s+)?operating\s+(?:expenses?|costs?))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:other\s+operating)\b/i.test(lClean)) {
    return { key: "TOTAL_OPEX", priority: isNonGaap ? 1 : isConsolidated ? 4 : isTotal ? 3 : prio };
  }
  if (!isMemoOrSubItem && /\b(?:compensation\s+(?:and|&)\s+benefits?|employee\s+compensation|salaries\s+(?:and|&)\s+benefits?|personnel\s+expenses?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "COMP_EXPENSE", priority: prio, additive: !isTotal };
  }
  if (!isMemoOrSubItem && /\b(?:technology\s+(?:and|&)\s+(?:communications?|infrastructure)|communications?\s+(?:and|&)\s+data\s+processing|technology\s+(?:expenses?|costs?)|computer\s+operations)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "TECH_COMM_EXPENSE", priority: prio, additive: !isTotal };
  }
  if (!isMemoOrSubItem && /\b(?:depreciation(?:\s+(?:and|&)\s+amortization)?|\bd&a\b|amortization\s+of\s+(?:acquired\s+)?intangible(?:\s+assets?)?s?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:accumulated|ebitda)\b/i.test(l)) {
    return { key: "DA_EXPENSE", priority: prio, additive: !isTotal };
  }
  if (/\b(?:(?:stock|share)[- ]based\s+compensation|\bsbc\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "SBC_EXPENSE", priority: prio };
  }
  if (!isMemoOrSubItem && /\b(?:other\s+operating\s+(?:expenses?|costs?|charges?)|professional\s+(?:and|&)\s+outside\s+services|occupancy\s+(?:and|&)\s+(?:building|equipment)|general\s+(?:and|&)\s+administrative|sg&a|licensing\s+(?:and|&)\s+other\s+fee\s+agreements?|restructuring)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "OTHER_OPEX", priority: prio, additive: !isTotal };
  }
  if (!isSegmentOrNonOp && /\b(?:(?:consolidated\s+|adjusted\s+|adj\.?\s+)?(?:operating\s+(?:income|profit)|income\s+from\s+operations)|\bebit\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|cash\s+flow|activities|ebitda|non[- ]operating)\b/i.test(l)) {
    const isAdj = /\b(?:adjusted|adj\.?|non[- ]gaap)\b/i.test(l);
    return { key: "EBIT", priority: isNonGaap || isAdj ? 1 : isConsolidated ? 4 : prio };
  }
  if (!isSegmentOrNonOp && /\b(?:(?:adjusted|adj\.?|consolidated|total)?\s*ebitda)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|leverage|debt|multiple|ratio)\b/i.test(l)) {
    const isAdj = /\b(?:adjusted|adj\.?)\b/i.test(lClean);
    return { key: "ADJ_EBITDA", priority: isNonGaap ? 1 : isAdj ? 3 : prio };
  }
  if (!isSegmentOrNonOp && /\b(?:(?:adjusted|adj\.?)\s+net\s+income|net\s+income)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|per\s+share|eps|noncontrolling|minority)\b/i.test(l)) {
    const isAdj = /\b(?:adjusted|adj\.?)\b/i.test(lClean);
    return { key: "ADJ_NET_INCOME", priority: isAdj ? 3 : 2 };
  }
  if (/\b(?:operating\s+cash\s+flow|(?:net\s+)?cash\s+(?:provided\s+by|generated\s+(?:by|from)|from)\s+(?:operating\s+activities|operations)|\bocf\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "OCF", priority: prio };
  }
  if (!isMemoOrSubItem && /\b(?:capital\s+(?:expenditures?|spending)|purchases\s+of\s+property,?\s+(?:plant\s+)?and\s+equipment|(?:additions\s+to\s+)?capitalized\s+software(?:\s+development)?(?:\s+costs?)?|\bcapex\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:intensity|%)\b/i.test(l)) {
    return { key: "CAPEX", priority: prio, additive: !isTotal };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|conversion|yield)\b/i.test(l)) {
    const isAdjFcf = /\b(?:adjusted|adj\.?|non[- ]gaap)\b/i.test(l);
    return { key: "FCF", priority: isNonGaap || isAdjFcf ? 1 : prio };
  }
  if (/\b(?:net\s+debt)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:ebitda|leverage|ratio)\b/i.test(l)) {
    return { key: "NET_DEBT", priority: prio };
  }
  if (
    /\b(?:(?:total|gross|corporate)\s+(?:debt|borrowings))\b/i.test(lClean) &&
    !hasPctMarker &&
    !isGrowthOrChange &&
    !/\b(?:ebitda|leverage|service|issuance\s+of|repayment|net\s+debt)\b/i.test(l) &&
    (!/\bnet\b/i.test(l) || /\bnet\s+of\s+(?:unamortized|debt\s+issuance|deferred|discount)/i.test(l))
  ) {
    return { key: "TOTAL_DEBT", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
  }
  if (
    /\b(?:(?:unrestricted\s+|corporate\s+)?cash\s+and\s+cash\s+equivalents?|unrestricted\s+cash|\bcash\b)\b/i.test(lClean) &&
    !hasPctMarker &&
    !isGrowthOrChange &&
    !/\b(?:flow|operating|free|provided|used|paid|restricted|beginning|ending|opening|closing|start\s+of|end\s+of|change\s+in|balance\s+at|taxes?|interest|bonus|dividends?|financing|acquisition|settlement|performance\s+bonds?|guaranty|clearing\s+members?|held\s+for\s+(?:clearing|customers?|clients?|members?)|margin\s+deposits?|collateral|segregated)\b/i.test(l)
  ) {
    return { key: "CASH_EQUIV", priority: prio };
  }

  return null;
}

const PCT_KEYS = new Set<ExchKey>([
  "NON_TXN_MIX_PCT",
  "EBIT_MARGIN_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "FCF_MARGIN_PCT",
  "FCF_CONVERSION_PCT",
]);
const BPS_KEYS = new Set<ExchKey>(["CAPTURE_YIELD_BPS"]);
const MONEY_KEYS = new Set<ExchKey>([
  "NOTIONAL_ADV",
  "NOTIONAL_VOLUME",
  "CLEARING_TXN_REV",
  "MARKET_DATA_REV",
  "LISTINGS_REV",
  "MARKET_TECH_REV",
  "OTHER_REV",
  "GROSS_REVENUE",
  "TXN_BASED_EXP",
  "NET_REVENUE",
  "COMP_EXPENSE",
  "TECH_COMM_EXPENSE",
  "DA_EXPENSE",
  "SBC_EXPENSE",
  "OTHER_OPEX",
  "TOTAL_OPEX",
  "EBIT",
  "ADJ_EBITDA",
  "ADJ_NET_INCOME",
  "OCF",
  "CAPEX",
  "FCF",
  "TOTAL_DEBT",
  "CASH_EQUIV",
  "NET_DEBT",
  "CLEARING_MARGIN_DEPOSITS",
  "GUARANTY_FUND",
  "TOTAL_SAFEGUARD_POOL",
]);
const COUNT_KEYS = new Set<ExchKey>([
  "ADV_CONTRACTS",
  "TOTAL_CONTRACTS",
  "BEG_OPEN_INTEREST",
  "END_OPEN_INTEREST",
  "BEG_LISTED_COS",
  "NEW_LISTINGS",
  "DELISTINGS",
  "END_LISTED_COS",
]);
const SIGNATURE_EXCH_KEYS = new Set<ExchKey>([
  "ADV_CONTRACTS",
  "NOTIONAL_ADV",
  "TOTAL_CONTRACTS",
  "RPC",
  "NOTIONAL_VOLUME",
  "CAPTURE_YIELD_BPS",
  "CLEARING_TXN_REV",
  "TXN_BASED_EXP",
  "BEG_LISTED_COS",
  "END_LISTED_COS",
  "BEG_OPEN_INTEREST",
  "END_OPEN_INTEREST",
  "CLEARING_MARGIN_DEPOSITS",
  "GUARANTY_FUND",
  "TOTAL_SAFEGUARD_POOL",
]);
const CORE_EXCH_KEYS = new Set<ExchKey>([
  ...SIGNATURE_EXCH_KEYS,
  "MARKET_DATA_REV",
  "LISTINGS_REV",
  "MARKET_TECH_REV",
  "NET_REVENUE",
  "NON_TXN_MIX_PCT",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedExchRow;
  sectionMoneyScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonExchangeSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitBanner =
    /\b(?:cme\s+group|intercontinental\s+exchange|\bice\b|nasdaq|ndaq\b|cboe\b|deutsche\s+b[oö]rse|db1\b|london\s+stock\s+exchange|lseg\b|hkex\b|hong\s+kong\s+exchanges|tmx\s+group|euronext|tradeweb|marketaxess|mktx\b|jpx\b|sgx\b|b3\s+s\.a\.|derivatives\s+exchange|stock\s+exchange|clearinghouse|market\s+infrastructure)\b/i.test(
      combined,
    );
  const distinctCoreKeys = new Set(rows.filter((r) => CORE_EXCH_KEYS.has(r.classified.key)).map((r) => r.classified.key));
  // RT90-01/v30: Generic "Cost of revenues" must NOT act as an exchange signature key on ordinary corporate/SaaS 3-statement models!
  const hasSignatureKey = rows.some(
    (r) =>
      SIGNATURE_EXCH_KEYS.has(r.classified.key) &&
      !(r.classified.key === "TXN_BASED_EXP" && /^(?:total\s+)?cost\s+of\s+revenues?\b/i.test(r.label.trim())),
  );
  // RT90-13: Require either a signature exchange key OR explicit exchange banner (reject generic data/software sheets without exchange keys)!
  const hasTrueKey = hasSignatureKey || (hasExplicitBanner && distinctCoreKeys.size >= 1);
  const isHardOtherSector =
    /\b(?:revpar\b|hotel\s+adr\b|available\s+room|\bffo\b|\baffo\b|same[- ]store\s+noi|homes?\s+delivered|optioned\s+lots?|containerboard|mill\s+operating\s+rate|occ\s+fiber|basic\s+lease\s+rents?|flight\s+equipment|prasm\b|rasm\b|casm\b|carloads?\b|time\s+charter\s+equivalent|\btce\b|cet1\b|basel\s*iii|1940\s+act|pik\s+interest|capacity\s+factor|\bcafd\b|\bbess\b|bioreactor|gross[- ]to[- ]net|\bgtn\b|rnpv\b|pue\b|critical\s+it\s+load|crack\s+spread|proved\s+reserves|tvpi\b|moic\b|(?:wireless|mobile|postpaid|prepaid|telecom|broadband)\s+arpu\b|lvmh|herm[eè]s|richemont|kering|lululemon|nike\b|mcdonald'?s|starbucks|chipotle|domino'?s|systemwide\s+sales|average\s+unit\s+volume|\bauv\b|walmart|costco|kroger|cvs\s+health|walgreens|couche[- ]tard|prescriptions?\s+filled|fuel\s+gallons?\s+sold|autonation|lithia|penske|carmax|carvana|autozone|floor\s*plan\s+interest|new\s+vehicle\s+gpu|magic\s+number|cac\s+payback)\b/i.test(
      allDataText,
    ) ||
    (!hasExplicitBanner && !hasSignatureKey && /\badr\s*(?:\(|\/|per\s+room)(?!\s*(?:volume|listing|program|gdr|shares?|fee|revenues?))/i.test(allDataText));
  const isSoftOtherSector =
    !hasExplicitBanner &&
    !hasSignatureKey &&
    /\b(?:s&p\s+global|spgi\b|moody'?s|msci\b|verisk|factset|credit\s+rating\s+agenc|rated\s+debt\s+issuance|index[- ]linked\s+etf\s+aum|annual\s+subscription\s+value|\basv\b|blackrock|management\s+fees?|net\s+inflows?|redemptions?|annual\s+recurring\s+revenue|\barr\b|net\s+dollar\s+retention|billable\s+hours)\b/i.test(
      allDataText,
    );
  if (isHardOtherSector || isSoftOtherSector) return true;
  if (!hasExplicitBanner && !hasTrueKey) return true;
  if (!hasTrueKey && !(hasExplicitBanner && rows.length >= 2)) return true;
  return false;
}

export function runExchangesMarketInfraAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: ExchAuditOptions,
): ExchAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: ExchAuditCheck[] = [];
  const schedule: ExchPeriodSchedule[] = [];

  const userMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const userCcy = opts?.currency ? opts.currency.trim().toUpperCase() : undefined;

  if (!input.xlsxModel) {
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      checks: [],
      schedule: [],
      metrics: { periodCount: 0, primaryCurrency: userCcy ?? "USD" },
      warnings: ["No Excel workbook provided for Financial Exchanges & Market Infrastructure audit."],
    };
  }

  let checkCounter = 0;

  for (const sheet of input.xlsxModel.sheets) {
    if (/^_Crossfoot_/i.test(sheet.name)) continue;

    const maxR = Math.min(sheet.rowCount, 400);
    const maxC = Math.min(sheet.colCount, 40);

    let bannerText = "";
    let headerRow = -1;
    let labelCol = 1;
    let periodCols: Array<{ col: number; label: string }> = [];

    for (let r = 1; r <= Math.min(maxR, 25); r++) {
      const rowTexts: Array<{ col: number; text: string }> = [];
      for (let c = 1; c <= maxC; c++) {
        const txt = getRowString(sheet, r, c);
        if (txt) rowTexts.push({ col: c, text: txt });
      }
      if (rowTexts.length === 0) continue;
      const pMatches = rowTexts.filter((x) => isPeriodHeader(x.text));
      if (pMatches.length >= 1) {
        headerRow = r;
        const firstPCol = pMatches[0]!.col;
        labelCol = firstPCol > 1 ? firstPCol - 1 : 1;
        periodCols = pMatches.map((x) => ({ col: x.col, label: x.text }));
        break;
      }
      bannerText += " " + rowTexts.map((x) => x.text).join(" ");
    }

    if (headerRow < 0 || periodCols.length === 0) continue;

    const bannerScale = inferMoneyScaleFromText(bannerText) ?? 1;
    const sheetCcy = userCcy ?? inferCurrencyFromText(bannerText) ?? inferCurrencyFromText(sheet.name) ?? "USD";

    let sectionScale = bannerScale;
    let sectionCcy = sheetCcy;
    const extractedRows: ExtractedRow[] = [];
    const numericLabels: string[] = [];

    for (let r = headerRow + 1; r <= maxR; r++) {
      let label = getRowString(sheet, r, labelCol);
      if (!label && labelCol > 1) {
        for (let c = 1; c < labelCol; c++) {
          const alt = getRowString(sheet, r, c);
          if (alt) {
            label = alt;
            break;
          }
        }
      }
      if (!label) continue;

      let hasAnyDataCell = false;
      for (const pc of periodCols) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
        if (cellEffectiveValue(cell) !== undefined && cellEffectiveValue(cell) !== null && String(cellEffectiveValue(cell)).trim() !== "") {
          hasAnyDataCell = true;
          break;
        }
      }
      if (!hasAnyDataCell) {
        const sc = inferMoneyScaleFromText(label);
        if (sc !== undefined) sectionScale = sc;
        const cc = inferCurrencyFromText(label);
        if (cc && !userCcy) sectionCcy = cc;
        continue;
      }
      numericLabels.push(label);
      const classified = classifyExchRow(label);
      if (classified) {
        extractedRows.push({
          row: r,
          label,
          classified,
          sectionMoneyScale: sectionScale,
          sectionCcy,
        });
      }
    }

    if (extractedRows.length === 0) continue;
    if (isNonExchangeSheet(sheet.name, bannerText, extractedRows, numericLabels.join(" "))) continue;

    const baseMoneyScale = bannerScale;
    let finalSheetCcy = sheetCcy;
    if (!userCcy && finalSheetCcy === "USD") {
      const ccyVotes = new Map<string, number>();
      for (const er of extractedRows) {
        const rc = inferCurrencyFromText(er.label);
        if (rc) ccyVotes.set(rc, (ccyVotes.get(rc) ?? 0) + 1);
      }
      let bestC = finalSheetCcy;
      let bestN = 0;
      for (const [c, n] of ccyVotes) {
        if (n > bestN) {
          bestN = n;
          bestC = c;
        }
      }
      if (bestN > 0) finalSheetCcy = bestC;
    }

    let hasEuDecimalComma = false;
    for (const er of extractedRows) {
      for (const pc of periodCols) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
        const ev = cellEffectiveValue(cell);
        if (typeof ev === "string" && /\d,\d{1,2}\s*%?$|\d\.\d{3},\d/.test(ev.trim())) {
          hasEuDecimalComma = true;
          break;
        }
      }
      if (hasEuDecimalComma) break;
    }
    const isEuLocale = finalSheetCcy === "EUR" || finalSheetCcy === "CHF" || hasEuDecimalComma;
    const sheetHeaderText = `${sheet.name} ${bannerText}`;
    const isPureDerivOrFiPeer = /\b(?:cme\s+group|cboe\b|tradeweb|marketaxess|mktx\b)\b/i.test(sheetHeaderText);
    const isMultiAssetTechPeer = /\b(?:nasdaq|ndaq\b|lseg\b|london\s+stock\s+exchange|intercontinental\s+exchange|\bice\b|deutsche\s+b[oö]rse|db1\b|tmx\s+group|tradeweb|marketaxess|mktx\b)\b/i.test(sheetHeaderText);

    const keyUsesWholePct = new Map<ExchKey, boolean>();
    for (const pk of PCT_KEYS) {
      let wVotes = 0;
      let dVotes = 0;
      for (const pc of periodCols) {
        for (const er of extractedRows) {
          if (er.classified.key !== pk) continue;
          const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
          if (!cell || cellHasRealPercentFmt(cell)) continue;
          const parsed = parseNumericWithCurrency(cell, false);
          if (parsed.value === undefined || parsed.isZeroDash || parsed.hadPercentSign || parsed.hadBps || parsed.hadMultipleX) continue;
          const av = Math.abs(parsed.value);
          if (av > 1.5 && av <= 250) wVotes += 1;
          else if (av > 0 && av <= 1.5) dVotes += 1;
        }
      }
      keyUsesWholePct.set(pk, wVotes > 0 && wVotes >= dVotes);
    }

    const sortedPeriodCols = [...periodCols].sort(
      (a, b) => periodChronoKey(a.label, a.col) - periodChronoKey(b.label, b.col),
    );
    const prevSeriesEndListed = new Map<string, { value: number; period: string; pInfo: PeriodKindInfo; ref: ExchCellRef }>();
    const prevSeriesEndOi = new Map<string, { value: number; period: string; pInfo: PeriodKindInfo; ref: ExchCellRef }>();
    const isConsecutivePeriod = (prev: PeriodKindInfo, cur: PeriodKindInfo): boolean => {
      if (prev.kind !== cur.kind || prev.year === 0 || cur.year === 0) return false;
      if (cur.kind === "FY") return cur.year === prev.year + 1;
      if (cur.kind === "Q") return cur.year * 4 + cur.sub === prev.year * 4 + prev.sub + 1;
      if (cur.kind === "H") return cur.year * 2 + cur.sub === prev.year * 2 + prev.sub + 1;
      return false;
    };

    for (let pcIdx = 0; pcIdx < sortedPeriodCols.length; pcIdx++) {
      const pc = sortedPeriodCols[pcIdx]!;
      const pInfo = parsePeriodInfo(pc.label);

      interface ValEntry {
        value: number;
        ref: ExchCellRef;
        extraRefs?: ExchCellRef[];
        priority: number;
        scale: number;
        ccy: string;
        additive?: boolean;
      }

      const vals = new Map<ExchKey, ValEntry>();
      const errKeys = new Map<ExchKey, { code: string; ref: ExchCellRef; priority: number }>();
      const additiveCcyMismatches: Array<{ key: ExchKey; refs: ExchCellRef[]; ccys: Set<string> }> = [];
      const additiveSignConflicts = new Map<ExchKey, ExchCellRef[]>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: ExchCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const ec = cellErrorCode(cell);
        if (ec) {
          const prevErr = errKeys.get(er.classified.key);
          if (!prevErr || er.classified.priority > prevErr.priority) {
            errKeys.set(er.classified.key, { code: ec, ref, priority: er.classified.priority });
          }
          continue;
        }
        let key: ExchKey = er.classified.key;
        const useEuForKey =
          isEuLocale &&
          !PCT_KEYS.has(key) &&
          !BPS_KEYS.has(key) &&
          !COUNT_KEYS.has(key) &&
          key !== "RPC" &&
          key !== "TRADING_DAYS" &&
          key !== "NET_LEVERAGE_X";
        const parsed = parseNumericWithCurrency(cell, useEuForKey);
        if (parsed.value === undefined) continue;

        // RT90-10: If an ADV row has an inline currency symbol (e.g. "$2.18T"), route it to NOTIONAL_ADV instead of contract counts!
        if (key === "ADV_CONTRACTS" && parsed.currency) {
          key = "NOTIONAL_ADV";
        }

        let v = parsed.value;
        let usedScale = 1;

        if (PCT_KEYS.has(key)) {
          if (parsed.hadBps || /\bbps\b/i.test(er.label)) v = v / 10000;
          else if (parsed.hadPercentSign) v = v / 100;
          else if (!parsed.hadMultipleX && !cellHasRealPercentFmt(cell) && keyUsesWholePct.get(key)) v = v / 100;
        } else if (BPS_KEYS.has(key)) {
          // Canonical unit is basis points (e.g. 1.5 bps = 0.00015 = $150 per $1M notional)!
          // Note: $/M (FPM, fee per million, e.g. $150/M or "$2.50/M") converts to bps via v / 100 ($100/M = 1 bps)!
          if (!parsed.hadBps) {
            if (parsed.hadPerMillion || /\$\s*\/\s*m|\bfpm\b|per\s+million/i.test(er.label)) {
              v = v / 100;
            } else if (cellHasRealPercentFmt(cell) && !parsed.hadPercentSign) {
              v = parsed.value * 10000;
            } else if (parsed.hadPercentSign || /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b/i.test(er.label)) {
              v = v * 100;
            }
          }
        } else if (key === "RPC") {
          usedScale = 1;
          // RT90-11: Convert cents/pence RPC ("(cents)", "¢", "c/contract") to base currency!
          if (parsed.hadCents || /\(\s*(?:cents?|¢|pence|p\/contract|c\/contract)\s*\)|\b(?:in\s+)?(?:cents?|pence)\b/i.test(er.label)) {
            v = v / 100;
          }
        } else if (key === "TRADING_DAYS") {
          usedScale = 1;
        } else if (MONEY_KEYS.has(key)) {
          if (parsed.inlineScale !== undefined) {
            usedScale = parsed.inlineScale;
            v = v * usedScale;
          } else {
            const rowScale = inferMoneyScaleFromText(er.label);
            usedScale = rowScale ?? er.sectionMoneyScale;
            v = v * usedScale;
          }
        } else if (COUNT_KEYS.has(key)) {
          usedScale = parsed.inlineScale !== undefined ? parsed.inlineScale : inferCountScaleFromText(er.label);
          v = v * usedScale;
        }

        const rowLabelCcy = inferCurrencyFromText(er.label);
        const resolvedCcy = userCcy ?? resolveCellCurrency(parsed.currency, rowLabelCcy, er.sectionCcy);
        const existing = vals.get(key);
        if (!existing || er.classified.priority > existing.priority) {
          vals.set(key, {
            value: v,
            ref,
            priority: er.classified.priority,
            scale: usedScale,
            ccy: resolvedCcy,
            additive: er.classified.additive,
          });
        } else if (er.classified.additive && existing.additive && er.classified.priority === existing.priority) {
          if (existing.ccy === resolvedCcy) {
            // RT90-16: Detect mixed-sign additive CAPEX rows so "-200 + 150" never silently cancels to 50!
            if (key === "CAPEX" && ((existing.value > 0 && v < 0) || (existing.value < 0 && v > 0))) {
              const prevRefs = additiveSignConflicts.get(key) ?? [existing.ref, ...(existing.extraRefs ?? [])];
              prevRefs.push(ref);
              additiveSignConflicts.set(key, prevRefs);
            }
            existing.value += v;
            existing.scale = Math.max(existing.scale, usedScale);
            existing.extraRefs = [...(existing.extraRefs ?? []), ref];
          } else {
            let mm = additiveCcyMismatches.find((x) => x.key === key);
            if (!mm) {
              mm = { key, refs: [existing.ref, ...(existing.extraRefs ?? [])], ccys: new Set([existing.ccy]) };
              additiveCcyMismatches.push(mm);
            }
            mm.refs.push(ref);
            mm.ccys.add(resolvedCcy);
          }
        }
      }

      if (vals.size === 0 && errKeys.size === 0) continue;
      const periodCcys = new Set(
        [...vals.entries()]
          .filter(([k]) => MONEY_KEYS.has(k) || k === "RPC")
          .map(([, ve]) => ve.ccy)
          .filter(Boolean),
      );
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;

      const periodFailedKeys = new Set<string>();
      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: ExchCheckUnit,
        status: ExchCheckStatus,
        detail: string,
        refs: ExchCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        if (status === "FAIL") periodFailedKeys.add(accountKey);
        checkCounter++;
        checks.push({
          id: `EXCH-${checkCounter}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: overrideCcy ?? periodCcy,
          accountKey,
          label,
          expected,
          actual,
          variance,
          unit,
          status,
          detail,
          refs,
        });
      };

      const hasCurrencyMismatch = (contextLabel: string, unit: ExchCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "EXCH_CURRENCY_MISMATCH",
          `Currency Mismatch in ${contextLabel} (${pc.label})`,
          "Single currency",
          ccyList,
          unit,
          "FAIL",
          `Cannot reconcile ${contextLabel} across mismatched currencies (${ccyList}) without explicit FX conversion.`,
          entries.map((e) => e.ref),
        );
        return true;
      };

      for (const [k, info] of errKeys) {
        const valid = vals.get(k);
        if (valid && valid.priority > info.priority) continue;
        pushCheck(
          `EXCH_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const entryRefs = (e: ValEntry): ExchCellRef[] => [e.ref, ...(e.extraRefs ?? [])];
      const additiveMismatchKeys = new Set<ExchKey>();
      for (const mm of additiveCcyMismatches) {
        additiveMismatchKeys.add(mm.key);
        const ccyList = [...mm.ccys].join(" vs ");
        pushCheck(
          "EXCH_CURRENCY_MISMATCH",
          `Currency Mismatch in ${mm.key.replace(/_/g, " ")} (${pc.label})`,
          "Single currency",
          ccyList,
          "CURRENCY",
          "FAIL",
          `Cannot sum additive ${mm.key.replace(/_/g, " ")} rows across mismatched currencies (${ccyList}) without explicit FX conversion.`,
          mm.refs,
        );
      }

      const advE = vals.get("ADV_CONTRACTS");
      const notionalAdvE = vals.get("NOTIONAL_ADV");
      const daysE = vals.get("TRADING_DAYS");
      const totVolE = vals.get("TOTAL_CONTRACTS");
      const rpcE = vals.get("RPC");
      const notionalE = vals.get("NOTIONAL_VOLUME");
      const capYieldE = vals.get("CAPTURE_YIELD_BPS");
      const clrRevE = vals.get("CLEARING_TXN_REV");
      const mdRevE = vals.get("MARKET_DATA_REV");
      const listRevE = vals.get("LISTINGS_REV");
      const techRevE = vals.get("MARKET_TECH_REV");
      const othRevE = vals.get("OTHER_REV");
      const grossRevE = vals.get("GROSS_REVENUE");
      const txnExpE = vals.get("TXN_BASED_EXP");
      const netRevE = vals.get("NET_REVENUE");
      const nonTxnMixE = vals.get("NON_TXN_MIX_PCT");
      const begListE = vals.get("BEG_LISTED_COS");
      const newListE = vals.get("NEW_LISTINGS");
      const delistE = vals.get("DELISTINGS");
      const endListE = vals.get("END_LISTED_COS");
      const begOiE = vals.get("BEG_OPEN_INTEREST");
      const endOiE = vals.get("END_OPEN_INTEREST");
      const compE = vals.get("COMP_EXPENSE");
      const techCommE = vals.get("TECH_COMM_EXPENSE");
      const daE = vals.get("DA_EXPENSE");
      const sbcE = vals.get("SBC_EXPENSE");
      const otherOpexE = vals.get("OTHER_OPEX");
      const totOpexE = vals.get("TOTAL_OPEX");
      const ebitE = vals.get("EBIT");
      const ebitMgnE = vals.get("EBIT_MARGIN_PCT");
      const ebitdaE = vals.get("ADJ_EBITDA");
      const ebitdaMgnE = vals.get("ADJ_EBITDA_MARGIN_PCT");
      const adjNiE = vals.get("ADJ_NET_INCOME");
      const ocfE = vals.get("OCF");
      const capexE = vals.get("CAPEX");
      const fcfE = vals.get("FCF");
      const fcfMgnE = vals.get("FCF_MARGIN_PCT");
      const fcfConvE = vals.get("FCF_CONVERSION_PCT");
      const debtE = vals.get("TOTAL_DEBT");
      const cashE = vals.get("CASH_EQUIV");
      const netDebtE = vals.get("NET_DEBT");
      const netLevE = vals.get("NET_LEVERAGE_X");
      const clrMarginE = vals.get("CLEARING_MARGIN_DEPOSITS");
      const gFundE = vals.get("GUARANTY_FUND");
      const safePoolE = vals.get("TOTAL_SAFEGUARD_POOL");

      const expenseOutflow = (e: ValEntry) => (e.value < 0 ? -e.value : e.value);

      // RT90-06: Exclude $T Notional Volume/ADV & CCP Safeguard Pool from corporate P&L moneyTol so huge off-P&L scales never mask $100M+ P&L breaks!
      const NON_PL_SCALE_KEYS = new Set<ExchKey>([
        "NOTIONAL_VOLUME",
        "NOTIONAL_ADV",
        "CLEARING_MARGIN_DEPOSITS",
        "GUARANTY_FUND",
        "TOTAL_SAFEGUARD_POOL",
      ]);
      const periodMaxMoneyScale = Math.max(
        baseMoneyScale,
        ...[...vals.entries()].filter(([k]) => MONEY_KEYS.has(k) && !NON_PL_SCALE_KEYS.has(k)).map(([, ve]) => ve.scale),
      );
      const moneyTol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(100, periodMaxMoneyScale * 0.015);
      const localMoneyTol = (...entries: Array<ValEntry | undefined>) => {
        if (userMat !== undefined) return Math.max(userMat, 1e-6);
        const validScales = entries.filter((e): e is ValEntry => Boolean(e)).map((e) => e.scale);
        const maxS = validScales.length > 0 ? Math.max(...validScales) : baseMoneyScale;
        return Math.max(100, maxS * 0.015);
      };
      const marginPctTol = 0.001;
      const tightMarginPctTol = 0.0005;
      const isAmbiguousYtd = pInfo.kind === "YTD" && pInfo.months === 0;
      const annFactor = pInfo.months > 0 && pInfo.months < 12 ? 12 / pInfo.months : pInfo.weeks === 53 ? 52 / 53 : 1;
      const annFactors = pInfo.months > 0 && pInfo.months < 12 ? [12 / pInfo.months] : pInfo.weeks === 53 ? [52 / 53, 1] : [1];

      // Domain guards
      let advInv = false;
      let daysInv = false;
      let revInv = false;
      let debtInv = false;
      let cashInv = false;
      let begListInv = false;
      let endListInv = false;

      if (advE && advE.value < 0) {
        advInv = true;
        pushCheck("EXCH_ADV_DOMAIN_ERR", `Negative Average Daily Volume (${pc.label})`, ">= 0 contracts", advE.value, "CONTRACTS", "FAIL", `ADV cannot be negative.`, [advE.ref]);
      }
      if (daysE && (daysE.value <= 0 || daysE.value > 366)) {
        daysInv = true;
        pushCheck("EXCH_TRADING_DAYS_DOMAIN_ERR", `Invalid Trading Days (${pc.label})`, "1 .. 366 days", daysE.value, "DAYS", "FAIL", `Trading days (${daysE.value}) must be between 1 and 366.`, [daysE.ref]);
      }
      const primaryRevE = netRevE ?? grossRevE;
      if (primaryRevE && primaryRevE.value <= 0) {
        revInv = true;
        pushCheck("EXCH_REV_DOMAIN_ERR", `Non-Positive Exchange Revenue (${pc.label})`, "> 0", primaryRevE.value, "CURRENCY", "FAIL", `Exchange revenue must be positive.`, [primaryRevE.ref], undefined, primaryRevE.ccy);
      }
      if (begListE && begListE.value < 0) {
        begListInv = true;
        pushCheck("EXCH_BEG_LISTED_DOMAIN_ERR", `Negative Beginning Listed Companies (${pc.label})`, ">= 0", begListE.value, "ISSUERS", "FAIL", `Beginning listed companies cannot be negative.`, [begListE.ref]);
      }
      if (endListE && endListE.value < 0) {
        endListInv = true;
        pushCheck("EXCH_END_LISTED_DOMAIN_ERR", `Negative Ending Listed Companies (${pc.label})`, ">= 0", endListE.value, "ISSUERS", "FAIL", `Ending listed companies cannot be negative.`, [endListE.ref]);
      }
      if (debtE && debtE.value < 0) {
        debtInv = true;
        pushCheck("EXCH_DEBT_DOMAIN_ERR", `Negative Total Debt (${pc.label})`, ">= 0", debtE.value, "CURRENCY", "FAIL", `Total Debt cannot be negative.`, [debtE.ref], undefined, debtE.ccy);
      }
      if (cashE && cashE.value < 0) {
        cashInv = true;
        pushCheck("EXCH_CASH_DOMAIN_ERR", `Negative Corporate Cash (${pc.label})`, ">= 0", cashE.value, "CURRENCY", "FAIL", `Corporate cash cannot be negative.`, [cashE.ref], undefined, cashE.ccy);
      }
      if (ebitdaE && ebitdaE.value <= 0 && netLevE && netLevE.value !== 0) {
        pushCheck("EXCH_NET_LEVERAGE_DOMAIN_ERR", `Net Leverage Reported on Non-Positive EBITDA (${pc.label})`, "N/M (EBITDA <= 0)", netLevE.value, "MULTIPLE", "FAIL", `Reported Net Leverage (${netLevE.value.toFixed(2)}x) is N/M when Adjusted EBITDA is non-positive.`, [ebitdaE.ref, netLevE.ref]);
      }

      const seriesKey = pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H" ? pInfo.kind : undefined;

      // 1. ADV × Trading Days = Total Contracts
      if (advE && !advInv && daysE && !daysInv && totVolE) {
        const expVol = advE.value * daysE.value;
        const diff = totVolE.value - expVol;
        const volTol = Math.max(1000, 0.015 * Math.abs(expVol));
        pushCheck(
          "EXCH_TOTAL_VOL_PROOF",
          `Total Volume Proof (ADV × Trading Days) (${pc.label})`,
          expVol,
          totVolE.value,
          "CONTRACTS",
          Math.abs(diff) <= volTol ? "PASS" : "FAIL",
          `ADV (${formatExchCount(advE.value)}) × Trading Days (${daysE.value}) = ${formatExchCount(expVol)} vs Total Contracts ${formatExchCount(totVolE.value)}.`,
          [advE.ref, daysE.ref, totVolE.ref],
          diff,
        );
      }

      // 1b. Notional ADV × Trading Days = Total Notional Volume (Tradeweb / MarketAxess fixed-income venues)
      if (notionalAdvE && notionalAdvE.value > 0 && daysE && !daysInv && notionalE) {
        if (!hasCurrencyMismatch("Notional Trading Volume", "CURRENCY", [notionalAdvE, notionalE])) {
          const expNotional = notionalAdvE.value * daysE.value;
          const diff = notionalE.value - expNotional;
          const tol = Math.max(localMoneyTol(notionalAdvE, notionalE), 0.015 * Math.abs(expNotional));
          pushCheck(
            "EXCH_NOTIONAL_VOL_PROOF",
            `Notional Trading Volume Proof (Notional ADV × Trading Days) (${pc.label})`,
            expNotional,
            notionalE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Notional ADV (${formatExchMoney(notionalAdvE.value, notionalE.ccy)}) × Trading Days (${daysE.value}) = ${formatExchMoney(expNotional, notionalE.ccy)} vs Notional Volume ${formatExchMoney(notionalE.value, notionalE.ccy)}.`,
            [notionalAdvE.ref, daysE.ref, notionalE.ref],
            diff,
            notionalE.ccy,
          );
        }
      }

      // 2. Clearing & Transaction Fee Proof: Total Contracts (or ADV × Trading Days) × RPC = Clearing & Transaction Fees
      const effContractsVal = totVolE?.value ?? (advE && !advInv && daysE && !daysInv ? advE.value * daysE.value : undefined);
      const effContractRefs = totVolE ? [totVolE.ref] : advE && daysE ? [advE.ref, daysE.ref] : [];
      if (effContractsVal !== undefined && effContractsVal > 0 && rpcE && clrRevE && !additiveMismatchKeys.has("CLEARING_TXN_REV")) {
        if (!hasCurrencyMismatch("Clearing & Transaction Fees", "CURRENCY", [rpcE, clrRevE])) {
          const expClrRev = effContractsVal * rpcE.value;
          const diff = clrRevE.value - expClrRev;
          const tol = Math.max(localMoneyTol(clrRevE), 0.015 * Math.abs(expClrRev));
          pushCheck(
            "EXCH_CLEARING_TXN_REV_PROOF",
            `Clearing & Transaction Fees Proof (Total Contracts × RPC) (${pc.label})`,
            expClrRev,
            clrRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Contracts (${formatExchCount(effContractsVal)}) × RPC (${formatExchMoney(rpcE.value, clrRevE.ccy)}) = ${formatExchMoney(expClrRev, clrRevE.ccy)} vs Clearing & Transaction Fees ${formatExchMoney(clrRevE.value, clrRevE.ccy)}.`,
            [...effContractRefs, rpcE.ref, ...entryRefs(clrRevE)],
            diff,
            clrRevE.ccy,
          );
        }
      }

      // 3. Notional Volume (or Notional ADV × Trading Days) × Capture Yield (bps) = Clearing/Execution Fee Revenue (Fixed Income / Cash Equities venues)
      const effNotionalE =
        notionalE ??
        (notionalAdvE && notionalAdvE.value > 0 && daysE && !daysInv
          ? { value: notionalAdvE.value * daysE.value, ref: notionalAdvE.ref, extraRefs: [daysE.ref], priority: notionalAdvE.priority, scale: notionalAdvE.scale, ccy: notionalAdvE.ccy }
          : undefined);
      if (effNotionalE && effNotionalE.value > 0 && capYieldE && clrRevE && !rpcE && !additiveMismatchKeys.has("CLEARING_TXN_REV")) {
        if (!hasCurrencyMismatch("Notional Capture Fee Proof", "CURRENCY", [effNotionalE, clrRevE])) {
          const expExecRev = effNotionalE.value * (capYieldE.value / 10000);
          const diff = clrRevE.value - expExecRev;
          const tol = Math.max(localMoneyTol(clrRevE), 0.015 * Math.abs(expExecRev));
          pushCheck(
            "EXCH_CAPTURE_YIELD_PROOF",
            `Trading Fee Capture Proof (Notional Volume × Capture bps) (${pc.label})`,
            expExecRev,
            clrRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Notional Volume (${formatExchMoney(effNotionalE.value, clrRevE.ccy)}) × Capture (${capYieldE.value.toFixed(2)} bps) = ${formatExchMoney(expExecRev, clrRevE.ccy)} vs Trading Fees ${formatExchMoney(clrRevE.value, clrRevE.ccy)}.`,
            [...entryRefs(effNotionalE), capYieldE.ref, ...entryRefs(clrRevE)],
            diff,
            clrRevE.ccy,
          );
        }
      }

      // 4. Gross Revenue Mix Bridge & Net Revenue Bridge (Gross − Transaction-Based Expenses)
      const hasAdditiveRevCcyMismatch =
        additiveMismatchKeys.has("CLEARING_TXN_REV") ||
        additiveMismatchKeys.has("MARKET_DATA_REV") ||
        additiveMismatchKeys.has("LISTINGS_REV") ||
        additiveMismatchKeys.has("MARKET_TECH_REV") ||
        additiveMismatchKeys.has("OTHER_REV");
      const revParts = [clrRevE, mdRevE, listRevE, techRevE, othRevE].filter((x): x is ValEntry => Boolean(x));
      const mixTargetE = grossRevE ?? (!txnExpE ? netRevE : undefined);
      if (mixTargetE && mixTargetE.value > 0 && revParts.length >= 2 && !hasAdditiveRevCcyMismatch) {
        if (!hasCurrencyMismatch("Exchange Revenue Mix", "CURRENCY", [...revParts, mixTargetE])) {
          const expRev = revParts.reduce((s, e) => s + e.value, 0);
          const diff = mixTargetE.value - expRev;
          const tol = localMoneyTol(...revParts, mixTargetE);
          pushCheck(
            "EXCH_REV_MIX_PROOF",
            `Exchange Revenue Mix Bridge (Clearing/Txn + Market Data${listRevE ? " + Listings" : ""}${techRevE ? " + Market Tech" : ""}${othRevE ? " + Other" : ""}) (${pc.label})`,
            expRev,
            mixTargetE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of revenue streams = ${formatExchMoney(expRev, mixTargetE.ccy)} vs ${grossRevE ? "Gross" : "Net"} Revenue ${formatExchMoney(mixTargetE.value, mixTargetE.ccy)}.`,
            [...revParts.flatMap((e) => entryRefs(e)), mixTargetE.ref],
            diff,
            mixTargetE.ccy,
          );
        }
      }

      if (grossRevE && txnExpE && netRevE && !additiveMismatchKeys.has("TXN_BASED_EXP")) {
        if (!hasCurrencyMismatch("Net Revenue Bridge", "CURRENCY", [grossRevE, txnExpE, netRevE])) {
          const effTxnExp = expenseOutflow(txnExpE);
          const expNetRev = grossRevE.value - effTxnExp;
          const diff = netRevE.value - expNetRev;
          const tol = localMoneyTol(grossRevE, txnExpE, netRevE);
          pushCheck(
            "EXCH_NET_REV_PROOF",
            `Net Revenue Bridge Proof (Gross Revenue − Transaction-Based Expenses) (${pc.label})`,
            expNetRev,
            netRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Gross Revenue (${formatExchMoney(grossRevE.value, netRevE.ccy)}) − Transaction-Based Expenses (${formatExchMoney(effTxnExp, netRevE.ccy)}) = ${formatExchMoney(expNetRev, netRevE.ccy)} vs Net Revenue ${formatExchMoney(netRevE.value, netRevE.ccy)}.`,
            [grossRevE.ref, ...entryRefs(txnExpE), netRevE.ref],
            diff,
            netRevE.ccy,
          );
        }
      }

      // 5. Non-Transaction / Recurring Revenue Mix % Proof
      const nonTxnParts = [mdRevE, listRevE, techRevE].filter((x): x is ValEntry => Boolean(x));
      const hasAdditiveNonTxnCcyMismatch =
        additiveMismatchKeys.has("MARKET_DATA_REV") ||
        additiveMismatchKeys.has("LISTINGS_REV") ||
        additiveMismatchKeys.has("MARKET_TECH_REV");
      const effRevBaseE = netRevE ?? grossRevE;
      if (nonTxnParts.length >= 1 && effRevBaseE && !revInv && nonTxnMixE && !hasAdditiveNonTxnCcyMismatch) {
        if (!hasCurrencyMismatch("Non-Transaction Revenue Mix %", "PERCENT", [...nonTxnParts, effRevBaseE])) {
          const nonTxnSum = nonTxnParts.reduce((s, e) => s + e.value, 0);
          const candBases: Array<{ exp: number; baseLabel: string; baseRef: ExchCellRef }> = [
            { exp: nonTxnSum / effRevBaseE.value, baseLabel: netRevE ? "Net Revenue" : "Gross Revenue", baseRef: effRevBaseE.ref },
          ];
          if (netRevE && grossRevE && grossRevE.value > 0 && grossRevE.ccy === effRevBaseE.ccy) {
            candBases.push({ exp: nonTxnSum / grossRevE.value, baseLabel: "Gross Revenue", baseRef: grossRevE.ref });
          }
          if (othRevE && !additiveMismatchKeys.has("OTHER_REV") && othRevE.ccy === effRevBaseE.ccy) {
            candBases.push({ exp: (nonTxnSum + othRevE.value) / effRevBaseE.value, baseLabel: `${netRevE ? "Net" : "Gross"} Revenue (incl. Other)`, baseRef: effRevBaseE.ref });
          }
          let best = candBases[0]!;
          for (const c of candBases) if (Math.abs(nonTxnMixE.value - c.exp) < Math.abs(nonTxnMixE.value - best.exp)) best = c;
          const diff = nonTxnMixE.value - best.exp;
          pushCheck(
            "EXCH_RECURRING_MIX_PROOF",
            `Non-Transaction / Recurring Mix Proof (Data + Listings + Tech ÷ ${best.baseLabel}) (${pc.label})`,
            best.exp,
            nonTxnMixE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Non-Transaction Revenue (${formatExchMoney(nonTxnSum, effRevBaseE.ccy)}) / ${best.baseLabel} = ${(best.exp * 100).toFixed(2)}% vs reported ${(nonTxnMixE.value * 100).toFixed(2)}%.`,
            [...nonTxnParts.flatMap((e) => entryRefs(e)), best.baseRef, nonTxnMixE.ref],
            diff,
            effRevBaseE.ccy,
          );
        }
      }

      // 6. Listed Companies Rollforward & Carryforward + Open Interest Carryforward
      if (begListE && !begListInv && newListE && delistE && endListE && !endListInv) {
        const expEndList = begListE.value + newListE.value - Math.abs(delistE.value);
        const diff = endListE.value - expEndList;
        pushCheck(
          "EXCH_LISTED_COS_ROLLFORWARD",
          `Listed Companies Rollforward (Beg + New Listings − Delistings) (${pc.label})`,
          expEndList,
          endListE.value,
          "ISSUERS",
          Math.abs(diff) <= 0.01 ? "PASS" : "FAIL",
          `Beg Listed (${begListE.value.toLocaleString("en-US")}) + New (${newListE.value.toLocaleString("en-US")}) − Delistings (${Math.abs(delistE.value).toLocaleString("en-US")}) = ${expEndList.toLocaleString("en-US")} vs Ending ${endListE.value.toLocaleString("en-US")}.`,
          [begListE.ref, newListE.ref, delistE.ref, endListE.ref],
          diff,
        );
      }
      const prevListed = seriesKey ? prevSeriesEndListed.get(seriesKey) : undefined;
      if (prevListed && begListE && !begListInv && isConsecutivePeriod(prevListed.pInfo, pInfo)) {
        const diff = begListE.value - prevListed.value;
        pushCheck(
          "EXCH_LISTED_COS_CARRYFORWARD",
          `Listed Companies Carryforward (${prevListed.period} End → ${pc.label} Beg)`,
          prevListed.value,
          begListE.value,
          "ISSUERS",
          Math.abs(diff) <= 0.01 ? "PASS" : "FAIL",
          `${prevListed.period} Ending Listed (${prevListed.value.toLocaleString("en-US")}) vs ${pc.label} Beginning Listed (${begListE.value.toLocaleString("en-US")}).`,
          [prevListed.ref, begListE.ref],
          diff,
        );
      }
      if (seriesKey && endListE && !endListInv) {
        prevSeriesEndListed.set(seriesKey, { value: endListE.value, period: pc.label, pInfo, ref: endListE.ref });
      }

      const prevOi = seriesKey ? prevSeriesEndOi.get(seriesKey) : undefined;
      if (prevOi && begOiE && isConsecutivePeriod(prevOi.pInfo, pInfo)) {
        const diff = begOiE.value - prevOi.value;
        const oiTol = Math.max(100, 0.005 * Math.abs(prevOi.value));
        pushCheck(
          "EXCH_OPEN_INTEREST_CARRYFORWARD",
          `Open Interest Carryforward (${prevOi.period} End → ${pc.label} Beg)`,
          prevOi.value,
          begOiE.value,
          "CONTRACTS",
          Math.abs(diff) <= oiTol ? "PASS" : "FAIL",
          `${prevOi.period} Ending OI (${formatExchCount(prevOi.value)}) vs ${pc.label} Beginning OI (${formatExchCount(begOiE.value)}).`,
          [prevOi.ref, begOiE.ref],
          diff,
        );
      }
      if (seriesKey && endOiE) {
        prevSeriesEndOi.set(seriesKey, { value: endOiE.value, period: pc.label, pInfo, ref: endOiE.ref });
      }

      // 7. Operating Expense Sum Bridge, EBIT Bridge, EBIT Margin, Adj. EBITDA Bridge & Margin
      const opexParts = [compE, techCommE, daE, otherOpexE].filter((x): x is ValEntry => Boolean(x));
      const hasAdditiveOpexMismatch =
        additiveMismatchKeys.has("COMP_EXPENSE") ||
        additiveMismatchKeys.has("TECH_COMM_EXPENSE") ||
        additiveMismatchKeys.has("DA_EXPENSE") ||
        additiveMismatchKeys.has("OTHER_OPEX");
      const hasCompSignConflict = Boolean(compE && techCommE && ((compE.value > 0 && techCommE.value < 0) || (compE.value < 0 && techCommE.value > 0)));
      if (hasCompSignConflict) {
        pushCheck(
          "EXCH_OPEX_SIGN_ERR",
          `Expense Sign-Convention Conflict on Operating Expenses (${pc.label})`,
          "Consistent expense signs",
          compE!.value,
          "CURRENCY",
          "FAIL",
          `Compensation (${formatExchMoney(compE!.value, compE!.ccy)}) and Tech/Comms (${formatExchMoney(techCommE!.value, techCommE!.ccy)}) have opposite signs.`,
          [compE!.ref, techCommE!.ref],
          undefined,
          compE!.ccy,
        );
      }

      // RT90-12: Preserve signed credits/divestiture gains on OTHER_OPEX relative to sheet OpEx sign convention!
      const isNegOpexConv = Boolean(
        (compE && compE.value < 0) ||
        (!compE && techCommE && techCommE.value < 0) ||
        (!compE && !techCommE && totOpexE && totOpexE.value < 0),
      );
      const otherOpexSignedOut = otherOpexE ? (isNegOpexConv ? -otherOpexE.value : otherOpexE.value) : undefined;
      const sumOpexParts = () =>
        (compE ? expenseOutflow(compE) : 0) +
        (techCommE ? expenseOutflow(techCommE) : 0) +
        (daE ? expenseOutflow(daE) : 0) +
        (otherOpexSignedOut ?? 0);

      if (totOpexE && opexParts.length >= 2 && !hasAdditiveOpexMismatch && !hasCompSignConflict) {
        if (!hasCurrencyMismatch("Operating Expenses Sum", "CURRENCY", [...opexParts, totOpexE])) {
          const expTotOpex = sumOpexParts();
          const actTotOpex = expenseOutflow(totOpexE);
          const diff = actTotOpex - expTotOpex;
          const tol = localMoneyTol(...opexParts, totOpexE);
          pushCheck(
            "EXCH_OPEX_SUM_PROOF",
            `Total Operating Expenses Sum Proof (${pc.label})`,
            expTotOpex,
            actTotOpex,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of operating expense lines = ${formatExchMoney(expTotOpex, totOpexE.ccy)} vs Total Operating Expenses ${formatExchMoney(actTotOpex, totOpexE.ccy)}.`,
            [...opexParts.flatMap((e) => entryRefs(e)), totOpexE.ref],
            diff,
            totOpexE.ccy,
          );
        }
      }

      const daOutVal = daE ? expenseOutflow(daE) : undefined;
      const sbcOutVal = sbcE ? expenseOutflow(sbcE) : undefined;
      const opexForEbitVal = totOpexE
        ? expenseOutflow(totOpexE)
        : opexParts.length >= 1 && !hasAdditiveOpexMismatch && !hasCompSignConflict
          ? sumOpexParts()
          : undefined;
      const opexForEbitEntries = totOpexE ? [totOpexE] : opexParts;
      if (effRevBaseE && !revInv && opexForEbitVal !== undefined && ebitE) {
        const ebEntries = [effRevBaseE, ...opexForEbitEntries, ebitE];
        if (!hasCurrencyMismatch("Operating Income Bridge", "CURRENCY", ebEntries)) {
          const expEbit = effRevBaseE.value - opexForEbitVal;
          const diff = ebitE.value - expEbit;
          const tol = localMoneyTol(...ebEntries);
          pushCheck(
            "EXCH_EBIT_BRIDGE_PROOF",
            `Operating Income (EBIT) Bridge Proof (${netRevE ? "Net Revenue" : "Gross Revenue"} − Total OpEx) (${pc.label})`,
            expEbit,
            ebitE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${netRevE ? "Net Revenue" : "Gross Revenue"} (${formatExchMoney(effRevBaseE.value, ebitE.ccy)}) − Operating Expenses (${formatExchMoney(opexForEbitVal, ebitE.ccy)}) = ${formatExchMoney(expEbit, ebitE.ccy)} vs reported EBIT ${formatExchMoney(ebitE.value, ebitE.ccy)}.`,
            ebEntries.flatMap((e) => entryRefs(e)),
            diff,
            ebitE.ccy,
          );
        }
      }

      if (ebitE && effRevBaseE && !revInv && ebitMgnE) {
        if (!hasCurrencyMismatch("Operating Margin", "PERCENT", [ebitE, effRevBaseE])) {
          const expEbitMgn = ebitE.value / effRevBaseE.value;
          const diff = ebitMgnE.value - expEbitMgn;
          pushCheck(
            "EXCH_EBIT_MARGIN_PROOF",
            `Operating (EBIT) Margin Proof (EBIT ÷ ${netRevE ? "Net Revenue" : "Gross Revenue"}) (${pc.label})`,
            expEbitMgn,
            ebitMgnE.value,
            "PERCENT",
            Math.abs(diff) <= tightMarginPctTol ? "PASS" : "FAIL",
            `Operating Income (${formatExchMoney(ebitE.value, effRevBaseE.ccy)}) / ${netRevE ? "Net Revenue" : "Gross Revenue"} (${formatExchMoney(effRevBaseE.value, effRevBaseE.ccy)}) = ${(expEbitMgn * 100).toFixed(2)}% vs reported ${(ebitMgnE.value * 100).toFixed(2)}%.`,
            [ebitE.ref, effRevBaseE.ref, ebitMgnE.ref],
            diff,
            effRevBaseE.ccy,
          );
        }
      }

      if (ebitE && daE && ebitdaE && !additiveMismatchKeys.has("DA_EXPENSE")) {
        const ebdaEntries = [ebitE, daE, ...(sbcE ? [sbcE] : []), ebitdaE];
        if (!hasCurrencyMismatch("Adjusted EBITDA Bridge", "CURRENCY", ebdaEntries)) {
          const expNoSbc = ebitE.value + daOutVal!;
          const expWithSbc = sbcOutVal !== undefined ? ebitE.value + daOutVal! + sbcOutVal : undefined;
          const useSbc = expWithSbc !== undefined && Math.abs(ebitdaE.value - expWithSbc) < Math.abs(ebitdaE.value - expNoSbc);
          const expEbda = useSbc ? expWithSbc! : expNoSbc;
          const diff = ebitdaE.value - expEbda;
          const tol = localMoneyTol(...ebdaEntries);
          pushCheck(
            "EXCH_EBITDA_BRIDGE_PROOF",
            `Adjusted EBITDA Bridge Proof (EBIT + D&A${useSbc ? " + SBC" : ""}) (${pc.label})`,
            expEbda,
            ebitdaE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `EBIT (${formatExchMoney(ebitE.value, ebitdaE.ccy)}) + D&A (${formatExchMoney(daOutVal!, ebitdaE.ccy)})${useSbc ? ` + SBC (${formatExchMoney(sbcOutVal!, ebitdaE.ccy)})` : ""} = ${formatExchMoney(expEbda, ebitdaE.ccy)} vs Adj. EBITDA ${formatExchMoney(ebitdaE.value, ebitdaE.ccy)}.`,
            ebdaEntries.flatMap((e) => entryRefs(e)),
            diff,
            ebitdaE.ccy,
          );
        }
      }

      if (ebitdaE && effRevBaseE && !revInv && ebitdaMgnE) {
        if (!hasCurrencyMismatch("Adjusted EBITDA Margin", "PERCENT", [ebitdaE, effRevBaseE])) {
          const expEm = ebitdaE.value / effRevBaseE.value;
          const diff = ebitdaMgnE.value - expEm;
          pushCheck(
            "EXCH_EBITDA_MARGIN_PROOF",
            `Adjusted EBITDA Margin Proof (${pc.label})`,
            expEm,
            ebitdaMgnE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Adj. EBITDA (${formatExchMoney(ebitdaE.value, effRevBaseE.ccy)}) / ${netRevE ? "Net Revenue" : "Gross Revenue"} (${formatExchMoney(effRevBaseE.value, effRevBaseE.ccy)}) = ${(expEm * 100).toFixed(2)}% vs reported ${(ebitdaMgnE.value * 100).toFixed(2)}%.`,
            [ebitdaE.ref, effRevBaseE.ref, ebitdaMgnE.ref],
            diff,
            effRevBaseE.ccy,
          );
        }
      }

      // 8. FCF Bridge, FCF Margin, FCF Conversion, Corporate Net Debt, Net Leverage & Clearing Safeguard Pool
      const capexSignConflictRefs = additiveSignConflicts.get("CAPEX");
      if (capexSignConflictRefs) {
        pushCheck(
          "EXCH_CAPEX_SIGN_ERR",
          `Mixed Sign Convention Across Additive CapEx Rows (${pc.label})`,
          "Consistent CapEx signs",
          capexE!.value,
          "CURRENCY",
          "FAIL",
          `Additive CapEx rows contain both positive and negative values (net sum ${formatExchMoney(capexE!.value, capexE!.ccy)}) — standardize signs before reconciling FCF.`,
          capexSignConflictRefs,
          undefined,
          capexE!.ccy,
        );
      }
      if (ocfE && capexE && fcfE && !additiveMismatchKeys.has("CAPEX") && !capexSignConflictRefs) {
        if (!hasCurrencyMismatch("Free Cash Flow Bridge", "CURRENCY", [ocfE, capexE, fcfE])) {
          const expFcf = ocfE.value - Math.abs(capexE.value);
          const diff = fcfE.value - expFcf;
          const tol = localMoneyTol(ocfE, capexE, fcfE);
          pushCheck(
            "EXCH_OCF_FCF_BRIDGE_PROOF",
            `Free Cash Flow Bridge Proof (OCF − CapEx) (${pc.label})`,
            expFcf,
            fcfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `OCF (${formatExchMoney(ocfE.value, fcfE.ccy)}) − CapEx (${formatExchMoney(Math.abs(capexE.value), fcfE.ccy)}) = ${formatExchMoney(expFcf, fcfE.ccy)} vs FCF ${formatExchMoney(fcfE.value, fcfE.ccy)}.`,
            [ocfE.ref, ...entryRefs(capexE), fcfE.ref],
            diff,
            fcfE.ccy,
          );
        }
      }

      const effFcfE =
        fcfE ??
        (ocfE && capexE && !additiveMismatchKeys.has("CAPEX") && ocfE.ccy === capexE.ccy
          ? { value: ocfE.value - Math.abs(capexE.value), ref: ocfE.ref, priority: ocfE.priority, scale: ocfE.scale, ccy: ocfE.ccy }
          : undefined);
      if (effFcfE && effRevBaseE && !revInv && fcfMgnE) {
        const fmEntries = [...(fcfE ? [fcfE] : [ocfE!, capexE!]), effRevBaseE];
        if (!hasCurrencyMismatch("FCF Margin", "PERCENT", fmEntries)) {
          const expFm = effFcfE.value / effRevBaseE.value;
          const diff = fcfMgnE.value - expFm;
          pushCheck(
            "EXCH_FCF_MARGIN_PROOF",
            `Free Cash Flow Margin Proof (FCF ÷ ${netRevE ? "Net Revenue" : "Gross Revenue"}) (${pc.label})`,
            expFm,
            fcfMgnE.value,
            "PERCENT",
            Math.abs(diff) <= tightMarginPctTol ? "PASS" : "FAIL",
            `FCF (${formatExchMoney(effFcfE.value, effRevBaseE.ccy)}) / ${netRevE ? "Net Revenue" : "Gross Revenue"} = ${(expFm * 100).toFixed(2)}% vs reported ${(fcfMgnE.value * 100).toFixed(2)}%.`,
            [...fmEntries.flatMap((e) => entryRefs(e)), fcfMgnE.ref],
            diff,
            effRevBaseE.ccy,
          );
        }
      }

      if (effFcfE && fcfConvE && ((ebitdaE && ebitdaE.value > 0) || (adjNiE && adjNiE.value > 0))) {
        const convCands: Array<{ exp: number; lbl: string; ref: ExchCellRef }> = [];
        if (ebitdaE && ebitdaE.value > 0 && ebitdaE.ccy === effFcfE.ccy) {
          convCands.push({ exp: effFcfE.value / ebitdaE.value, lbl: "Adj. EBITDA", ref: ebitdaE.ref });
        }
        if (adjNiE && adjNiE.value > 0 && adjNiE.ccy === effFcfE.ccy) {
          convCands.push({ exp: effFcfE.value / adjNiE.value, lbl: "Adj. Net Income", ref: adjNiE.ref });
        }
        if (convCands.length > 0) {
          let best = convCands[0]!;
          for (const c of convCands) if (Math.abs(fcfConvE.value - c.exp) < Math.abs(fcfConvE.value - best.exp)) best = c;
          const diff = fcfConvE.value - best.exp;
          pushCheck(
            "EXCH_FCF_CONVERSION_PROOF",
            `FCF Conversion Proof (FCF ÷ ${best.lbl}) (${pc.label})`,
            best.exp,
            fcfConvE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `FCF (${formatExchMoney(effFcfE.value, effFcfE.ccy)}) / ${best.lbl} = ${(best.exp * 100).toFixed(2)}% vs reported ${(fcfConvE.value * 100).toFixed(2)}%.`,
            [effFcfE.ref, best.ref, fcfConvE.ref],
            diff,
          );
        }
      }

      if (debtE && !debtInv && cashE && !cashInv && netDebtE) {
        if (!hasCurrencyMismatch("Corporate Net Debt Bridge", "CURRENCY", [debtE, cashE, netDebtE])) {
          const expNd = debtE.value - cashE.value;
          const diff = netDebtE.value - expNd;
          const tol = localMoneyTol(debtE, cashE, netDebtE);
          pushCheck(
            "EXCH_NET_DEBT_PROOF",
            `Corporate Net Debt Bridge Proof (Total Debt − Unrestricted Cash) (${pc.label})`,
            expNd,
            netDebtE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Debt (${formatExchMoney(debtE.value, netDebtE.ccy)}) − Unrestricted Cash (${formatExchMoney(cashE.value, netDebtE.ccy)}) = ${formatExchMoney(expNd, netDebtE.ccy)} vs Net Debt ${formatExchMoney(netDebtE.value, netDebtE.ccy)}.`,
            [debtE.ref, cashE.ref, netDebtE.ref],
            diff,
            netDebtE.ccy,
          );
        }
      }

      const effNetDebtE =
        netDebtE ??
        (debtE && !debtInv && cashE && !cashInv && debtE.ccy === cashE.ccy
          ? { value: debtE.value - cashE.value, ref: debtE.ref, priority: debtE.priority, scale: debtE.scale, ccy: debtE.ccy }
          : undefined);
      if (!isAmbiguousYtd && effNetDebtE && ebitdaE && ebitdaE.value > 0 && netLevE) {
        const nlEntries = [...(netDebtE ? [netDebtE] : [debtE!, cashE!]), ebitdaE];
        if (!hasCurrencyMismatch("Net Leverage", "MULTIPLE", nlEntries)) {
          let bestNl = { exp: effNetDebtE.value / (ebitdaE.value * annFactors[0]!), af: annFactors[0]! };
          for (const af of annFactors) {
            const exp = effNetDebtE.value / (ebitdaE.value * af);
            if (Math.abs(netLevE.value - exp) < Math.abs(netLevE.value - bestNl.exp)) bestNl = { exp, af };
          }
          const diff = netLevE.value - bestNl.exp;
          const levTol = Math.max(0.05, 0.015 * Math.abs(bestNl.exp));
          pushCheck(
            "EXCH_NET_LEVERAGE_PROOF",
            `Net Leverage Proof (Net Debt ÷ Annualized Adj. EBITDA) (${pc.label})`,
            bestNl.exp,
            netLevE.value,
            "MULTIPLE",
            Math.abs(diff) <= levTol ? "PASS" : "FAIL",
            `Net Debt (${formatExchMoney(effNetDebtE.value, ebitdaE.ccy)}) / Annualized Adj. EBITDA (${formatExchMoney(ebitdaE.value * bestNl.af, ebitdaE.ccy)}) = ${bestNl.exp.toFixed(2)}x vs reported ${netLevE.value.toFixed(2)}x.`,
            [...nlEntries.map((e) => e.ref), netLevE.ref],
            diff,
          );
        }
      }

      if (clrMarginE && gFundE && safePoolE) {
        if (!hasCurrencyMismatch("Clearinghouse Safeguard Pool", "CURRENCY", [clrMarginE, gFundE, safePoolE])) {
          const expPool = clrMarginE.value + gFundE.value;
          const diff = safePoolE.value - expPool;
          const tol = localMoneyTol(clrMarginE, gFundE, safePoolE);
          pushCheck(
            "EXCH_COLLATERAL_COVERAGE_PROOF",
            `Clearinghouse Safeguard Pool Proof (Member Margin Deposits + Guaranty Fund) (${pc.label})`,
            expPool,
            safePoolE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Member Margin Deposits (${formatExchMoney(clrMarginE.value, safePoolE.ccy)}) + Guaranty Fund (${formatExchMoney(gFundE.value, safePoolE.ccy)}) = ${formatExchMoney(expPool, safePoolE.ccy)} vs Total Safeguard Pool ${formatExchMoney(safePoolE.value, safePoolE.ccy)}.`,
            [clrMarginE.ref, gFundE.ref, safePoolE.ref],
            diff,
            safePoolE.ccy,
          );
        }
      }

      // ── 5 Peer-Tiered AMBER Institutional Risk Watches (with cascading AMBER suppression) ──
      const repNonTxn = nonTxnMixE?.value;
      const compNonTxn = nonTxnParts.length >= 1 && effRevBaseE && !revInv && !hasAdditiveNonTxnCcyMismatch && nonTxnParts.every((e) => e.ccy === effRevBaseE.ccy)
        ? nonTxnParts.reduce((s, e) => s + e.value, 0) / effRevBaseE.value
        : undefined;
      const watchNonTxn =
        repNonTxn !== undefined && compNonTxn !== undefined
          ? periodFailedKeys.has("EXCH_RECURRING_MIX_PROOF") || periodFailedKeys.has("EXCH_REV_MIX_PROOF") || periodFailedKeys.has("EXCH_NET_REV_PROOF")
            ? Math.max(repNonTxn, compNonTxn)
            : Math.min(repNonTxn, compNonTxn)
          : repNonTxn ?? compNonTxn;
      const nonTxnFloor = isPureDerivOrFiPeer ? 0.20 : 0.30;
      if (watchNonTxn !== undefined && watchNonTxn < nonTxnFloor) {
        const refs = compNonTxn !== undefined && (repNonTxn === undefined || compNonTxn < repNonTxn)
          ? [...(nonTxnMixE ? [nonTxnMixE.ref] : []), ...nonTxnParts.flatMap((e) => entryRefs(e)), effRevBaseE!.ref]
          : [nonTxnMixE!.ref];
        pushCheck(
          "EXCH_WATCH_LOW_NON_TXN_MIX",
          `Elevated Trading-Volume Cyclicality Watch (Non-Transaction Mix < ${(nonTxnFloor * 100).toFixed(0)}%) (${pc.label})`,
          `>= ${(nonTxnFloor * 100).toFixed(1)}%`,
          watchNonTxn,
          "PERCENT",
          "WARNING",
          `Non-Transaction / Recurring mix (${(watchNonTxn * 100).toFixed(1)}%) is below ${(nonTxnFloor * 100).toFixed(0)}% peer floor — earnings heavily exposed to trading volume cyclicality.`,
          refs,
        );
      }

      const repEbitMgn = ebitMgnE?.value;
      const compEbitMgn = ebitE && effRevBaseE && !revInv && ebitE.ccy === effRevBaseE.ccy ? ebitE.value / effRevBaseE.value : undefined;
      const watchEbitMgn =
        repEbitMgn !== undefined && compEbitMgn !== undefined
          ? periodFailedKeys.has("EXCH_EBIT_MARGIN_PROOF") || periodFailedKeys.has("EXCH_EBIT_BRIDGE_PROOF") || periodFailedKeys.has("EXCH_NET_REV_PROOF") || periodFailedKeys.has("EXCH_REV_MIX_PROOF")
            ? Math.max(repEbitMgn, compEbitMgn)
            : Math.min(repEbitMgn, compEbitMgn)
          : repEbitMgn ?? compEbitMgn;
      const ebitFloor = isMultiAssetTechPeer ? 0.35 : 0.45;
      if (watchEbitMgn !== undefined && watchEbitMgn < ebitFloor) {
        const refs = compEbitMgn !== undefined && (repEbitMgn === undefined || compEbitMgn < repEbitMgn)
          ? [...(ebitMgnE ? [ebitMgnE.ref] : []), ebitE!.ref, effRevBaseE!.ref]
          : [ebitMgnE!.ref];
        pushCheck(
          "EXCH_WATCH_LOW_EBIT_MARGIN",
          `Compressed Exchange Operating (EBIT) Margin Watch (< ${(ebitFloor * 100).toFixed(0)}%) (${pc.label})`,
          `>= ${(ebitFloor * 100).toFixed(1)}%`,
          watchEbitMgn,
          "PERCENT",
          "WARNING",
          `Operating Margin (${(watchEbitMgn * 100).toFixed(1)}%) fell below ${(ebitFloor * 100).toFixed(0)}% institutional exchange peer floor.`,
          refs,
        );
      }

      const repEbitdaMgn = ebitdaMgnE?.value;
      const compEbitdaMgn = ebitdaE && effRevBaseE && !revInv && ebitdaE.ccy === effRevBaseE.ccy ? ebitdaE.value / effRevBaseE.value : undefined;
      const watchEbitdaMgn =
        repEbitdaMgn !== undefined && compEbitdaMgn !== undefined
          ? periodFailedKeys.has("EXCH_EBITDA_MARGIN_PROOF") || periodFailedKeys.has("EXCH_EBITDA_BRIDGE_PROOF") || periodFailedKeys.has("EXCH_NET_REV_PROOF")
            ? Math.max(repEbitdaMgn, compEbitdaMgn)
            : Math.min(repEbitdaMgn, compEbitdaMgn)
          : repEbitdaMgn ?? compEbitdaMgn;
      const ebitdaFloor = isMultiAssetTechPeer ? 0.42 : 0.50;
      if (watchEbitdaMgn !== undefined && watchEbitdaMgn < ebitdaFloor) {
        const refs = compEbitdaMgn !== undefined && (repEbitdaMgn === undefined || compEbitdaMgn < repEbitdaMgn)
          ? [...(ebitdaMgnE ? [ebitdaMgnE.ref] : []), ebitdaE!.ref, effRevBaseE!.ref]
          : [ebitdaMgnE!.ref];
        pushCheck(
          "EXCH_WATCH_LOW_EBITDA_MARGIN",
          `Compressed Adjusted EBITDA Margin Watch (< ${(ebitdaFloor * 100).toFixed(0)}%) (${pc.label})`,
          `>= ${(ebitdaFloor * 100).toFixed(1)}%`,
          watchEbitdaMgn,
          "PERCENT",
          "WARNING",
          `Adjusted EBITDA Margin (${(watchEbitdaMgn * 100).toFixed(1)}%) fell below ${(ebitdaFloor * 100).toFixed(0)}% institutional exchange peer floor.`,
          refs,
        );
      }

      const repFcfConv = fcfConvE?.value;
      const compFcfConv = effFcfE && ebitdaE && ebitdaE.value > 0 && effFcfE.ccy === ebitdaE.ccy ? effFcfE.value / ebitdaE.value : undefined;
      const watchFcfConv =
        repFcfConv !== undefined && compFcfConv !== undefined
          ? periodFailedKeys.has("EXCH_FCF_CONVERSION_PROOF") || periodFailedKeys.has("EXCH_OCF_FCF_BRIDGE_PROOF") || periodFailedKeys.has("EXCH_EBITDA_BRIDGE_PROOF")
            ? Math.max(repFcfConv, compFcfConv)
            : Math.min(repFcfConv, compFcfConv)
          : repFcfConv ?? compFcfConv;
      if (watchFcfConv !== undefined && watchFcfConv < 0.65) {
        const refs = compFcfConv !== undefined && (repFcfConv === undefined || compFcfConv < repFcfConv)
          ? [...(fcfConvE ? [fcfConvE.ref] : []), effFcfE!.ref, ebitdaE!.ref]
          : [fcfConvE!.ref];
        pushCheck(
          "EXCH_WATCH_LOW_FCF_CONVERSION",
          `Low Free Cash Flow Conversion Watch (< 65.0%) (${pc.label})`,
          ">= 65.00%",
          watchFcfConv,
          "PERCENT",
          "WARNING",
          `FCF Conversion (${(watchFcfConv * 100).toFixed(1)}%) is below 65.0% — watch clearing-tech capex spikes or working-capital drag.`,
          refs,
        );
      }

      const repLev = netLevE?.value;
      const compLev = !isAmbiguousYtd && effNetDebtE && ebitdaE && ebitdaE.value > 0 && effNetDebtE.ccy === ebitdaE.ccy ? effNetDebtE.value / (ebitdaE.value * annFactor) : undefined;
      const watchLev =
        repLev !== undefined && compLev !== undefined
          ? periodFailedKeys.has("EXCH_NET_LEVERAGE_PROOF") || periodFailedKeys.has("EXCH_NET_DEBT_PROOF") || periodFailedKeys.has("EXCH_EBITDA_BRIDGE_PROOF")
            ? Math.min(repLev, compLev)
            : Math.max(repLev, compLev)
          : repLev ?? compLev;
      if (watchLev !== undefined && watchLev > 3.5) {
        const refs = compLev !== undefined && (repLev === undefined || compLev > repLev)
          ? [...(netLevE ? [netLevE.ref] : []), ...(netDebtE ? [netDebtE.ref] : [debtE!.ref, cashE!.ref]), ebitdaE!.ref]
          : [netLevE!.ref];
        pushCheck(
          "EXCH_WATCH_HIGH_NET_LEVERAGE",
          `Elevated Corporate Net Leverage Watch (> 3.5x) (${pc.label})`,
          "<= 3.50x",
          watchLev,
          "MULTIPLE",
          "WARNING",
          `Corporate Net Leverage (${watchLev.toFixed(2)}x) exceeds 3.5x institutional exchange M&A / credit threshold.`,
          refs,
        );
      }

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        moneyTol,
        advContracts: advE?.value,
        notionalAdv: notionalAdvE?.value,
        notionalAdvCcy: notionalAdvE?.ccy,
        tradingDays: daysE?.value,
        totalContracts: totVolE?.value,
        rpc: rpcE?.value,
        rpcCcy: rpcE?.ccy,
        notionalVolume: notionalE?.value,
        notionalVolumeCcy: notionalE?.ccy,
        captureYieldBps: capYieldE?.value,
        clearingTxnRev: clrRevE?.value,
        clearingTxnRevCcy: clrRevE?.ccy,
        marketDataRev: mdRevE?.value,
        marketDataRevCcy: mdRevE?.ccy,
        listingsRev: listRevE?.value,
        listingsRevCcy: listRevE?.ccy,
        marketTechRev: techRevE?.value,
        marketTechRevCcy: techRevE?.ccy,
        otherRev: othRevE?.value,
        otherRevCcy: othRevE?.ccy,
        grossRevenue: grossRevE?.value,
        grossRevenueCcy: grossRevE?.ccy,
        txnBasedExp: txnExpE ? expenseOutflow(txnExpE) : undefined,
        txnBasedExpCcy: txnExpE?.ccy,
        netRevenue: netRevE?.value,
        netRevenueCcy: netRevE?.ccy,
        nonTxnMixPct: repNonTxn ?? compNonTxn,
        begListedCos: begListE?.value,
        newListings: newListE?.value,
        delistings: delistE?.value,
        endListedCos: endListE?.value,
        begOpenInterest: begOiE?.value,
        endOpenInterest: endOiE?.value,
        compExpense: compE ? expenseOutflow(compE) : undefined,
        compExpenseCcy: compE?.ccy,
        techCommExpense: techCommE ? expenseOutflow(techCommE) : undefined,
        techCommExpenseCcy: techCommE?.ccy,
        daExpense: daOutVal,
        daExpenseCcy: daE?.ccy,
        sbcExpense: sbcOutVal,
        sbcExpenseCcy: sbcE?.ccy,
        otherOpex: otherOpexSignedOut,
        otherOpexCcy: otherOpexE?.ccy,
        totalOpex: totOpexE ? expenseOutflow(totOpexE) : undefined,
        totalOpexCcy: totOpexE?.ccy,
        ebit: ebitE?.value,
        ebitCcy: ebitE?.ccy,
        ebitMarginPct: repEbitMgn ?? compEbitMgn,
        adjEbitda: ebitdaE?.value,
        adjEbitdaCcy: ebitdaE?.ccy,
        adjEbitdaMarginPct: repEbitdaMgn ?? compEbitdaMgn,
        adjNetIncome: adjNiE?.value,
        adjNetIncomeCcy: adjNiE?.ccy,
        ocf: ocfE?.value,
        ocfCcy: ocfE?.ccy,
        capex: capexE ? Math.abs(capexE.value) : undefined,
        capexCcy: capexE?.ccy,
        fcf: effFcfE?.value,
        fcfCcy: effFcfE?.ccy,
        fcfMarginPct: fcfMgnE?.value ?? (effFcfE && effRevBaseE && !revInv && effFcfE.ccy === effRevBaseE.ccy ? effFcfE.value / effRevBaseE.value : undefined),
        fcfConversionPct: repFcfConv ?? compFcfConv,
        totalDebt: debtE?.value,
        totalDebtCcy: debtE?.ccy,
        cashEquiv: cashE?.value,
        cashEquivCcy: cashE?.ccy,
        netDebt: effNetDebtE?.value,
        netDebtCcy: effNetDebtE?.ccy,
        netLeverageX: repLev ?? compLev,
        clearingMarginDeposits: clrMarginE?.value,
        clearingMarginDepositsCcy: clrMarginE?.ccy,
        guarantyFund: gFundE?.value,
        guarantyFundCcy: gFundE?.ccy,
        totalSafeguardPool: safePoolE?.value,
        totalSafeguardPoolCcy: safePoolE?.ccy,
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: ExchAuditReport["overallStatus"] =
    schedule.length === 0 || (passCount === 0 && warningCount === 0 && failCount === 0)
      ? "INCOMPLETE"
      : failCount > 0
        ? "FAIL"
        : warningCount > 0
          ? "WARNING"
          : "PASS";

  const latest = schedule[schedule.length - 1];
  const latestWith = <T>(getter: (s: ExchPeriodSchedule) => T | undefined): T | undefined => {
    for (let i = schedule.length - 1; i >= 0; i--) {
      const v = getter(schedule[i]!);
      if (v !== undefined) return v;
    }
    return undefined;
  };

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    overallStatus,
    passCount,
    warningCount,
    failCount,
    checks,
    schedule,
    metrics: {
      periodCount: schedule.length,
      primaryCurrency: latest?.currency ?? userCcy ?? "USD",
      latestAdvContracts: latestWith((s) => s.advContracts),
      latestRpc: latestWith((s) => s.rpc),
      latestRpcCurrency: latestWith((s) => (s.rpc !== undefined ? s.rpcCcy ?? s.currency : undefined)),
      latestGrossRevenue: latestWith((s) => s.grossRevenue),
      latestGrossRevenueCurrency: latestWith((s) => (s.grossRevenue !== undefined ? s.grossRevenueCcy ?? s.currency : undefined)),
      latestNetRevenue: latestWith((s) => s.netRevenue),
      latestNetRevenueCurrency: latestWith((s) => (s.netRevenue !== undefined ? s.netRevenueCcy ?? s.currency : undefined)),
      latestNonTxnMixPct: latestWith((s) => s.nonTxnMixPct),
      latestEbit: latestWith((s) => s.ebit),
      latestEbitCurrency: latestWith((s) => (s.ebit !== undefined ? s.ebitCcy ?? s.currency : undefined)),
      latestEbitMarginPct: latestWith((s) => s.ebitMarginPct),
      latestAdjEbitda: latestWith((s) => s.adjEbitda),
      latestAdjEbitdaCurrency: latestWith((s) => (s.adjEbitda !== undefined ? s.adjEbitdaCcy ?? s.currency : undefined)),
      latestAdjEbitdaMarginPct: latestWith((s) => s.adjEbitdaMarginPct),
      latestFcf: latestWith((s) => s.fcf),
      latestFcfCurrency: latestWith((s) => (s.fcf !== undefined ? s.fcfCcy ?? s.currency : undefined)),
      latestFcfConversionPct: latestWith((s) => s.fcfConversionPct),
      latestNetDebt: latestWith((s) => s.netDebt),
      latestNetDebtCurrency: latestWith((s) => (s.netDebt !== undefined ? s.netDebtCcy ?? s.currency : undefined)),
      latestNetLeverageX: latestWith((s) => s.netLeverageX),
      latestEndListedCos: latestWith((s) => s.endListedCos),
      latestTotalSafeguardPool: latestWith((s) => s.totalSafeguardPool),
      latestSafeguardPoolCurrency: latestWith((s) => (s.totalSafeguardPool !== undefined ? s.currency : undefined)),
    },
    warnings,
  };
}

export function buildExchangesMarketInfraAuditMemoMarkdown(
  report: ExchAuditReport,
  meta?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.primaryCurrency;
  const lines: string[] = [
    `# Crossfoot Institutional Financial Exchanges, Clearinghouses & Market Infrastructure Audit Memo`,
    ``,
    `- **Workbook:** \`${report.sourceName}\``,
  ];
  if (meta?.clientName) lines.push(`- **Client / Target:** ${meta.clientName}`);
  if (meta?.engagementPeriod) lines.push(`- **Engagement Period:** ${meta.engagementPeriod}`);
  if (meta?.preparedBy) lines.push(`- **Prepared By:** ${meta.preparedBy}`);
  if (meta?.reviewer) lines.push(`- **Reviewer:** ${meta.reviewer}`);
  lines.push(
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail across ${m.periodCount} periods)`,
    `- **Latest ADV / RPC:** ${m.latestAdvContracts !== undefined ? formatExchCount(m.latestAdvContracts) : "N/A"} / ${m.latestRpc !== undefined ? formatExchMoney(m.latestRpc, m.latestRpcCurrency ?? ccy) : "N/A"}`,
    `- **Latest Net Revenue / Non-Txn Mix:** ${m.latestNetRevenue !== undefined ? formatExchMoney(m.latestNetRevenue, m.latestNetRevenueCurrency ?? ccy) : m.latestGrossRevenue !== undefined ? formatExchMoney(m.latestGrossRevenue, m.latestGrossRevenueCurrency ?? ccy) : "N/A"} / ${m.latestNonTxnMixPct !== undefined ? `${(m.latestNonTxnMixPct * 100).toFixed(1)}%` : "N/A"}`,
    `- **Latest EBIT Margin / Adj. EBITDA Margin:** ${m.latestEbitMarginPct !== undefined ? `${(m.latestEbitMarginPct * 100).toFixed(1)}%` : "N/A"} / ${m.latestAdjEbitdaMarginPct !== undefined ? `${(m.latestAdjEbitdaMarginPct * 100).toFixed(1)}%` : "N/A"}`,
    `- **Latest FCF Conversion / Net Leverage:** ${m.latestFcfConversionPct !== undefined ? `${(m.latestFcfConversionPct * 100).toFixed(1)}%` : "N/A"} / ${m.latestNetLeverageX !== undefined ? `${m.latestNetLeverageX.toFixed(2)}x` : "N/A"}`,
    ``,
    `## Verification Findings`,
    ``,
  );
  if (report.checks.length === 0) {
    lines.push(`No financial exchange or clearinghouse schedules detected.`);
  } else {
    for (const c of report.checks) {
      const tag = c.status === "FAIL" ? "[RED]" : c.status === "WARNING" ? "[AMBER]" : "[GREEN]";
      lines.push(`- **${tag} ${c.id} — ${c.label}:** ${c.detail}`);
    }
  }
  return lines.join("\n") + "\n";
}
