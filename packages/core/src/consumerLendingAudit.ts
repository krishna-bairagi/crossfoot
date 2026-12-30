/**
 * Crossfoot v8.7.0 — HISTORIC Commercial Engine #65 (1,000 CANONICAL EXCEL FUNCTIONS MILESTONE!):
 * Institutional Consumer Lending, BNPL, Specialty Finance & Credit Card Issuers Audit Engine.
 *
 * Audits Capital One (COF), Synchrony Financial (SYF), Discover (DFS), Affirm (AFRM), SoFi Technologies (SOFI), Ally Financial (ALLY), American Express (AXP), Upstart (UPST), OneMain (OMF) & Bread Financial (BFH):
 *  1. BNPL / Origination Fee Revenue Proof: Loan Originations / GMV × MDR / Origination Fee % = Origination / Merchant Revenue (`LEND_BNPL_MDR_PROOF`)
 *  2. Loan Portfolio Receivables Rollforward Proof: Beg Loans + Originations − Principal Repayments − Charge-Offs = Ending Loans (`LEND_LOAN_ROLLFORWARD_PROOF`)
 *  3. Series-Grouped Loan Receivables Carryforward Proof: Prior Ending Loans = Current Beginning Loans (`LEND_LOAN_CARRYFORWARD_PROOF`)
 *  4. Portfolio Yield / Weighted Avg APR Proof: Annualized Interest & Fee Income / Avg (or Ending) Loans = Portfolio Yield (%) (`LEND_PORTFOLIO_YIELD_PROOF`)
 *  5. Cost of Funds Proof: Annualized Funding / Interest Expense / Avg (or Ending) Debt & Deposits = Cost of Funds (%) (`LEND_COF_PROOF`)
 *  6. Net Charge-Off (NCO) Bridge Proof: Gross Charge-Offs − Recoveries = Net Charge-Offs (`LEND_NCO_BRIDGE_PROOF`)
 *  7. Net Charge-Off (NCO) Rate Proof: Annualized Net Charge-Offs / Avg (or Ending) Loans = NCO Rate (%) (`LEND_NCO_RATE_PROOF`)
 *  8. 30+ Day Delinquency Rate Proof: 30+ DPD Delinquent Loans / Ending Loans = 30+ Day Delinquency Rate (%) (`LEND_DELINQ_30_PROOF`)
 *  9. CECL Allowance Coverage Ratio Proof: CECL Allowance for Credit Losses / Ending Loans = Allowance Coverage (%) (`LEND_CECL_COVERAGE_PROOF`)
 * 10. CECL Reserve Coverage of Annualized NCOs Proof: CECL Allowance / Annualized NCOs = Reserve-to-NCO Multiple (×) (`LEND_RESERVE_TO_NCO_PROOF`)
 * 11. Risk-Adjusted Margin (RLTC / Net Credit Margin) Proof: Portfolio Yield − Cost of Funds − NCO Rate = Risk-Adjusted Margin (%) (`LEND_RISK_ADJ_MARGIN_PROOF`)
 * 12. Operating Efficiency Ratio Proof: Non-Interest Operating Expenses / Total Net Revenue = Efficiency Ratio (%) (`LEND_EFFICIENCY_PROOF`)
 * + 5 Independent AMBER Institutional Risk Watches:
 *   - Elevated Net Charge-Off Rate (> 6.0%) (`LEND_WATCH_HIGH_NCO`)
 *   - Elevated 30+ Day Delinquency Rate (> 5.0%) (`LEND_WATCH_HIGH_DELINQ_30`)
 *   - Thin CECL Reserve-to-NCO Coverage (< 1.25x) (`LEND_WATCH_THIN_CECL_COVERAGE`)
 *   - Thin Risk-Adjusted Credit Margin (< 4.0%) (`LEND_WATCH_THIN_RISK_ADJ_MARGIN`)
 *   - Elevated Operating Efficiency Ratio (> 60.0%) (`LEND_WATCH_HIGH_EFFICIENCY`)
 */

import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";

export type LendCheckUnit = "CURRENCY" | "PERCENT" | "MULTIPLE";
export type LendCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface LendCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface LendAuditCheck {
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
  unit: LendCheckUnit;
  status: LendCheckStatus;
  detail: string;
  refs: LendCellRef[];
}

export interface LendPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  // Originations & Loan Rollforward
  originations?: number;
  originationsCcy?: string;
  mdrFeePct?: number;
  originationRev?: number;
  originationRevCcy?: string;
  begLoans?: number;
  begLoansCcy?: string;
  repayments?: number;
  repaymentsCcy?: string;
  endLoans?: number;
  endLoansCcy?: string;
  avgLoans?: number;
  avgLoansCcy?: string;
  // Yield, Funding & Credit Quality
  interestFeeIncome?: number;
  interestFeeIncomeCcy?: string;
  portfolioYieldPct?: number;
  interestExpense?: number;
  interestExpenseCcy?: string;
  fundingBase?: number;
  fundingBaseCcy?: string;
  costOfFundsPct?: number;
  grossChargeOffs?: number;
  grossChargeOffsCcy?: string;
  recoveries?: number;
  recoveriesCcy?: string;
  netChargeOffs?: number;
  netChargeOffsCcy?: string;
  ncoRatePct?: number;
  delinq30Loans?: number;
  delinq30LoansCcy?: string;
  delinq30Pct?: number;
  ceclAllowance?: number;
  ceclAllowanceCcy?: string;
  ceclCoveragePct?: number;
  reserveToNco?: number;
  riskAdjMarginPct?: number;
  // P&L Efficiency
  totalNetRev?: number;
  totalNetRevCcy?: string;
  nonIntOpex?: number;
  nonIntOpexCcy?: string;
  efficiencyRatioPct?: number;
  moneyTol: number;
}

export interface LendAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestOriginations?: number;
  latestOriginationsCurrency?: string;
  latestEndLoans?: number;
  latestEndLoansCurrency?: string;
  latestPortfolioYieldPct?: number;
  latestCostOfFundsPct?: number;
  latestNcoRatePct?: number;
  latestDelinq30Pct?: number;
  latestCeclCoveragePct?: number;
  latestReserveToNco?: number;
  latestRiskAdjMarginPct?: number;
  latestEfficiencyRatioPct?: number;
  latestCurrency?: string;
}

export interface LendAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: LendAuditMetrics;
  schedule: LendPeriodSchedule[];
  checks: LendAuditCheck[];
  warnings: string[];
}

export interface LendAuditOptions {
  materiality?: number;
  currency?: string;
}

const CCY_SYMBOLS: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  CHF: "CHF ",
  CAD: "C$",
  AUD: "A$",
  NZD: "NZ$",
  JPY: "¥",
  KRW: "₩",
  CNY: "CN¥",
  SGD: "S$",
  HKD: "HK$",
  BRL: "R$",
  MXN: "MX$",
  INR: "₹",
  DKK: "DKK ",
  SEK: "SEK ",
  NOK: "NOK ",
};

const CCY_TOK =
  "(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\\$|CN¥|[$€£¥₹₩]|\\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\\b)";

export function formatLendMoney(val: number, ccy = "USD"): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  if (ccy === "JPY" || ccy === "KRW") return `${sign}${sym}${Math.round(abs).toLocaleString("en-US")}`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function colToLetter(col: number): string {
  let s = "";
  let c = col;
  while (c > 0) {
    const r = (c - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s;
}

function inferCurrencyFromText(text: string): string | undefined {
  const t = text;
  if (/\bEUR\b|€/i.test(t)) return "EUR";
  if (/\bGBP\b|£/i.test(t)) return "GBP";
  if (/\bCHF\b/i.test(t)) return "CHF";
  if (/\bDKK\b/i.test(t)) return "DKK";
  if (/\bSEK\b/i.test(t)) return "SEK";
  if (/\bNOK\b/i.test(t)) return "NOK";
  if (/\bINR\b|₹/i.test(t)) return "INR";
  if (/\bJPY\b|¥/i.test(t)) return "JPY";
  if (/\bKRW\b|₩/i.test(t)) return "KRW";
  if (/\b(?:CNY|RMB)\b|CN¥/i.test(t)) return "CNY";
  if (/\bCAD\b|(?<![A-Za-z])C\$/i.test(t)) return "CAD";
  if (/\bAUD\b|(?<![A-Za-z])A\$/i.test(t)) return "AUD";
  if (/\bSGD\b|(?<![A-Za-z])S\$/i.test(t)) return "SGD";
  if (/\bHKD\b|(?<![A-Za-z])HK\$/i.test(t)) return "HKD";
  if (/\bNZD\b|(?<![A-Za-z])NZ\$/i.test(t)) return "NZD";
  if (/\bMXN\b|(?<![A-Za-z])MX\$/i.test(t)) return "MXN";
  if (/\bBRL\b|(?<![A-Za-z])R\$/i.test(t)) return "BRL";
  if (/\bUSD\b|(?<![A-Za-z])US\$|\$/i.test(t)) return "USD";
  return undefined;
}

function inferCurrencyFromNumFmt(numFmt?: string): string | undefined {
  if (!numFmt) return undefined;
  const cleaned = numFmt.replace(/\[(?:Black|Blue|Cyan|Green|Magenta|Red|White|Yellow)\]/gi, "");
  const m = cleaned.match(/\[\$([^-\]]+)/);
  if (m) return inferCurrencyFromText(m[1]!);
  if (/€/.test(cleaned)) return "EUR";
  if (/£/.test(cleaned)) return "GBP";
  if (/¥/.test(cleaned)) return "JPY";
  if (/₹/.test(cleaned)) return "INR";
  if (/₩/.test(cleaned)) return "KRW";
  if (/\$/.test(cleaned)) return "USD";
  return undefined;
}

function cellHasRealPercentFmt(cell?: XlsxCellModel): boolean {
  if (!cell?.numFmt) return false;
  return /%/.test(cell.numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, ""));
}

function cellEffectiveValue(cell?: XlsxCellModel): string | number | boolean | null | undefined {
  if (!cell) return undefined;
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

function cellErrorCode(cell?: XlsxCellModel): string | null {
  if (!cell) return null;
  if (cell.staleCheckStatus === "EVAL_ERROR") return String(cell.evaluatedValue ?? cell.cachedValue ?? "#ERROR!");
  if (cell.rawType === "error") return String(cell.evaluatedValue ?? cell.cachedValue ?? "#ERR");
  const v = cellEffectiveValue(cell);
  if (typeof v === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!)$/i.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  return null;
}

interface ParsedCellNum {
  value?: number;
  isZeroDash?: boolean;
  hadPercentSign?: boolean;
  hadBps?: boolean;
  inlineScale?: number;
  currency?: string;
}

function parseNumericWithCurrency(cell?: XlsxCellModel): ParsedCellNum {
  if (!cell) return {};
  const v = cellEffectiveValue(cell);
  const nfCcy = inferCurrencyFromNumFmt(cell.numFmt);
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, currency: nfCcy };
  }
  if (typeof v === "string") {
    const trimmed = v.trim();
    if (!trimmed) return {};
    if (/^[-–—]$/.test(trimmed)) return { value: 0, isZeroDash: true, currency: nfCcy };
    const hadPercentSign = trimmed.includes("%");
    const hadBps = /(?:\b|(?<=\d))bps\b/i.test(trimmed);
    const strCcy = inferCurrencyFromText(trimmed) ?? nfCcy;
    // RT77-08: Strip currency symbols/codes BEFORE accounting-parentheses conversion so `$(8,000)` and `USD (8,000)` parse cleanly!
    let s = trimmed
      .replace(/CN¥/g, "")
      .replace(/(?:US|HK|NZ|MX|C|A|R|S)\$/g, "")
      .replace(/(?:\b|(?<=\d))bps\b/gi, "")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR|yrs?|years?)\b/gi, "")
      .replace(/[$€£¥₹₩]/g, "")
      .trim()
      .replace(/^\((.+)\)$/, "-$1")
      .replace(/(?<=\d)\s*[x×]\s*$/i, "")
      .replace(/[,%\s]/g, "");
    let inlineScale: number | undefined;
    if (/trillions?$|tn$|t$/i.test(s)) {
      inlineScale = 1e12;
      s = s.replace(/(?:trillions?|tn|t)$/i, "");
    } else if (/billions?$|bn$|b$/i.test(s)) {
      inlineScale = 1e9;
      s = s.replace(/(?:billions?|bn|b)$/i, "");
    } else if (/millions?$|mm$|mn$|m$/i.test(s)) {
      inlineScale = 1e6;
      s = s.replace(/(?:millions?|mm|mn|m)$/i, "");
    } else if (/thousands?$|k$/i.test(s)) {
      inlineScale = 1e3;
      s = s.replace(/(?:thousands?|k)$/i, "");
    }
    if (/^[+-]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(s)) {
      const n = Number(s);
      if (Number.isFinite(n)) {
        return {
          value: inlineScale !== undefined ? n * inlineScale : n,
          hadPercentSign,
          hadBps,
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
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|tn|T)\\b|\\bin\\s+trillions?\\b|\\(\\s*in\\s+trillions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:trillions?|tn|T)\\b`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:billions?|bn|B)\\b|\\bin\\s+billions?\\b|\\(\\s*in\\s+billions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:billions?|bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:millions?|mm|mn|M)\\b|\\bin\\s+millions?\\b|\\(\\s*in\\s+millions?\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:millions?|mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:thousands?|'?000s?|K)\\b|\\bin\\s+thousands?\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|INR|CAD|AUD)\\s*(?:thousands?|K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

interface PeriodKindInfo {
  kind: "FY" | "LTM" | "Q" | "H" | "YTD" | "OTHER";
  year: number;
  sub: number;
  months: number;
  monthsAmbiguous?: boolean;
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
  const q1 = s.match(/\bQ([1-4])\s*['’]?(?:FY\s*)?(\d{2,4})\b/i) ?? s.match(/\b(?:FY\s*)?(\d{2,4})\s*[-/ ]?\s*Q([1-4])\b/i);
  if (q1) {
    const isQFirst = /^Q/i.test(q1[0]);
    const q = Number(isQFirst ? q1[1] : q1[2]);
    const yRaw = Number(isQFirst ? q1[2] : q1[1]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { kind: "Q", year, sub: q, months: 3 };
  }
  const hFirst = s.match(/\b(?:([12])H|H([12]))\s*['’]?(?:FY\s*)?(\d{2,4})\b/i);
  if (hFirst) {
    const h = Number(hFirst[1] ?? hFirst[2]);
    const yRaw = Number(hFirst[3]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { kind: "H", year, sub: h, months: 6 };
  }
  const hSecond = s.match(/\b(?:FY\s*)?(\d{2,4})\s*[-/ ]?\s*(?:([12])H|H([12]))\b/i);
  if (hSecond) {
    const yRaw = Number(hSecond[1]);
    const h = Number(hSecond[2] ?? hSecond[3]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { kind: "H", year, sub: h, months: 6 };
  }
  // RT77-05: Support "Quarter Ended ..." (3M) AND derive `sub` from explicit date so consecutive 10-Q headers carryforward cleanly!
  const qEnded = s.match(/\bquarter\s+ended\b.*?((?:19|20)\d{2})\b/i);
  if (qEnded) {
    const dp = parseExplicitDateParts(s);
    const year = dp ? dp.y : Number(qEnded[1]);
    const sub = dp ? Math.ceil(dp.m / 3) : 1;
    return { kind: "Q", year, sub, months: 3 };
  }
  const mEnded = s.match(/\b(three|3|six|6|nine|9|twelve|12)\s*months?\s+ended\b.*?((?:19|20)\d{2})\b/i);
  if (mEnded) {
    const tok = mEnded[1]!.toLowerCase();
    const mos = tok === "three" || tok === "3" ? 3 : tok === "six" || tok === "6" ? 6 : tok === "nine" || tok === "9" ? 9 : 12;
    const dp = parseExplicitDateParts(s);
    const year = dp ? dp.y : Number(mEnded[2]);
    const sub =
      mos === 12
        ? 0
        : mos === 3
          ? dp
            ? Math.ceil(dp.m / 3)
            : 1
          : mos === 6
            ? dp
              ? dp.m <= 6
                ? 1
                : 2
              : 1
            : dp
              ? dp.m
              : 1;
    return { kind: mos === 3 ? "Q" : mos === 6 ? "H" : mos === 9 ? "YTD" : "FY", year, sub, months: mos };
  }
  const mShort = s.match(/\b(3M|6M|9M|YTD)\s*['’]?(\d{2,4})\b/i);
  if (mShort) {
    const tok = mShort[1]!.toUpperCase();
    const yRaw = Number(mShort[2]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    if (tok === "YTD") {
      const dp = parseExplicitDateParts(s);
      if (dp) return { kind: "YTD", year: dp.y, sub: dp.m, months: dp.m };
      return { kind: "YTD", year, sub: 1, months: 0, monthsAmbiguous: true };
    }
    const mos = tok === "3M" ? 3 : tok === "6M" ? 6 : 9;
    return { kind: mos === 3 ? "Q" : mos === 6 ? "H" : "YTD", year, sub: 1, months: mos };
  }
  const ltm = s.match(/\b(?:LTM|TTM)\s*['’]?(\d{2,4})[AEFP]?\b/i);
  if (ltm) {
    const yRaw = Number(ltm[1]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { kind: "LTM", year, sub: 0, months: 12 };
  }
  const fy = s.match(/\b(?:FY|CY)\s*['’]?(\d{2,4})[AEFP]?\b/i) ?? s.match(/\b((?:19|20)\d{2})[AEFP]?\b/);
  if (fy) {
    const yRaw = Number(fy[1]);
    const year = yRaw < 100 ? 2000 + yRaw : yRaw;
    return { kind: "FY", year, sub: 0, months: 12 };
  }
  return { kind: "OTHER", year: 0, sub: 0, months: 12 };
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
  if (!t || t.length > 60) return false;
  if (/\b(?:note|metric|item|line|description|account|category|total|variance|change|diff|delta|yoy|qoq|bps)\b/i.test(t)) return false;
  if (/^(?:FY|CY|LTM|TTM|3M|6M|9M|YTD)\s*['’]?\d{2,4}[AEFP]?$/i.test(t)) return true;
  if (/^(?:Q[1-4]|[12]H|H[12])\s*['’]?(?:FY\s*)?\d{2,4}[AEFP]?$/i.test(t)) return true;
  if (/^(?:19|20)\d{2}[AEFP]?$/i.test(t)) return true;
  if (/^(?:FY|CY)?\s*\d{2,4}\s*[-/ ]?\s*(?:Q[1-4]|[12]H|H[12])$/i.test(t)) return true;
  if (/^(?:(?:fiscal\s+)?year|three\s+months|six\s+months|nine\s+months|twelve\s+months|quarter)\s+ended\b/i.test(t)) return true;
  if (parseExplicitDateParts(t) !== null) return true;
  return false;
}

function areConsecutivePeriods(a: PeriodKindInfo, b: PeriodKindInfo): boolean {
  if (a.kind !== b.kind) return false;
  if (a.kind === "FY") return b.year === a.year + 1;
  if (a.kind === "Q") return (b.year === a.year && b.sub === a.sub + 1) || (b.year === a.year + 1 && a.sub === 4 && b.sub === 1);
  if (a.kind === "H") return (b.year === a.year && b.sub === a.sub + 1) || (b.year === a.year + 1 && a.sub === 2 && b.sub === 1);
  return false;
}

type LendKey =
  | "ORIGINATIONS"
  | "MDR_FEE_PCT"
  | "ORIGINATION_REV"
  | "BEG_LOANS"
  | "REPAYMENTS"
  | "END_LOANS"
  | "AVG_LOANS"
  | "INTEREST_FEE_INC"
  | "PORTFOLIO_YIELD_PCT"
  | "INTEREST_EXP"
  | "FUNDING_BASE"
  | "COF_PCT"
  | "GROSS_CHARGE_OFFS"
  | "RECOVERIES"
  | "NET_CHARGE_OFFS"
  | "NCO_RATE_PCT"
  | "DELINQ_30_LOANS"
  | "DELINQ_30_PCT"
  | "CECL_ALLOWANCE"
  | "CECL_COVERAGE_PCT"
  | "RESERVE_TO_NCO"
  | "RISK_ADJ_MARGIN_PCT"
  | "TOTAL_NET_REV"
  | "NON_INT_OPEX"
  | "EFFICIENCY_PCT";

interface ClassifiedLendRow {
  key: LendKey;
  priority: number;
  isGeneric?: boolean;
}

function classifyLendRow(rawLabel: string): ClassifiedLendRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 135) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|delta\s+vs|variance|intercompany|eliminations?)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b|\bbps\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isNonGaap = /\b(?:adjusted|non[- ]gaap)\b/i.test(l);
  const prio = isNonGaap ? 1 : isTotal ? 3 : 2;
  const hasMoneyScaleMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?|tn|bn|mm|mn|[TBMK])|\\bin\\s+(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|actuals?|exact|unscaled|%|bps|x|M|MM|Mn|B|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. BNPL / Loan Originations & MDR / Origination Fee (RT77-04: never put `\b` after `%`!)
  if (
    /\b(?:merchant\s+discount\s+rate|mdr\b|origination\s+fee\s*(?:rate\b|%)|merchant\s+fee\s*(?:rate\b|%))/i.test(l) &&
    !hasMoneyScaleMarker &&
    !/\b(?:revenues?|income|growth|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "MDR_FEE_PCT", priority: prio };
  }
  if (/\b(?:(?:merchant\s+network|origination\s+fee|bnpl\s+merchant|merchant\s+discount)\s+(?:revenues?|income))\b/i.test(lClean) && !hasPctMarker && !/\b(?:growth|yoy|qoq)\b/i.test(l)) {
    return { key: "ORIGINATION_REV", priority: prio };
  }
  if (
    /\b(?:(?:loan|bnpl|consumer|card|installment|gross)\s+originations?|new\s+loan\s+originations?|(?:bnpl\s+)?gmv|gross\s+merchandise\s+volume|(?:card\s+)?purchase\s+volume)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:fee|revenue|income|rate|growth|yoy|qoq|count|take\s+rate)\b/i.test(l)
  ) {
    return { key: "ORIGINATIONS", priority: prio };
  }

  // 2. Loan Receivables Rollforward (RT77-03 & RT77-13: add finance receivables & card member loans; exclude HFS/sold/transferred/acquired/securitized/count!)
  const loanNoun =
    "(?:loan\\s+receivables?|credit\\s+card\\s+receivables?|card\\s+member\\s+loans?|finance\\s+receivables?|consumer\\s+loans?|installment\\s+loans?|loans?\\s+held\\s+for\\s+investment|loans?)";
  if (
    new RegExp(`\\b(?:beginning|opening|starting)\\s+${loanNoun}\\b`, "i").test(lClean) &&
    !hasPctMarker &&
    !/\b(?:number\s+of|count|held[- ]for[- ]sale|hfs)\b/i.test(l)
  ) {
    return { key: "BEG_LOANS", priority: prio };
  }
  if (/\b(?:principal\s+(?:repayments?|payments?|paydowns?|collections?)|loan\s+(?:repayments?|paydowns?))\b/i.test(lClean) && !hasPctMarker && !/\b(?:rate|growth|yoy|qoq)\b/i.test(l)) {
    return { key: "REPAYMENTS", priority: prio };
  }
  if (
    new RegExp(`\\baverage\\s+${loanNoun}\\b`, "i").test(lClean) &&
    !hasPctMarker &&
    !/\b(?:yield|apr|rate|balance\s+per|number\s+of|count|held[- ]for[- ]sale|hfs)\b/i.test(l)
  ) {
    return { key: "AVG_LOANS", priority: prio };
  }
  if (
    new RegExp(`\\b(?:(?:ending|closing|total|gross|net)?\\s*${loanNoun})\\b`, "i").test(lClean) &&
    !hasPctMarker &&
    !/\b(?:beginning|opening|starting|average|origination|repayment|paydown|delinquent|past\s+due|dpd|charge[- ]?off|allowance|reserve|loss|provision|yield|apr|interest|fee|revenue|income|cost|growth|yoy|qoq|held[- ]for[- ]sale|hfs|sold|transferred|acquired|purchased|securitized|number\s+of|count|active\s+loans?)\b/i.test(
      l,
    )
  ) {
    const isHfiOrEnding = /\b(?:ending|closing|total|held\s+for\s+investment|hfi)\b/i.test(lClean);
    return { key: "END_LOANS", priority: isNonGaap ? 1 : isHfiOrEnding ? 3 : prio };
  }

  // 3. Portfolio Yield / APR, Cost of Funds & Risk-Adjusted Margin (RT77-01 & RT77-13)
  if (
    /\b(?:portfolio\s+yield|loan\s+yield|gross\s+yield|yield\s+on\s+loans?|weighted\s+avg\.?\s+apr|weighted\s+average\s+apr|interest\s+yield\s+on\s+loans?)\b/i.test(lClean) &&
    !hasMoneyScaleMarker &&
    !/\b(?:growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "PORTFOLIO_YIELD_PCT", priority: prio };
  }
  if (
    /\b(?:cost\s+of\s+funds(?:\s+rate)?|cost\s+of\s+deposits?(?:\s+rate)?|funding\s+cost(?:\s+rate)?|avg\.?\s+funding\s+rate)\b/i.test(lClean) &&
    !hasMoneyScaleMarker &&
    !/\b(?:growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "COF_PCT", priority: prio };
  }
  if (
    /\b(?:risk[- ]adjusted\s+(?:margin|yield|revenue\s+margin)|net\s+credit\s+margin|rltc\s+margin|revenue\s+less\s+transaction\s+costs?\s*(?:margin|%|as\s+%\s+of\s+gmv))/i.test(l) &&
    !hasMoneyScaleMarker &&
    !/\b(?:growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "RISK_ADJ_MARGIN_PCT", priority: prio };
  }
  // RT77-13: Rank loan-specific interest income strictly above generic "Total Interest Income" (which includes cash/securities)!
  if (
    /\b(?:interest\s+(?:and|&)\s+fee\s+income|loan\s+interest\s+income|interest\s+income\s+on\s+loans?|total\s+interest\s+income)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:expense|net\s+interest|margin|yield|growth)\b/i.test(l)
  ) {
    const isLoanSpecificInt = /\b(?:loan\s+interest|interest\s+income\s+on\s+loans?|interest\s+(?:and|&)\s+fee)\b/i.test(lClean);
    return { key: "INTEREST_FEE_INC", priority: isLoanSpecificInt ? prio + 2 : Math.min(prio, 2), isGeneric: !isLoanSpecificInt };
  }
  // RT77-01: NEVER let "Non-Interest Expense" / "Total Non-Interest Expense" match INTEREST_EXP!
  if (
    /\b(?:non[- ]interest\s+(?:operating\s+)?expenses?|operating\s+expenses?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:ratio|%|margin|growth)\b/i.test(l)
  ) {
    return { key: "NON_INT_OPEX", priority: prio, isGeneric: true };
  }
  if (
    /\b(?:(?:total\s+|funding\s+)?interest\s+expense|funding\s+costs?)\b/i.test(lClean) &&
    !/\bnon[- ]interest\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:rate|%|margin|growth)\b/i.test(l)
  ) {
    return { key: "INTEREST_EXP", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:average\s+|total\s+)?(?:interest[- ]bearing\s+liabilities?|funding\s+debt|debt\s+(?:and|&)\s+deposits?|warehouse\s+(?:and|&)\s+securitization\s+debt|funding\s+base))\b/i.test(lClean) && !hasPctMarker && !/\b(?:cost|rate|expense|yield)\b/i.test(l)) {
    return { key: "FUNDING_BASE", priority: prio };
  }

  // 4. Charge-Offs, Delinquencies & CECL Allowance Coverage (RT77-04 & RT77-13)
  if (/\b(?:(?:net\s+)?(?:principal\s+)?charge[- ]?off\s+rate|\bnco\s+rate|annualized\s+nco(?:\s+rate)?|net\s+loss\s+rate)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "NCO_RATE_PCT", priority: prio };
  }
  if (/\b(?:gross\s+(?:principal\s+)?charge[- ]?offs?|gross\s+credit\s+losses?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:rate|ratio|growth)\b/i.test(l)) {
    return { key: "GROSS_CHARGE_OFFS", priority: prio };
  }
  if (/\b(?:(?:credit\s+|loan\s+|charge[- ]?off\s+)?recoveries)\b/i.test(lClean) && !hasPctMarker && !/\b(?:rate|ratio|growth)\b/i.test(l)) {
    return { key: "RECOVERIES", priority: prio };
  }
  if (/\b(?:net\s+(?:principal\s+)?charge[- ]?offs?|\bncos?\b|net\s+credit\s+losses?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:rate|ratio|coverage|reserve|allowance|growth)\b/i.test(l)) {
    return { key: "NET_CHARGE_OFFS", priority: prio };
  }
  if (
    /\b(?:30\+?\s*(?:day|days|dpd)\s*(?:delinquenc(?:y|ies)|past\s+due)\s*(?:rate\b|%)|delinquency\s+rate\s*\(?30\+?(?:\s*days?)?\)?)/i.test(l) &&
    !hasMoneyScaleMarker &&
    !/\b(?:growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "DELINQ_30_PCT", priority: prio };
  }
  if (/\b(?:30\+?\s*(?:day|days|dpd)\s*(?:delinquent|past\s+due)\s*(?:loans?|receivables?|balances?)|delinquent\s+loans?\s*\(?30\+?\s*(?:days?|dpd)?\)?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:rate|ratio|growth)\b/i.test(l)) {
    return { key: "DELINQ_30_LOANS", priority: prio };
  }
  if (/\b(?:reserve\s+(?:coverage\s+of\s+|to\s+|\/\s*)ncos?|acl\s*\/\s*(?:annualized\s+)?ncos?|allowance\s+to\s+ncos?)\b/i.test(l) && !hasMoneyScaleMarker && !/\b(?:growth|change)\b/i.test(l)) {
    return { key: "RESERVE_TO_NCO", priority: prio };
  }
  if (
    /\b(?:(?:cecl\s+)?(?:allowance|reserve)\s+(?:coverage\b|ratio\b|%\s*of\s*loans?\b)|acl\s*(?:%|pct\b|ratio\b|%\s*of\s*loans?\b))/i.test(l) &&
    !hasMoneyScaleMarker &&
    !/\b(?:nco|growth|change|yoy|qoq)\b/i.test(l)
  ) {
    return { key: "CECL_COVERAGE_PCT", priority: prio };
  }
  if (/\b(?:(?:cecl\s+)?allowance\s+for\s+(?:credit|loan)\s+losses?|ending\s+(?:cecl\s+)?allowance|\bacl\b|loan\s+loss\s+reserves?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:coverage|ratio|provision|expense|build|release|growth|to\s+nco)\b/i.test(l)) {
    return { key: "CECL_ALLOWANCE", priority: prio };
  }

  // 5. Operating Efficiency Ratio
  if (/\b(?:(?:operating\s+)?efficiency\s+ratio)\b/i.test(lClean) && !hasMoneyScaleMarker && !/\b(?:growth|change|yoy|qoq)\b/i.test(l)) {
    return { key: "EFFICIENCY_PCT", priority: prio, isGeneric: true };
  }
  if (/\b(?:total\s+net\s+revenues?|total\s+revenues?|net\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:origination|merchant|interest\s+and\s+fee|cost|margin|ratio|growth)\b/i.test(l)) {
    return { key: "TOTAL_NET_REV", priority: isTotal ? 3 : prio, isGeneric: true };
  }

  return null;
}

const PCT_KEYS = new Set<LendKey>([
  "MDR_FEE_PCT",
  "PORTFOLIO_YIELD_PCT",
  "COF_PCT",
  "NCO_RATE_PCT",
  "DELINQ_30_PCT",
  "CECL_COVERAGE_PCT",
  "RISK_ADJ_MARGIN_PCT",
  "EFFICIENCY_PCT",
]);
const MONEY_KEYS = new Set<LendKey>([
  "ORIGINATIONS",
  "ORIGINATION_REV",
  "BEG_LOANS",
  "REPAYMENTS",
  "END_LOANS",
  "AVG_LOANS",
  "INTEREST_FEE_INC",
  "INTEREST_EXP",
  "FUNDING_BASE",
  "GROSS_CHARGE_OFFS",
  "RECOVERIES",
  "NET_CHARGE_OFFS",
  "DELINQ_30_LOANS",
  "CECL_ALLOWANCE",
  "TOTAL_NET_REV",
  "NON_INT_OPEX",
]);

const CORE_LEND_OPS_KEYS = new Set<LendKey>([
  "ORIGINATIONS",
  "MDR_FEE_PCT",
  "ORIGINATION_REV",
  "BEG_LOANS",
  "REPAYMENTS",
  "END_LOANS",
  "AVG_LOANS",
  "PORTFOLIO_YIELD_PCT",
  "COF_PCT",
  "GROSS_CHARGE_OFFS",
  "RECOVERIES",
  "NET_CHARGE_OFFS",
  "NCO_RATE_PCT",
  "DELINQ_30_LOANS",
  "DELINQ_30_PCT",
  "RESERVE_TO_NCO",
  "RISK_ADJ_MARGIN_PCT",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedLendRow;
  sectionMoneyScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonLendingSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const hasCoreLend = rows.some((r) => !r.classified.isGeneric && CORE_LEND_OPS_KEYS.has(r.classified.key));
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitLendBanner =
    /\b(?:capital\s+one|synchrony|discover\s+financial|affirm\b|sofi\b|ally\s+financial|american\s+express|upstart\b|onemain\b|bread\s+financial|bnpl\b|buy\s+now\s+pay\s+later|credit\s+card|consumer\s+lending|specialty\s+finance|auto\s+finance|installment\s+loans?|personal\s+loans?)\b/i.test(
      combined,
    );
  // RT77-09: Reject hard other sectors (Commercial Banks, Mortgage REITs, Auto Captive Floorplan, ASC 860 Trusts, Trade AR, Payments, Cloud, etc.)
  // while ALLOWING BHC card/consumer-lending supplements (COF/DFS/ALLY/AXP/SYF/SOFI) that include a CET1/RWA/LCR regulatory row!
  const isHardOtherSector =
    /\b(?:ar\s+aging|accounts\s+receivable\s+aging|trade\s+receivables?|tpv\b|interchange\s+fees?|compute\s+credits?|crpo\b|title\s*iv|enrollments?|tipping\s+fee|landfill|billable\s+hours?|crack\s+spread|reit\b|ffo\b|agency\s+r?mbs|mortgage[- ]backed|cmbs\b|prepayment\s+speed|\bcpr\b|commercial\s+(?:&|and)\s+industrial|c&i\s+loans?|commercial\s+real\s+estate\s+loans?|cre\s+loans?|commercial\s+loans?|dealer\s+floorplan|floorplan\s+receivables?|auto\s+lease\s+residual|securitization\s+trust|receivables\s+trust|loss\s+on\s+sale\s+of\s+receivables|supplier\s+finance|factored\s+receivables?|asm\b|prasm\b|medical\s+loss\s+ratio|aum\b|darts\b|revpar\b|wafer\s+asp|funded\s+backlog)\b/i.test(
      allDataText,
    );
  if (isHardOtherSector) return true;
  const hasBhcRegRow = /\b(?:cet1\b|basel\s*iii|tier\s*1\s+capital|risk[- ]weighted\s+assets?|rwa\b|nsfr\b|lcr\b)\b/i.test(allDataText);
  const hasStrongConsumerCardSignal =
    hasExplicitLendBanner ||
    /\b(?:credit\s+card|card\s+member|bnpl\b|merchant\s+discount\s+rate|\bmdr\b|installment\s+loans?|consumer\s+loans?|30\+?\s*(?:day|days|dpd)|risk[- ]adjusted\s+margin|purchase\s+volume|\bgmv\b)\b/i.test(
      allDataText,
    ) ||
    rows.some((r) => ["ORIGINATIONS", "MDR_FEE_PCT", "ORIGINATION_REV", "DELINQ_30_LOANS", "DELINQ_30_PCT", "RISK_ADJ_MARGIN_PCT", "RESERVE_TO_NCO"].includes(r.classified.key));
  if (hasBhcRegRow && !hasStrongConsumerCardSignal) return true;
  // Reject generic commercial bank sheets (NIM / Non-Performing Loans / Deposits without consumer/card/BNPL identity)
  const hasCommercialBankSignature = /\b(?:net\s+interest\s+margin|\bnim\b|non[- ]performing\s+loans?|\bnpls?\b|commercial\s+banking|wholesale\s+loans?)\b/i.test(allDataText);
  if (hasCommercialBankSignature && !hasStrongConsumerCardSignal) return true;
  if (!hasCoreLend && !hasExplicitLendBanner) return true;
  const hasUnmistakableLendKey = rows.some((r) =>
    ["ORIGINATIONS", "MDR_FEE_PCT", "BEG_LOANS", "END_LOANS", "GROSS_CHARGE_OFFS", "NET_CHARGE_OFFS", "NCO_RATE_PCT", "DELINQ_30_LOANS", "DELINQ_30_PCT", "PORTFOLIO_YIELD_PCT", "RISK_ADJ_MARGIN_PCT", "RESERVE_TO_NCO"].includes(r.classified.key),
  );
  if (!hasUnmistakableLendKey) return true;
  return false;
}

export function runConsumerLendingAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: LendAuditOptions,
): LendAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: LendAuditCheck[] = [];
  const schedule: LendPeriodSchedule[] = [];

  const userMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0
      ? opts.materiality
      : undefined;
  const userCcy = opts?.currency && /^[A-Z]{3}$/.test(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : undefined;
  let workbookCurrency = userCcy ?? "USD";
  let currencyDetected = Boolean(userCcy);

  const wb = input.xlsxModel;
  if (!wb) {
    return {
      sourceName,
      currency: workbookCurrency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { standardLabel: "Institutional Consumer Lending, BNPL & Credit Card Economics", periodCount: 0 },
      schedule,
      checks,
      warnings,
    };
  }

  let checkCounter = 0;

  for (const sheet of wb.sheets) {
    let maxRow = 0;
    let maxCol = 0;
    for (const c of sheet.cells.values()) {
      if (c.row > maxRow) maxRow = c.row;
      if (c.col > maxCol) maxCol = c.col;
    }
    if (maxRow === 0 || maxCol < 2) continue;

    // 1. Detect period header row
    let headerRow = -1;
    let labelCol = 1;
    let periodCols: Array<{ col: number; label: string }> = [];
    const scanMax = Math.min(maxRow, 20);
    for (let r = 1; r <= scanMax; r++) {
      const found: Array<{ col: number; label: string }> = [];
      for (let c = 1; c <= Math.min(maxCol, 40); c++) {
        const txt = getRowString(sheet, r, c);
        if (txt && isPeriodHeader(txt)) found.push({ col: c, label: txt });
      }
      if (found.length > periodCols.length) {
        periodCols = found;
        headerRow = r;
        labelCol = Math.max(1, found[0]!.col - 1);
      }
    }
    if (headerRow < 0 || periodCols.length === 0) continue;

    // 2. Gather banner text
    const bannerParts: string[] = [sheet.name];
    for (let r = 1; r <= headerRow; r++) {
      for (let c = 1; c <= Math.min(maxCol, 12); c++) {
        const s = getRowString(sheet, r, c);
        if (s) bannerParts.push(s);
      }
    }
    const bannerText = bannerParts.join(" ");
    const baseMoneyScale = inferMoneyScaleFromText(bannerText) ?? 1;
    const sheetCcy = userCcy ?? inferCurrencyFromText(bannerText);

    // 3. Extract classified rows with section scale & currency tracking
    let curMoneyScale = baseMoneyScale;
    let curCcy = sheetCcy ?? "USD";
    const extractedRows: ExtractedRow[] = [];
    const numericDataLabelParts: string[] = [];

    for (let r = headerRow + 1; r <= maxRow; r++) {
      let lbl = getRowString(sheet, r, labelCol);
      if (!lbl && labelCol > 1) lbl = getRowString(sheet, r, 1);
      if (!lbl) continue;

      let hasPeriodData = false;
      for (const pc of periodCols) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
        if (cell && (parseNumericWithCurrency(cell).value !== undefined || cellErrorCode(cell) !== null)) {
          hasPeriodData = true;
          break;
        }
      }
      if (!hasPeriodData) {
        const secM = inferMoneyScaleFromText(lbl);
        if (secM !== undefined) curMoneyScale = secM;
        const secC = inferCurrencyFromText(lbl);
        if (secC && !userCcy) curCcy = secC;
        continue;
      }

      numericDataLabelParts.push(lbl);
      const classified = classifyLendRow(lbl);
      if (classified) {
        extractedRows.push({
          row: r,
          label: lbl,
          classified,
          sectionMoneyScale: curMoneyScale,
          sectionCcy: curCcy,
        });
      }
    }

    if (extractedRows.length === 0) continue;
    if (isNonLendingSheet(sheet.name, bannerText, extractedRows, numericDataLabelParts.join(" "))) continue;

    // Consensus currency
    const cellCcyCounts = new Map<string, number>();
    for (const er of extractedRows) {
      for (const pc of periodCols) {
        const p = parseNumericWithCurrency(sheet.cells.get(`${colToLetter(pc.col)}${er.row}`));
        if (p.currency) cellCcyCounts.set(p.currency, (cellCcyCounts.get(p.currency) ?? 0) + 1);
      }
    }
    let consensusCcy: string | undefined;
    let bestCcyCount = 0;
    for (const [k, cnt] of cellCcyCounts) {
      if (cnt > bestCcyCount) {
        bestCcyCount = cnt;
        consensusCcy = k;
      }
    }
    const finalSheetCcy = userCcy ?? sheetCcy ?? consensusCcy ?? "USD";
    if (!currencyDetected && (sheetCcy || finalSheetCcy !== "USD")) {
      workbookCurrency = finalSheetCcy;
      currencyDetected = true;
    }

    // Domain-aware whole-percent voting (RT77-02: Efficiency Ratio > 1.5 decimal e.g. 1.65 must NOT tip sheet into whole-pct mode; require strict majority!)
    let sheetWholePctVotes = 0;
    let sheetDecPctVotes = 0;
    for (const pc of periodCols) {
      for (const er of extractedRows) {
        if (!PCT_KEYS.has(er.classified.key)) continue;
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
        if (!cell || cellHasRealPercentFmt(cell)) continue;
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined || parsed.isZeroDash || parsed.hadPercentSign || parsed.hadBps || /\bbps\b/i.test(er.label)) continue;
        const av = Math.abs(parsed.value);
        if (er.classified.key === "EFFICIENCY_PCT") {
          if (av > 5 && av <= 250) sheetWholePctVotes += 4;
          else if (av > 0 && av <= 1.0) sheetDecPctVotes += 2;
        } else {
          if (av > 1.5 && av <= 150) sheetWholePctVotes += 4;
          else if (av > 0 && av <= 1.0) sheetDecPctVotes += 2;
        }
      }
    }
    const sheetUsesWholePct = sheetWholePctVotes > 0 && sheetWholePctVotes > sheetDecPctVotes;

    const sortedPeriodCols = [...periodCols].sort(
      (a, b) => periodChronoKey(a.label, a.col) - periodChronoKey(b.label, b.col),
    );
    const expDateParts = sortedPeriodCols.map((c) => parseExplicitDateParts(c.label));
    const nonNullDates = expDateParts.filter((x): x is NonNullable<typeof x> => Boolean(x));
    const dateDeltas: number[] = [];
    for (let i = 1; i < expDateParts.length; i++) {
      const a = expDateParts[i - 1];
      const b = expDateParts[i];
      if (a && b) {
        const dd = Math.round((b.ms - a.ms) / 86_400_000);
        if (dd > 20 && dd < 400) dateDeltas.push(dd);
      }
    }
    const minExpDateDelta = dateDeltas.length > 0 ? Math.min(...dateDeltas) : undefined;
    const allSameMonthAnnual =
      dateDeltas.length > 0 &&
      dateDeltas.every((d) => d >= 350 && d <= 380) &&
      new Set(nonNullDates.map((x) => x.m)).size === 1;

    const priorEndLoansBySeries = new Map<string, { period: string; pInfo: PeriodKindInfo; val: number; ref: LendCellRef; scale: number; ccy: string }>();

    for (let pcIdx = 0; pcIdx < sortedPeriodCols.length; pcIdx++) {
      const pc = sortedPeriodCols[pcIdx]!;
      const rawPInfo = parsePeriodInfo(pc.label);
      const dp = expDateParts[pcIdx];
      let pInfo: PeriodKindInfo = rawPInfo;
      const hasExplicitPeriodPrefix = /^(?:(?:fiscal\s+)?year|twelve\s+months|three\s+months|six\s+months|nine\s+months|quarter)\s+ended\b/i.test(pc.label.trim());
      if (dp && !hasExplicitPeriodPrefix) {
        const isQuarterlyDate =
          !allSameMonthAnnual && minExpDateDelta !== undefined && minExpDateDelta >= 75 && minExpDateDelta <= 105;
        const isHalfDate =
          !allSameMonthAnnual && !isQuarterlyDate && minExpDateDelta !== undefined && minExpDateDelta >= 165 && minExpDateDelta <= 200;
        if (isQuarterlyDate) pInfo = { kind: "Q", year: dp.y, sub: Math.ceil(dp.m / 3), months: 3 };
        else if (isHalfDate) pInfo = { kind: "H", year: dp.y, sub: dp.m <= 6 ? 1 : 2, months: 6 };
      }

      interface ValEntry {
        value: number;
        ref: LendCellRef;
        priority: number;
        scale: number;
        sectionMoneyScale: number;
        ccy: string;
      }

      const vals = new Map<LendKey, ValEntry>();
      const errKeys = new Map<LendKey, { code: string; ref: LendCellRef; priority: number }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: LendCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const ec = cellErrorCode(cell);
        if (ec) {
          const prevErr = errKeys.get(er.classified.key);
          if (!prevErr || er.classified.priority > prevErr.priority) {
            errKeys.set(er.classified.key, { code: ec, ref, priority: er.classified.priority });
          }
          continue;
        }
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined) continue;

        let v = parsed.value;
        let usedScale = 1;
        const key = er.classified.key;

        if (PCT_KEYS.has(key)) {
          if (parsed.hadBps || /\bbps\b/i.test(er.label)) {
            v = v / 10000;
          } else if (parsed.hadPercentSign) {
            v = v / 100;
          } else if (!cellHasRealPercentFmt(cell) && sheetUsesWholePct) {
            v = v / 100;
          }
        } else if (MONEY_KEYS.has(key)) {
          if (parsed.inlineScale === undefined) {
            const rowScale = inferMoneyScaleFromText(er.label);
            usedScale = rowScale ?? er.sectionMoneyScale;
            v = v * usedScale;
          } else {
            usedScale = parsed.inlineScale;
          }
        }

        const existing = vals.get(key);
        if (!existing || er.classified.priority > existing.priority) {
          const rowLabelCcy = inferCurrencyFromText(er.label);
          vals.set(key, {
            value: v,
            ref,
            priority: er.classified.priority,
            scale: usedScale,
            sectionMoneyScale: er.sectionMoneyScale,
            ccy: userCcy ?? parsed.currency ?? rowLabelCcy ?? er.sectionCcy,
          });
        }
      }

      if (vals.size === 0 && errKeys.size === 0) continue;
      const periodCcys = new Set([...vals.values()].map((ve) => ve.ccy).filter(Boolean));
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: LendCheckUnit,
        status: LendCheckStatus,
        detail: string,
        refs: LendCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        checkCounter++;
        checks.push({
          id: `LEND-${checkCounter}`,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: LendCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy).filter(Boolean));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "LEND_CURRENCY_MISMATCH",
          `${contextLabel} Cross-Currency Mismatch (${pc.label})`,
          "Single consistent currency",
          ccyList,
          unit,
          "FAIL",
          `Cannot reconcile ${contextLabel} across mismatched currencies (${ccyList}) without explicit FX conversion.`,
          entries.map((e) => e.ref),
        );
        return true;
      };

      // RT77-18: Only emit formula-error FAIL if no strictly higher-priority valid row superseded the broken row!
      for (const [k, info] of errKeys) {
        const valid = vals.get(k);
        if (valid && valid.priority > info.priority) continue;
        pushCheck(
          `LEND_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const origE = vals.get("ORIGINATIONS");
      const mdrE = vals.get("MDR_FEE_PCT");
      const origRevE = vals.get("ORIGINATION_REV");
      const begLoansE = vals.get("BEG_LOANS");
      const repayE = vals.get("REPAYMENTS");
      const endLoansE = vals.get("END_LOANS");
      const avgLoansE = vals.get("AVG_LOANS");
      const intIncE = vals.get("INTEREST_FEE_INC");
      const yieldE = vals.get("PORTFOLIO_YIELD_PCT");
      const intExpE = vals.get("INTEREST_EXP");
      const fundBaseE = vals.get("FUNDING_BASE");
      const cofE = vals.get("COF_PCT");
      const grossCoE = vals.get("GROSS_CHARGE_OFFS");
      const recovE = vals.get("RECOVERIES");
      const ncoE = vals.get("NET_CHARGE_OFFS");
      const ncoRateE = vals.get("NCO_RATE_PCT");
      const delinq30E = vals.get("DELINQ_30_LOANS");
      const delinq30PctE = vals.get("DELINQ_30_PCT");
      const aclE = vals.get("CECL_ALLOWANCE");
      const aclCovE = vals.get("CECL_COVERAGE_PCT");
      const resToNcoE = vals.get("RESERVE_TO_NCO");
      const ramE = vals.get("RISK_ADJ_MARGIN_PCT");
      const netRevE = vals.get("TOTAL_NET_REV");
      const opexE = vals.get("NON_INT_OPEX");
      const effE = vals.get("EFFICIENCY_PCT");

      const periodMaxMoneyScale = Math.max(
        baseMoneyScale,
        ...[...vals.entries()].filter(([k]) => MONEY_KEYS.has(k)).map(([, ve]) => ve.scale),
      );
      const moneyTol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(100, periodMaxMoneyScale * 0.015);
      // RT77-12: Use only the participating entries' scales so a $B banner never bleeds $15M tolerance into a $K sub-section!
      const localMoneyTol = (...entries: Array<ValEntry | undefined>) => {
        if (userMat !== undefined) return Math.max(userMat, 1e-6);
        const validScales = entries.filter((e): e is ValEntry => Boolean(e)).map((e) => e.scale);
        const maxS = validScales.length > 0 ? Math.max(...validScales) : baseMoneyScale;
        return Math.max(100, maxS * 0.015);
      };
      const pctTol = 0.0025;
      const canAnnualize = !pInfo.monthsAmbiguous && pInfo.months > 0;
      const annFactor = canAnnualize ? 12 / pInfo.months : 1;
      if (pInfo.monthsAmbiguous) {
        warnings.push(
          `Ambiguous YTD duration on "${sheet.name}" period "${pc.label}" — skipped annualized yield/CoF/NCO/reserve-to-NCO proofs (specify 3M/6M/9M or an explicit period-end date).`,
        );
      }

      // Domain guards (RT77-14: complete bounds across all lending rates & denominators)
      let origInv = false;
      let mdrInv = false;
      let origRevInv = false;
      let begInv = false;
      let endInv = false;
      let avgInv = false;
      let intIncInv = false;
      let yieldInv = false;
      let fundBaseInv = false;
      let cofInv = false;
      let grossCoInv = false;
      let recovInv = false;
      let ncoInv = false;
      let ncoRateInv = false;
      let delinqInv = false;
      let delinqPctInv = false;
      let aclInv = false;
      let aclCovInv = false;
      let resToNcoInv = false;
      let netRevInv = false;
      let effInv = false;

      if (origE && origE.value < 0) {
        origInv = true;
        pushCheck("LEND_ORIG_DOMAIN_ERR", `Negative Loan Originations (${pc.label})`, ">= 0", origE.value, "CURRENCY", "FAIL", `Loan Originations (${formatLendMoney(origE.value, origE.ccy)}) cannot be negative.`, [origE.ref], undefined, origE.ccy);
      }
      if (mdrE && (mdrE.value < 0 || mdrE.value > 1.0)) {
        mdrInv = true;
        pushCheck("LEND_MDR_DOMAIN_ERR", `MDR / Origination Fee % Out of Bounds (${pc.label})`, "0.00% .. 100.00%", mdrE.value, "PERCENT", "FAIL", `MDR / Origination Fee (${(mdrE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [mdrE.ref]);
      }
      if (origRevE && origRevE.value < 0) {
        origRevInv = true;
        pushCheck("LEND_ORIG_REV_DOMAIN_ERR", `Negative Origination / Merchant Fee Revenue (${pc.label})`, ">= 0", origRevE.value, "CURRENCY", "FAIL", `Origination / Merchant Fee Revenue (${formatLendMoney(origRevE.value, origRevE.ccy)}) cannot be negative.`, [origRevE.ref], undefined, origRevE.ccy);
      }
      if (begLoansE && begLoansE.value < 0) {
        begInv = true;
        pushCheck("LEND_BEG_LOANS_DOMAIN_ERR", `Negative Beginning Loans (${pc.label})`, ">= 0", begLoansE.value, "CURRENCY", "FAIL", `Beginning Loans (${formatLendMoney(begLoansE.value, begLoansE.ccy)}) cannot be negative.`, [begLoansE.ref], undefined, begLoansE.ccy);
      }
      if (endLoansE && endLoansE.value < 0) {
        endInv = true;
        pushCheck("LEND_END_LOANS_DOMAIN_ERR", `Negative Ending Loans (${pc.label})`, ">= 0", endLoansE.value, "CURRENCY", "FAIL", `Ending Loans (${formatLendMoney(endLoansE.value, endLoansE.ccy)}) cannot be negative.`, [endLoansE.ref], undefined, endLoansE.ccy);
      }
      if (avgLoansE && avgLoansE.value <= 0) {
        avgInv = true;
        pushCheck("LEND_AVG_LOANS_DOMAIN_ERR", `Non-Positive Average Loans (${pc.label})`, "> 0", avgLoansE.value, "CURRENCY", "FAIL", `Average Loans (${formatLendMoney(avgLoansE.value, avgLoansE.ccy)}) must be positive.`, [avgLoansE.ref], undefined, avgLoansE.ccy);
      }
      if (intIncE && intIncE.value < 0) {
        intIncInv = true;
        pushCheck("LEND_INT_INC_DOMAIN_ERR", `Negative Interest & Fee Income (${pc.label})`, ">= 0", intIncE.value, "CURRENCY", "FAIL", `Interest & Fee Income (${formatLendMoney(intIncE.value, intIncE.ccy)}) cannot be negative.`, [intIncE.ref], undefined, intIncE.ccy);
      }
      if (yieldE && (yieldE.value < 0 || yieldE.value > 1.0)) {
        yieldInv = true;
        pushCheck("LEND_YIELD_DOMAIN_ERR", `Portfolio Yield Out of Bounds (${pc.label})`, "0.00% .. 100.00%", yieldE.value, "PERCENT", "FAIL", `Portfolio Yield (${(yieldE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [yieldE.ref]);
      }
      if (fundBaseE && fundBaseE.value <= 0) {
        fundBaseInv = true;
        pushCheck("LEND_FUNDING_BASE_DOMAIN_ERR", `Non-Positive Funding Base (${pc.label})`, "> 0", fundBaseE.value, "CURRENCY", "FAIL", `Funding Base (${formatLendMoney(fundBaseE.value, fundBaseE.ccy)}) must be positive.`, [fundBaseE.ref], undefined, fundBaseE.ccy);
      }
      if (cofE && (cofE.value < 0 || cofE.value > 1.0)) {
        cofInv = true;
        pushCheck("LEND_COF_DOMAIN_ERR", `Cost of Funds Out of Bounds (${pc.label})`, "0.00% .. 100.00%", cofE.value, "PERCENT", "FAIL", `Cost of Funds (${(cofE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [cofE.ref]);
      }
      if (grossCoE && grossCoE.value < 0) {
        grossCoInv = true;
        pushCheck("LEND_GROSS_CO_DOMAIN_ERR", `Negative Gross Charge-Offs (${pc.label})`, ">= 0", grossCoE.value, "CURRENCY", "FAIL", `Gross Charge-Offs (${formatLendMoney(grossCoE.value, grossCoE.ccy)}) must be reported as a non-negative amount.`, [grossCoE.ref], undefined, grossCoE.ccy);
      }
      if (recovE && recovE.value < 0) {
        recovInv = true;
        pushCheck("LEND_RECOV_DOMAIN_ERR", `Negative Recoveries (${pc.label})`, ">= 0", recovE.value, "CURRENCY", "FAIL", `Recoveries (${formatLendMoney(recovE.value, recovE.ccy)}) must be reported as a non-negative amount.`, [recovE.ref], undefined, recovE.ccy);
      }
      if (grossCoE && !grossCoInv && recovE && !recovInv && grossCoE.ccy === recovE.ccy && recovE.value > grossCoE.value * 1.0001) {
        recovInv = true;
        pushCheck("LEND_RECOV_EXCEEDS_GCO_ERR", `Recoveries Exceed Gross Charge-Offs (${pc.label})`, `<= ${formatLendMoney(grossCoE.value, grossCoE.ccy)}`, recovE.value, "CURRENCY", "FAIL", `Recoveries (${formatLendMoney(recovE.value, recovE.ccy)}) exceed Gross Charge-Offs (${formatLendMoney(grossCoE.value, grossCoE.ccy)}).`, [recovE.ref, grossCoE.ref], undefined, recovE.ccy);
      }
      if (ncoE && ncoE.value < 0) {
        ncoInv = true;
        pushCheck("LEND_NCO_DOMAIN_ERR", `Negative Net Charge-Offs (${pc.label})`, ">= 0", ncoE.value, "CURRENCY", "FAIL", `Net Charge-Offs (${formatLendMoney(ncoE.value, ncoE.ccy)}) cannot be negative.`, [ncoE.ref], undefined, ncoE.ccy);
      }
      if (ncoRateE && (ncoRateE.value < 0 || ncoRateE.value > 1.0)) {
        ncoRateInv = true;
        pushCheck("LEND_NCO_RATE_DOMAIN_ERR", `NCO Rate Out of Bounds (${pc.label})`, "0.00% .. 100.00%", ncoRateE.value, "PERCENT", "FAIL", `NCO Rate (${(ncoRateE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [ncoRateE.ref]);
      }
      if (delinq30E && delinq30E.value < 0) {
        delinqInv = true;
        pushCheck("LEND_DELINQ_DOMAIN_ERR", `Negative 30+ DPD Delinquent Loans (${pc.label})`, ">= 0", delinq30E.value, "CURRENCY", "FAIL", `30+ DPD Loans (${formatLendMoney(delinq30E.value, delinq30E.ccy)}) cannot be negative.`, [delinq30E.ref], undefined, delinq30E.ccy);
      }
      if (delinq30E && !delinqInv && endLoansE && !endInv) {
        if (delinq30E.ccy !== endLoansE.ccy) {
          delinqInv = true;
          hasCurrencyMismatch("30+ DPD Delinquent Loans vs Ending Loans", "CURRENCY", [delinq30E, endLoansE]);
        } else if (delinq30E.value > endLoansE.value * 1.0001) {
          delinqInv = true;
          pushCheck("LEND_DELINQ_EXCEEDS_LOANS_ERR", `30+ DPD Loans Exceed Ending Loans (${pc.label})`, `<= ${formatLendMoney(endLoansE.value, endLoansE.ccy)}`, delinq30E.value, "CURRENCY", "FAIL", `30+ DPD Delinquent Loans (${formatLendMoney(delinq30E.value, delinq30E.ccy)}) exceed Ending Loans (${formatLendMoney(endLoansE.value, endLoansE.ccy)}).`, [delinq30E.ref, endLoansE.ref], undefined, endLoansE.ccy);
        }
      }
      if (delinq30PctE && (delinq30PctE.value < 0 || delinq30PctE.value > 1.0)) {
        delinqPctInv = true;
        pushCheck("LEND_DELINQ_PCT_DOMAIN_ERR", `30+ Day Delinquency Rate Out of Bounds (${pc.label})`, "0.00% .. 100.00%", delinq30PctE.value, "PERCENT", "FAIL", `30+ Day Delinquency Rate (${(delinq30PctE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [delinq30PctE.ref]);
      }
      if (aclE && aclE.value < 0) {
        aclInv = true;
        pushCheck("LEND_ACL_DOMAIN_ERR", `Negative CECL Allowance (${pc.label})`, ">= 0", aclE.value, "CURRENCY", "FAIL", `CECL Allowance (${formatLendMoney(aclE.value, aclE.ccy)}) cannot be negative.`, [aclE.ref], undefined, aclE.ccy);
      }
      if (aclE && !aclInv && endLoansE && !endInv) {
        if (aclE.ccy !== endLoansE.ccy) {
          aclInv = true;
          hasCurrencyMismatch("CECL Allowance vs Ending Loans", "CURRENCY", [aclE, endLoansE]);
        } else if (aclE.value > endLoansE.value * 1.0001) {
          aclInv = true;
          pushCheck("LEND_ACL_EXCEEDS_LOANS_ERR", `CECL Allowance Exceeds Ending Loans (${pc.label})`, `<= ${formatLendMoney(endLoansE.value, endLoansE.ccy)}`, aclE.value, "CURRENCY", "FAIL", `CECL Allowance (${formatLendMoney(aclE.value, aclE.ccy)}) exceeds Ending Loans (${formatLendMoney(endLoansE.value, endLoansE.ccy)}).`, [aclE.ref, endLoansE.ref], undefined, endLoansE.ccy);
        }
      }
      if (aclCovE && (aclCovE.value < 0 || aclCovE.value > 1.0)) {
        aclCovInv = true;
        pushCheck("LEND_ACL_COV_DOMAIN_ERR", `CECL Coverage Out of Bounds (${pc.label})`, "0.00% .. 100.00%", aclCovE.value, "PERCENT", "FAIL", `CECL Coverage (${(aclCovE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [aclCovE.ref]);
      }
      if (resToNcoE && resToNcoE.value < 0) {
        resToNcoInv = true;
        pushCheck("LEND_RES_NCO_DOMAIN_ERR", `Negative Reserve-to-NCO Coverage (${pc.label})`, ">= 0.00x", resToNcoE.value, "MULTIPLE", "FAIL", `Reserve-to-NCO (${resToNcoE.value.toFixed(2)}x) cannot be negative.`, [resToNcoE.ref]);
      }
      if (netRevE && netRevE.value <= 0) {
        netRevInv = true;
        pushCheck("LEND_NET_REV_DOMAIN_ERR", `Non-Positive Total Net Revenue (${pc.label})`, "> 0", netRevE.value, "CURRENCY", "FAIL", `Total Net Revenue (${formatLendMoney(netRevE.value, netRevE.ccy)}) must be positive for efficiency ratio calculation.`, [netRevE.ref], undefined, netRevE.ccy);
      }
      if (effE && effE.value < 0) {
        effInv = true;
        pushCheck("LEND_EFF_DOMAIN_ERR", `Negative Operating Efficiency Ratio (${pc.label})`, ">= 0.00%", effE.value, "PERCENT", "FAIL", `Operating Efficiency Ratio (${(effE.value * 100).toFixed(2)}%) cannot be negative.`, [effE.ref]);
      }

      // 1. BNPL / Origination Fee Revenue Proof
      if (origE && !origInv && mdrE && !mdrInv && origRevE && !origRevInv) {
        if (!hasCurrencyMismatch("Origination / MDR Revenue", "CURRENCY", [origE, origRevE])) {
          const expOrigRev = origE.value * mdrE.value;
          const diff = origRevE.value - expOrigRev;
          const tol =
            userMat !== undefined
              ? Math.max(userMat, 1e-6)
              : Math.max(localMoneyTol(origE, origRevE), 0.005 * Math.max(Math.abs(expOrigRev), Math.abs(origRevE.value)));
          pushCheck(
            "LEND_BNPL_MDR_PROOF",
            `BNPL / Origination Fee Revenue (Originations × MDR %) Proof (${pc.label})`,
            expOrigRev,
            origRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Originations (${formatLendMoney(origE.value, origE.ccy)}) × MDR (${(mdrE.value * 100).toFixed(2)}%) = ${formatLendMoney(expOrigRev, origE.ccy)} vs reported ${formatLendMoney(origRevE.value, origRevE.ccy)}.`,
            [origE.ref, mdrE.ref, origRevE.ref],
            diff,
            origE.ccy,
          );
        }
      }

      // 2. Loan Receivables Rollforward Proof (RT77-10: skip on invalid COs; enforce GAAP Gross Charge-Offs when Gross CO + Recoveries are present!)
      const coForRoll = grossCoE && !grossCoInv ? grossCoE : ncoE && !ncoInv ? ncoE : undefined;
      if (begLoansE && !begInv && origE && !origInv && repayE && endLoansE && !endInv && !grossCoInv && !ncoInv) {
        const rollEntries = [begLoansE, origE, repayE, ...(coForRoll ? [coForRoll] : []), endLoansE];
        if (!hasCurrencyMismatch("Loan Receivables Rollforward", "CURRENCY", rollEntries)) {
          const usedCo = grossCoE && !grossCoInv ? grossCoE : ncoE && !ncoInv ? ncoE : undefined;
          const expEnd = begLoansE.value + origE.value - Math.abs(repayE.value) - (usedCo ? usedCo.value : 0);
          const diff = endLoansE.value - expEnd;
          const tol = localMoneyTol(...rollEntries);
          const refs: LendCellRef[] = [begLoansE.ref, origE.ref, repayE.ref];
          if (usedCo) refs.push(usedCo.ref);
          refs.push(endLoansE.ref);
          pushCheck(
            "LEND_LOAN_ROLLFORWARD_PROOF",
            `Loan Portfolio Receivables Rollforward Proof (${pc.label})`,
            expEnd,
            endLoansE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Beg (${formatLendMoney(begLoansE.value, endLoansE.ccy)}) + Originations (${formatLendMoney(origE.value, endLoansE.ccy)}) − Repayments (${formatLendMoney(Math.abs(repayE.value), endLoansE.ccy)})${usedCo ? ` − ${usedCo === grossCoE ? "Gross Charge-Offs" : "Net Charge-Offs"} (${formatLendMoney(usedCo.value, endLoansE.ccy)})` : ""} = ${formatLendMoney(expEnd, endLoansE.ccy)} vs Ending ${formatLendMoney(endLoansE.value, endLoansE.ccy)}.`,
            refs,
            diff,
            endLoansE.ccy,
          );
        }
      }

      // 3. Series-Grouped Loan Receivables Carryforward Proof
      const seriesKey = pInfo.kind;
      const priorLoans = priorEndLoansBySeries.get(seriesKey);
      if (begLoansE && !begInv && priorLoans && areConsecutivePeriods(priorLoans.pInfo, pInfo)) {
        if (priorLoans.ccy !== begLoansE.ccy) {
          pushCheck(
            "LEND_CURRENCY_MISMATCH",
            `Loan Carryforward Cross-Currency Mismatch (${priorLoans.period} -> ${pc.label})`,
            "Single consistent currency",
            `${priorLoans.ccy} vs ${begLoansE.ccy}`,
            "CURRENCY",
            "FAIL",
            `Cannot reconcile Loan Receivables Carryforward across mismatched currencies (${priorLoans.ccy} vs ${begLoansE.ccy}).`,
            [priorLoans.ref, begLoansE.ref],
          );
        } else {
          const diff = begLoansE.value - priorLoans.val;
          const tol =
            userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(100, Math.max(priorLoans.scale, begLoansE.scale) * 0.015);
          pushCheck(
            "LEND_LOAN_CARRYFORWARD_PROOF",
            `Loan Receivables Carryforward (${priorLoans.period} -> ${pc.label})`,
            priorLoans.val,
            begLoansE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${priorLoans.period} Ending Loans (${formatLendMoney(priorLoans.val, begLoansE.ccy)}) vs ${pc.label} Beginning Loans (${formatLendMoney(begLoansE.value, begLoansE.ccy)}).`,
            [priorLoans.ref, begLoansE.ref],
            diff,
            begLoansE.ccy,
          );
        }
      }
      if (endLoansE && !endInv && (pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H")) {
        priorEndLoansBySeries.set(seriesKey, { period: pc.label, pInfo, val: endLoansE.value, ref: endLoansE.ref, scale: endLoansE.scale, ccy: endLoansE.ccy });
      }

      // Build loan denominator candidates (Explicit Avg Loans -> Computed (Beg+End)/2 -> Ending Loans)
      const loanDenomCands: Array<{ val: number; ccy: string; refs: LendCellRef[]; label: string }> = [];
      if (avgLoansE && !avgInv) loanDenomCands.push({ val: avgLoansE.value, ccy: avgLoansE.ccy, refs: [avgLoansE.ref], label: "Avg Loans" });
      if (begLoansE && !begInv && endLoansE && !endInv && begLoansE.ccy === endLoansE.ccy && begLoansE.value + endLoansE.value > 0) {
        loanDenomCands.push({ val: (begLoansE.value + endLoansE.value) / 2, ccy: endLoansE.ccy, refs: [begLoansE.ref, endLoansE.ref], label: "Mean Beg/End Loans" });
      }
      if (endLoansE && !endInv && endLoansE.value > 0) {
        loanDenomCands.push({ val: endLoansE.value, ccy: endLoansE.ccy, refs: [endLoansE.ref], label: "Ending Loans" });
      }

      // 4. Portfolio Yield / Weighted Avg APR Proof
      if (canAnnualize && intIncE && !intIncInv && loanDenomCands.length > 0 && yieldE && !yieldInv) {
        const sameCcyDenoms = loanDenomCands.filter((d) => d.ccy === intIncE.ccy);
        if (sameCcyDenoms.length === 0) {
          pushCheck(
            "LEND_CURRENCY_MISMATCH",
            `Portfolio Yield Cross-Currency Mismatch (${pc.label})`,
            "Single consistent currency",
            `${intIncE.ccy} vs ${loanDenomCands[0]!.ccy}`,
            "PERCENT",
            "FAIL",
            `Cannot compute Portfolio Yield across mismatched currencies (${intIncE.ccy} vs ${loanDenomCands[0]!.ccy}).`,
            [intIncE.ref, ...loanDenomCands[0]!.refs],
          );
        } else {
          let best = sameCcyDenoms[0]!;
          let bestExp = (intIncE.value * annFactor) / best.val;
          for (const d of sameCcyDenoms) {
            const cand = (intIncE.value * annFactor) / d.val;
            if (Math.abs(yieldE.value - cand) < Math.abs(yieldE.value - bestExp)) {
              best = d;
              bestExp = cand;
            }
          }
          const diff = yieldE.value - bestExp;
          pushCheck(
            "LEND_PORTFOLIO_YIELD_PROOF",
            `Portfolio Yield / Weighted Avg APR Proof (${pc.label})`,
            bestExp,
            yieldE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Annualized Interest & Fee Income (${formatLendMoney(intIncE.value * annFactor, intIncE.ccy)}) / ${best.label} (${formatLendMoney(best.val, best.ccy)}) = ${(bestExp * 100).toFixed(2)}% vs reported ${(yieldE.value * 100).toFixed(2)}%.`,
            [intIncE.ref, ...best.refs, yieldE.ref],
            diff,
            intIncE.ccy,
          );
        }
      }

      // 5. Cost of Funds Proof
      if (canAnnualize && intExpE && fundBaseE && !fundBaseInv && fundBaseE.value > 0 && cofE && !cofInv) {
        if (!hasCurrencyMismatch("Cost of Funds", "PERCENT", [intExpE, fundBaseE])) {
          const expCof = (Math.abs(intExpE.value) * annFactor) / fundBaseE.value;
          const diff = cofE.value - expCof;
          pushCheck(
            "LEND_COF_PROOF",
            `Cost of Funds (%) Proof (${pc.label})`,
            expCof,
            cofE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Annualized Funding Expense (${formatLendMoney(Math.abs(intExpE.value) * annFactor, fundBaseE.ccy)}) / Funding Base (${formatLendMoney(fundBaseE.value, fundBaseE.ccy)}) = ${(expCof * 100).toFixed(2)}% vs reported ${(cofE.value * 100).toFixed(2)}%.`,
            [intExpE.ref, fundBaseE.ref, cofE.ref],
            diff,
            fundBaseE.ccy,
          );
        }
      }

      // 6. Net Charge-Off (NCO) Bridge Proof: Gross Charge-Offs − Recoveries = Net Charge-Offs
      if (grossCoE && !grossCoInv && recovE && !recovInv && ncoE && !ncoInv) {
        if (!hasCurrencyMismatch("Net Charge-Off Bridge", "CURRENCY", [grossCoE, recovE, ncoE])) {
          const expNco = grossCoE.value - recovE.value;
          const diff = ncoE.value - expNco;
          const tol = localMoneyTol(grossCoE, recovE, ncoE);
          pushCheck(
            "LEND_NCO_BRIDGE_PROOF",
            `Net Charge-Off Bridge (Gross CO − Recoveries) Proof (${pc.label})`,
            expNco,
            ncoE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Gross Charge-Offs (${formatLendMoney(grossCoE.value, ncoE.ccy)}) − Recoveries (${formatLendMoney(recovE.value, ncoE.ccy)}) = ${formatLendMoney(expNco, ncoE.ccy)} vs reported ${formatLendMoney(ncoE.value, ncoE.ccy)}.`,
            [grossCoE.ref, recovE.ref, ncoE.ref],
            diff,
            ncoE.ccy,
          );
        }
      }

      // 7. Net Charge-Off (NCO) Rate Proof
      if (canAnnualize && ncoE && !ncoInv && loanDenomCands.length > 0 && ncoRateE && !ncoRateInv) {
        const sameCcyDenoms = loanDenomCands.filter((d) => d.ccy === ncoE.ccy);
        if (sameCcyDenoms.length === 0) {
          pushCheck(
            "LEND_CURRENCY_MISMATCH",
            `NCO Rate Cross-Currency Mismatch (${pc.label})`,
            "Single consistent currency",
            `${ncoE.ccy} vs ${loanDenomCands[0]!.ccy}`,
            "PERCENT",
            "FAIL",
            `Cannot compute NCO Rate across mismatched currencies (${ncoE.ccy} vs ${loanDenomCands[0]!.ccy}).`,
            [ncoE.ref, ...loanDenomCands[0]!.refs],
          );
        } else {
          let best = sameCcyDenoms[0]!;
          let bestExp = (ncoE.value * annFactor) / best.val;
          for (const d of sameCcyDenoms) {
            const cand = (ncoE.value * annFactor) / d.val;
            if (Math.abs(ncoRateE.value - cand) < Math.abs(ncoRateE.value - bestExp)) {
              best = d;
              bestExp = cand;
            }
          }
          const diff = ncoRateE.value - bestExp;
          pushCheck(
            "LEND_NCO_RATE_PROOF",
            `Net Charge-Off (NCO) Rate Proof (${pc.label})`,
            bestExp,
            ncoRateE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Annualized NCOs (${formatLendMoney(ncoE.value * annFactor, ncoE.ccy)}) / ${best.label} (${formatLendMoney(best.val, best.ccy)}) = ${(bestExp * 100).toFixed(2)}% vs reported ${(ncoRateE.value * 100).toFixed(2)}%.`,
            [ncoE.ref, ...best.refs, ncoRateE.ref],
            diff,
            ncoE.ccy,
          );
        }
      }

      // 8. 30+ Day Delinquency Rate Proof
      if (delinq30E && !delinqInv && endLoansE && !endInv && endLoansE.value > 0 && delinq30PctE && !delinqPctInv) {
        if (!hasCurrencyMismatch("30+ Day Delinquency Rate", "PERCENT", [delinq30E, endLoansE])) {
          const expDel = delinq30E.value / endLoansE.value;
          const diff = delinq30PctE.value - expDel;
          pushCheck(
            "LEND_DELINQ_30_PROOF",
            `30+ Day Delinquency Rate Proof (${pc.label})`,
            expDel,
            delinq30PctE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `30+ DPD Loans (${formatLendMoney(delinq30E.value, endLoansE.ccy)}) / Ending Loans (${formatLendMoney(endLoansE.value, endLoansE.ccy)}) = ${(expDel * 100).toFixed(2)}% vs reported ${(delinq30PctE.value * 100).toFixed(2)}%.`,
            [delinq30E.ref, endLoansE.ref, delinq30PctE.ref],
            diff,
            endLoansE.ccy,
          );
        }
      }

      // 9. CECL Allowance Coverage Ratio Proof
      if (aclE && !aclInv && endLoansE && !endInv && endLoansE.value > 0 && aclCovE && !aclCovInv) {
        if (!hasCurrencyMismatch("CECL Allowance Coverage", "PERCENT", [aclE, endLoansE])) {
          const expCov = aclE.value / endLoansE.value;
          const diff = aclCovE.value - expCov;
          pushCheck(
            "LEND_CECL_COVERAGE_PROOF",
            `CECL Allowance Coverage (% of Loans) Proof (${pc.label})`,
            expCov,
            aclCovE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `CECL Allowance (${formatLendMoney(aclE.value, endLoansE.ccy)}) / Ending Loans (${formatLendMoney(endLoansE.value, endLoansE.ccy)}) = ${(expCov * 100).toFixed(2)}% vs reported ${(aclCovE.value * 100).toFixed(2)}%.`,
            [aclE.ref, endLoansE.ref, aclCovE.ref],
            diff,
            endLoansE.ccy,
          );
        }
      }

      // 10. CECL Reserve Coverage of Annualized NCOs Proof
      if (canAnnualize && aclE && !aclInv && ncoE && !ncoInv && ncoE.value > 0 && resToNcoE && !resToNcoInv) {
        if (!hasCurrencyMismatch("Reserve Coverage of NCOs", "MULTIPLE", [aclE, ncoE])) {
          const annNco = ncoE.value * annFactor;
          const expMult = aclE.value / annNco;
          const diff = resToNcoE.value - expMult;
          pushCheck(
            "LEND_RESERVE_TO_NCO_PROOF",
            `CECL Reserve Coverage of Annualized NCOs Proof (${pc.label})`,
            expMult,
            resToNcoE.value,
            "MULTIPLE",
            Math.abs(diff) <= 0.03 ? "PASS" : "FAIL",
            `CECL Allowance (${formatLendMoney(aclE.value, aclE.ccy)}) / Annualized NCOs (${formatLendMoney(annNco, ncoE.ccy)}) = ${expMult.toFixed(2)}x vs reported ${resToNcoE.value.toFixed(2)}x.`,
            [aclE.ref, ncoE.ref, resToNcoE.ref],
            diff,
            aclE.ccy,
          );
        }
      }

      // 11. Risk-Adjusted Margin Proof: Portfolio Yield − Cost of Funds − NCO Rate = Risk-Adjusted Margin (%)
      const primaryDenom = loanDenomCands[0];
      const effYield =
        yieldE && !yieldInv
          ? yieldE.value
          : canAnnualize && intIncE && !intIncInv && primaryDenom && intIncE.ccy === primaryDenom.ccy
            ? (intIncE.value * annFactor) / primaryDenom.val
            : undefined;
      const effCof =
        cofE && !cofInv
          ? cofE.value
          : canAnnualize && intExpE && fundBaseE && !fundBaseInv && fundBaseE.value > 0 && intExpE.ccy === fundBaseE.ccy
            ? (Math.abs(intExpE.value) * annFactor) / fundBaseE.value
            : undefined;
      const effNcoRate =
        ncoRateE && !ncoRateInv
          ? ncoRateE.value
          : canAnnualize && ncoE && !ncoInv && primaryDenom && ncoE.ccy === primaryDenom.ccy
            ? (ncoE.value * annFactor) / primaryDenom.val
            : undefined;

      const buildRamSourceRefs = (): LendCellRef[] => {
        const refs: LendCellRef[] = [];
        if (yieldE && !yieldInv) refs.push(yieldE.ref);
        else if (intIncE && primaryDenom) refs.push(intIncE.ref, ...primaryDenom.refs);
        if (cofE && !cofInv) refs.push(cofE.ref);
        else if (intExpE && fundBaseE) refs.push(intExpE.ref, fundBaseE.ref);
        if (ncoRateE && !ncoRateInv) refs.push(ncoRateE.ref);
        else if (ncoE && primaryDenom) refs.push(ncoE.ref, ...primaryDenom.refs);
        return refs;
      };

      if (effYield !== undefined && effCof !== undefined && effNcoRate !== undefined && ramE) {
        const expRam = effYield - effCof - effNcoRate;
        const diff = ramE.value - expRam;
        const ramRefs = [...buildRamSourceRefs(), ramE.ref];
        pushCheck(
          "LEND_RISK_ADJ_MARGIN_PROOF",
          `Risk-Adjusted Credit Margin (Yield − CoF − NCO Rate) Proof (${pc.label})`,
          expRam,
          ramE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Yield (${(effYield * 100).toFixed(2)}%) − Cost of Funds (${(effCof * 100).toFixed(2)}%) − NCO Rate (${(effNcoRate * 100).toFixed(2)}%) = ${(expRam * 100).toFixed(2)}% vs reported ${(ramE.value * 100).toFixed(2)}%.`,
          ramRefs,
          diff,
        );
      }

      // 12. Operating Efficiency Ratio Proof
      if (opexE && netRevE && !netRevInv && netRevE.value > 0 && effE && !effInv) {
        if (!hasCurrencyMismatch("Efficiency Ratio", "PERCENT", [opexE, netRevE])) {
          const expEff = Math.abs(opexE.value) / netRevE.value;
          const diff = effE.value - expEff;
          pushCheck(
            "LEND_EFFICIENCY_PROOF",
            `Operating Efficiency Ratio (OpEx / Net Revenue) Proof (${pc.label})`,
            expEff,
            effE.value,
            "PERCENT",
            Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
            `Non-Interest OpEx (${formatLendMoney(Math.abs(opexE.value), netRevE.ccy)}) / Net Revenue (${formatLendMoney(netRevE.value, netRevE.ccy)}) = ${(expEff * 100).toFixed(2)}% vs reported ${(effE.value * 100).toFixed(2)}%.`,
            [opexE.ref, netRevE.ref, effE.ref],
            diff,
            netRevE.ccy,
          );
        }
      }

      // ── 5 Independent AMBER Institutional Risk Watches ──
      if (effNcoRate !== undefined && effNcoRate > 0.06) {
        const refs = ncoRateE && !ncoRateInv ? [ncoRateE.ref] : [ncoE!.ref, ...primaryDenom!.refs];
        pushCheck(
          "LEND_WATCH_HIGH_NCO",
          `Elevated Net Charge-Off (NCO) Rate Watch (> 6.0%) (${pc.label})`,
          "<= 6.00%",
          effNcoRate,
          "PERCENT",
          "WARNING",
          `Annualized NCO Rate (${(effNcoRate * 100).toFixed(2)}%) exceeds 6.0% — monitor vintage credit deterioration.`,
          refs,
        );
      }

      const effDel30 =
        delinq30PctE && !delinqPctInv
          ? delinq30PctE.value
          : delinq30E && !delinqInv && endLoansE && !endInv && endLoansE.value > 0 && delinq30E.ccy === endLoansE.ccy
            ? delinq30E.value / endLoansE.value
            : undefined;
      if (effDel30 !== undefined && effDel30 > 0.05) {
        const refs = delinq30PctE && !delinqPctInv ? [delinq30PctE.ref] : [delinq30E!.ref, endLoansE!.ref];
        pushCheck(
          "LEND_WATCH_HIGH_DELINQ_30",
          `Elevated 30+ Day Delinquency Rate Watch (> 5.0%) (${pc.label})`,
          "<= 5.00%",
          effDel30,
          "PERCENT",
          "WARNING",
          `30+ Day Delinquency Rate (${(effDel30 * 100).toFixed(2)}%) exceeds 5.0% — leading indicator of rising charge-offs.`,
          refs,
        );
      }

      const effResToNco =
        resToNcoE && !resToNcoInv
          ? resToNcoE.value
          : canAnnualize && aclE && !aclInv && ncoE && !ncoInv && ncoE.value > 0 && aclE.ccy === ncoE.ccy
            ? aclE.value / (ncoE.value * annFactor)
            : undefined;
      if (effResToNco !== undefined && effResToNco < 1.25) {
        const refs = resToNcoE && !resToNcoInv ? [resToNcoE.ref] : [aclE!.ref, ncoE!.ref];
        pushCheck(
          "LEND_WATCH_THIN_CECL_COVERAGE",
          `Thin CECL Reserve-to-NCO Coverage Watch (< 1.25x) (${pc.label})`,
          ">= 1.25x",
          effResToNco,
          "MULTIPLE",
          "WARNING",
          `CECL Reserve Coverage (${effResToNco.toFixed(2)}x annualized NCOs) is below 1.25x — potential reserve build required.`,
          refs,
        );
      }

      const effRam =
        ramE
          ? ramE.value
          : effYield !== undefined && effCof !== undefined && effNcoRate !== undefined
            ? effYield - effCof - effNcoRate
            : undefined;
      if (effRam !== undefined && effRam < 0.04) {
        // RT77-18: Always populate underlying dollar & denominator refs when RAM is derived without % rows!
        const refs = ramE ? [ramE.ref] : buildRamSourceRefs();
        pushCheck(
          "LEND_WATCH_THIN_RISK_ADJ_MARGIN",
          `Thin Risk-Adjusted Credit Margin Watch (< 4.0%) (${pc.label})`,
          ">= 4.00%",
          effRam,
          "PERCENT",
          "WARNING",
          `Risk-Adjusted Margin (${(effRam * 100).toFixed(2)}%) is below 4.0% — thin credit spread after funding and charge-offs.`,
          refs,
        );
      }

      const effRatio =
        effE && !effInv
          ? effE.value
          : opexE && netRevE && !netRevInv && netRevE.value > 0 && opexE.ccy === netRevE.ccy
            ? Math.abs(opexE.value) / netRevE.value
            : undefined;
      if (effRatio !== undefined && effRatio > 0.60) {
        const refs = effE && !effInv ? [effE.ref] : [opexE!.ref, netRevE!.ref];
        pushCheck(
          "LEND_WATCH_HIGH_EFFICIENCY",
          `Elevated Operating Efficiency Ratio Watch (> 60.0%) (${pc.label})`,
          "<= 60.00%",
          effRatio,
          "PERCENT",
          "WARNING",
          `Operating Efficiency Ratio (${(effRatio * 100).toFixed(2)}%) exceeds 60.0% — monitor servicing and acquisition overhead.`,
          refs,
        );
      }

      const effAclCov =
        aclCovE && !aclCovInv
          ? aclCovE.value
          : aclE && !aclInv && endLoansE && !endInv && endLoansE.value > 0 && aclE.ccy === endLoansE.ccy
            ? aclE.value / endLoansE.value
            : undefined;

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        originations: origE?.value,
        originationsCcy: origE?.ccy,
        mdrFeePct: mdrE?.value,
        originationRev: origRevE?.value,
        originationRevCcy: origRevE?.ccy,
        begLoans: begLoansE?.value,
        begLoansCcy: begLoansE?.ccy,
        repayments: repayE?.value,
        repaymentsCcy: repayE?.ccy,
        endLoans: endLoansE?.value,
        endLoansCcy: endLoansE?.ccy,
        avgLoans: avgLoansE?.value,
        avgLoansCcy: avgLoansE?.ccy,
        interestFeeIncome: intIncE?.value,
        interestFeeIncomeCcy: intIncE?.ccy,
        portfolioYieldPct: effYield,
        interestExpense: intExpE?.value,
        interestExpenseCcy: intExpE?.ccy,
        fundingBase: fundBaseE?.value,
        fundingBaseCcy: fundBaseE?.ccy,
        costOfFundsPct: effCof,
        grossChargeOffs: grossCoE?.value,
        grossChargeOffsCcy: grossCoE?.ccy,
        recoveries: recovE?.value,
        recoveriesCcy: recovE?.ccy,
        netChargeOffs: ncoE?.value,
        netChargeOffsCcy: ncoE?.ccy,
        ncoRatePct: effNcoRate,
        delinq30Loans: delinq30E?.value,
        delinq30LoansCcy: delinq30E?.ccy,
        delinq30Pct: effDel30,
        ceclAllowance: aclE?.value,
        ceclAllowanceCcy: aclE?.ccy,
        ceclCoveragePct: effAclCov,
        reserveToNco: effResToNco,
        riskAdjMarginPct: effRam,
        totalNetRev: netRevE?.value,
        totalNetRevCcy: netRevE?.ccy,
        nonIntOpex: opexE?.value,
        nonIntOpexCcy: opexE?.ccy,
        efficiencyRatioPct: effRatio,
        moneyTol,
      });
    }
  }

  let passCount = 0;
  let warningCount = 0;
  let failCount = 0;
  for (const c of checks) {
    if (c.status === "PASS") passCount++;
    else if (c.status === "WARNING") warningCount++;
    else failCount++;
  }

  const overallStatus: LendAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatestRow = <K extends keyof LendPeriodSchedule>(k: K): LendPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };
  const origRow = pickLatestRow("originations");
  const endRow = pickLatestRow("endLoans");

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Consumer Lending, BNPL & Credit Card Economics",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestOriginations: origRow?.originations,
      latestOriginationsCurrency: origRow?.originationsCcy ?? origRow?.currency,
      latestEndLoans: endRow?.endLoans,
      latestEndLoansCurrency: endRow?.endLoansCcy ?? endRow?.currency,
      latestPortfolioYieldPct: pickLatestRow("portfolioYieldPct")?.portfolioYieldPct,
      latestCostOfFundsPct: pickLatestRow("costOfFundsPct")?.costOfFundsPct,
      latestNcoRatePct: pickLatestRow("ncoRatePct")?.ncoRatePct,
      latestDelinq30Pct: pickLatestRow("delinq30Pct")?.delinq30Pct,
      latestCeclCoveragePct: pickLatestRow("ceclCoveragePct")?.ceclCoveragePct,
      latestReserveToNco: pickLatestRow("reserveToNco")?.reserveToNco,
      latestRiskAdjMarginPct: pickLatestRow("riskAdjMarginPct")?.riskAdjMarginPct,
      latestEfficiencyRatioPct: pickLatestRow("efficiencyRatioPct")?.efficiencyRatioPct,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildConsumerLendingAuditMemoMarkdown(
  report: LendAuditReport,
  meta?: EngagementMetadata,
): string {
  const esc = (s: string) =>
    s
      .replace(/[\r\n]+/g, " ")
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/`/g, "\\`")
      .trim();
  const ccy = report.metrics.latestCurrency ?? report.currency;
  const lines: string[] = [
    `# Crossfoot Institutional Consumer Lending, BNPL & Credit Card Issuer Audit Memo`,
    ``,
    `- **Client / Source:** ${meta?.clientName ? esc(meta.clientName) : esc(report.sourceName)}`,
    ...(meta?.engagementPeriod ? [`- **Period:** ${esc(meta.engagementPeriod)}`] : []),
    ...(meta?.preparedBy ? [`- **Prepared By:** ${esc(meta.preparedBy)}`] : []),
    ...(meta?.reviewer ? [`- **Reviewer:** ${esc(meta.reviewer)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${esc(report.currency)} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (report.metrics.latestOriginations !== undefined) {
    lines.push(`- **Latest Loan Originations:** ${formatLendMoney(report.metrics.latestOriginations, report.metrics.latestOriginationsCurrency ?? ccy)}`);
  }
  if (report.metrics.latestEndLoans !== undefined) {
    lines.push(`- **Latest Ending Loan Receivables:** ${formatLendMoney(report.metrics.latestEndLoans, report.metrics.latestEndLoansCurrency ?? ccy)}`);
  }
  if (report.metrics.latestPortfolioYieldPct !== undefined) {
    lines.push(`- **Latest Portfolio Yield / Avg APR:** ${(report.metrics.latestPortfolioYieldPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestCostOfFundsPct !== undefined) {
    lines.push(`- **Latest Cost of Funds:** ${(report.metrics.latestCostOfFundsPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestNcoRatePct !== undefined) {
    lines.push(`- **Latest Net Charge-Off (NCO) Rate:** ${(report.metrics.latestNcoRatePct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestDelinq30Pct !== undefined) {
    lines.push(`- **Latest 30+ Day Delinquency Rate:** ${(report.metrics.latestDelinq30Pct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestCeclCoveragePct !== undefined) {
    lines.push(`- **Latest CECL Allowance Coverage:** ${(report.metrics.latestCeclCoveragePct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestReserveToNco !== undefined) {
    lines.push(`- **Latest CECL Reserve / NCO Coverage:** ${report.metrics.latestReserveToNco.toFixed(2)}x`);
  }
  if (report.metrics.latestRiskAdjMarginPct !== undefined) {
    lines.push(`- **Latest Risk-Adjusted Credit Margin:** ${(report.metrics.latestRiskAdjMarginPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestEfficiencyRatioPct !== undefined) {
    lines.push(`- **Latest Operating Efficiency Ratio:** ${(report.metrics.latestEfficiencyRatioPct * 100).toFixed(2)}%`);
  }
  if (report.warnings.length > 0) {
    lines.push(``, `## Audit Notices & Warnings`);
    for (const w of report.warnings) lines.push(`- ${esc(w)}`);
  }

  lines.push(``, `## Audit Checks`);
  if (report.checks.length === 0) {
    lines.push(`_No consumer lending, BNPL, specialty finance, or credit card issuer schedules detected in workbook._`);
  } else {
    lines.push(`| ID | Period | Check | Expected | Actual | Cells | Status | Detail |`);
    lines.push(`| --- | --- | --- | --- | --- | --- | --- | --- |`);
    const fmt = (v: number | string, u: LendCheckUnit, c: string) => {
      if (typeof v !== "number") return esc(String(v));
      if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
      if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
      return formatLendMoney(v, c);
    };
    for (const c of report.checks) {
      const cells = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—";
      lines.push(
        `| ${c.id} | ${esc(c.period)} | ${esc(c.label)} | ${fmt(c.expected, c.unit, c.currency)} | ${fmt(c.actual, c.unit, c.currency)} | ${esc(cells)} | **${c.status}** | ${esc(c.detail)} |`,
      );
    }
  }

  lines.push(``, `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload consumer lending, BNPL & credit card issuer verifier)._`);
  return lines.join("\n");
}
