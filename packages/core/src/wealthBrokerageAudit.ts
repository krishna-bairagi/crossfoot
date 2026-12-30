/**
 * Crossfoot v7.9.0 — Commercial Engine #57:
 * Institutional Asset & Wealth Management, Private Banking & Brokerage Economics Audit Engine.
 *
 * Audits BlackRock, Morgan Stanley Wealth Management, Charles Schwab, LPL Financial, Interactive Brokers,
 * UBS Global Wealth, T. Rowe Price, Raymond James, Franklin Templeton & Invesco:
 *  1. AUM Rollforward Proof: Beginning AUM + Net New Assets (NNA) + Market Appreciation [+ FX Impact] = Ending AUM
 *  2. AUM Contiguous Series-Grouped Carryforward Proof: Prior Ending AUM = Next Beginning AUM (FY/Q/H isolated)
 *  3. Organic Net New Asset (NNA) Growth Rate Proof: Annualized NNA / Beginning AUM = NNA Organic Growth (%)
 *  4. Effective Advisory / Management Fee Rate (bps) Proof: Annualized Advisory Fees / Avg (or Ending) AUM × 10,000 = Fee Rate (bps)
 *  5. Fee-Based / Advisory AUM Mix % Proof: Fee-Based AUM / Ending Total AUM = Fee-Based Mix (%)
 *  6. Client Cash Sweep / Bank Deposit NII Yield Proof: Annualized Sweep NII / Avg (or Ending) Client Cash Sweep = Sweep Yield (%)
 *  7. Brokerage Trading Revenue Proof: DARTs × Trading Days × Revenue per Trade = Trading & Commission Revenue
 *  8. Margin Loan Yield / NIM Proof: Annualized Margin Interest Income / Margin Loan Receivables = Margin Loan Yield (%)
 *  9. Total Wealth / Asset Management Revenue Bridge Proof: Advisory Fees + NII + Trading/Commissions [+ Other Rev] = Total Revenue
 * 10. Advisor / Employee Compensation Ratio Proof: Compensation & Benefits / Total Revenue = Comp Ratio (%)
 * 11. Pre-Tax Income Bridge Proof: Total Revenue − Total Operating Expenses = Pre-Tax Income
 * 12. Pre-Tax Operating Margin Proof: Pre-Tax Income / Total Revenue = Pre-Tax Margin (%)
 * + 5 Independent AMBER Institutional Wealth & Brokerage Risk Watches (Net Outflows < 0, Fee Compression < 25 bps,
 *   High Comp Ratio > 60%, Low Pre-Tax Margin < 20%, Low Client Cash Sweep Share < 2.5% of AUM).
 */

import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";

export type WealthCheckUnit = "CURRENCY" | "PERCENT" | "BPS" | "COUNT" | "DAYS";
export type WealthCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface WealthCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface WealthAuditCheck {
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
  unit: WealthCheckUnit;
  status: WealthCheckStatus;
  detail: string;
  refs: WealthCellRef[];
}

export interface WealthPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  // AUM Rollforward & Mix
  begAum?: number;
  netNewAssets?: number;
  marketAppreciation?: number;
  fxImpactAum?: number;
  endAum?: number;
  feeBasedAum?: number;
  feeBasedMixPct?: number;
  nnaGrowthPct?: number;
  // Advisory Fees & Client Cash Sweep / Margin Lending
  advisoryFees?: number;
  effectiveFeeBps?: number;
  clientCashSweep?: number;
  sweepNii?: number;
  sweepYieldPct?: number;
  marginLoans?: number;
  marginNii?: number;
  marginYieldPct?: number;
  // Brokerage DARTs & Trading Commissions
  darts?: number;
  tradingDays?: number;
  revPerTrade?: number;
  tradingRev?: number;
  // Wealth P&L & Operating Leverage
  totalNii?: number;
  otherRev?: number;
  totalRevenue?: number;
  compExpense?: number;
  compRatioPct?: number;
  totalOpex?: number;
  preTaxIncome?: number;
  preTaxMarginPct?: number;
  moneyTol: number;
  begAumRefAddr?: string;
  endAumRefAddr?: string;
}

export interface WealthAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestEndAum?: number;
  latestAumCurrency?: string;
  latestNnaGrowthPct?: number;
  latestEffectiveFeeBps?: number;
  latestFeeBasedMixPct?: number;
  latestSweepYieldPct?: number;
  latestDarts?: number;
  latestCompRatioPct?: number;
  latestPreTaxMarginPct?: number;
}

export interface WealthAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: WealthAuditMetrics;
  schedule: WealthPeriodSchedule[];
  checks: WealthAuditCheck[];
  warnings: string[];
}

export interface WealthAuditOptions {
  materiality?: number;
  currency?: string;
}

const CCY_SYMBOLS: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  CHF: "CHF ",
  JPY: "¥",
  KRW: "₩",
  CNY: "CN¥",
  CAD: "C$",
  AUD: "A$",
  HKD: "HK$",
  NZD: "NZ$",
  MXN: "MX$",
  SGD: "S$",
  BRL: "R$",
  INR: "₹",
  DKK: "DKK ",
  SEK: "SEK ",
  NOK: "NOK ",
};

const CCY_TOK =
  "(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\\$|CN¥|[$€£¥₹₩]|\\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\\b)";

export function formatWealthMoney(val: number, ccy = "USD"): string {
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

function formatQty(val: number): string {
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1e9) return `${sign}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${Math.round(abs).toLocaleString("en-US")}`;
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
  if (/\bKRW\b|₩/i.test(t)) return "KRW";
  if (/\b(?:CNY|RMB)\b|CN¥/i.test(t)) return "CNY";
  if (/\bJPY\b|¥/i.test(t)) return "JPY";
  if (/\bINR\b|₹/i.test(t)) return "INR";
  if (/\bCAD\b|(?<![A-Za-z])C\$/i.test(t)) return "CAD";
  if (/\bAUD\b|(?<![A-Za-z])A\$/i.test(t)) return "AUD";
  if (/\bHKD\b|(?<![A-Za-z])HK\$/i.test(t)) return "HKD";
  if (/\bNZD\b|(?<![A-Za-z])NZ\$/i.test(t)) return "NZD";
  if (/\bMXN\b|(?<![A-Za-z])MX\$/i.test(t)) return "MXN";
  if (/\bSGD\b|(?<![A-Za-z])S\$/i.test(t)) return "SGD";
  if (/\bBRL\b|(?<![A-Za-z])R\$/i.test(t)) return "BRL";
  if (/\bUSD\b|(?<![A-Za-z])US\$|\$/i.test(t)) return "USD";
  return undefined;
}

function inferCurrencyFromNumFmt(numFmt?: string): string | undefined {
  if (!numFmt) return undefined;
  const nf = numFmt.replace(/"[^"]*"/g, "");
  const br = nf.match(/\[\$([^-\]]+)/);
  if (br) {
    const tok = br[1]!;
    if (tok.includes("€")) return "EUR";
    if (tok.includes("£")) return "GBP";
    if (/CNY|RMB|CN¥/i.test(tok)) return "CNY";
    if (tok.includes("¥")) return "JPY";
    if (tok.includes("₩")) return "KRW";
    if (tok.includes("₹")) return "INR";
    if (/CHF/i.test(tok)) return "CHF";
    if (/DKK/i.test(tok)) return "DKK";
    if (/SEK/i.test(tok)) return "SEK";
    if (/NOK/i.test(tok)) return "NOK";
    if (/HKD|HK\$/i.test(tok)) return "HKD";
    if (/SGD|S\$/i.test(tok)) return "SGD";
    if (/NZD|NZ\$/i.test(tok)) return "NZD";
    if (/MXN|MX\$/i.test(tok)) return "MXN";
    if (/BRL|R\$/i.test(tok)) return "BRL";
    if (/CAD|C\$/i.test(tok)) return "CAD";
    if (/AUD|A\$/i.test(tok)) return "AUD";
    if (tok.includes("$")) return "USD";
  }
  if (nf.includes("€")) return "EUR";
  if (nf.includes("£")) return "GBP";
  if (nf.includes("¥")) return "JPY";
  if (nf.includes("₩")) return "KRW";
  if (nf.includes("₹")) return "INR";
  if (nf.includes("$")) return "USD";
  return undefined;
}

function inferMoneyScaleFromText(text: string): number | undefined {
  const m = text.match(
    new RegExp(
      `(?:${CCY_TOK}\\s*(?:in\\s+)?|\\bin\\s+(?:${CCY_TOK}\\s*)?)(trillions?|billions?|millions?|thousands?|actual|exact|unscaled|mm|[TBMK])(?=$|[\\s,;)\\]])|\\(\\s*${CCY_TOK}\\s*(mm|[TBMK])\\s*\\)|\\(\\s*(?:in\\s+)?(trillions?|billions?|millions?|thousands?|'?000s?)\\s*\\)`,
      "i",
    ),
  );
  if (!m) return undefined;
  const tok = (m[1] ?? m[2] ?? m[3] ?? "").toLowerCase();
  if (tok === "t" || tok.startsWith("tril")) return 1e12;
  if (tok === "b" || tok.startsWith("bil")) return 1e9;
  if (tok === "m" || tok === "mm" || tok.startsWith("mil")) return 1e6;
  if (tok === "k" || tok.startsWith("thou") || tok.includes("000")) return 1e3;
  if (tok === "actual" || tok === "exact" || tok === "unscaled") return 1;
  return undefined;
}

/** Independent AUM scale (BlackRock/Morgan Stanley/RBC report P&L in $M and AUM in $B or $T!). */
function inferAumScaleFromText(text: string): number | undefined {
  const m = text.match(
    new RegExp(
      `\\b(?:aum|assets?\\s+under\\s+management|client\\s+assets?|invested\\s+assets?)\\s+(?:in\\s+)?(?:${CCY_TOK}\\s*)?(?:in\\s+)?(trillions?|billions?|millions?|thousands?|mm|[TBMK])(?=$|[\\s,;)\\]])|\\b(?:aum|assets?\\s+under\\s+management|client\\s+assets?|invested\\s+assets?)\\s*\\(\\s*(?:${CCY_TOK}\\s*)?(?:in\\s+)?(trillions?|billions?|millions?|thousands?|mm|[TBMK])\\s*\\)`,
      "i",
    ),
  );
  if (!m) return undefined;
  const tok = (m[1] ?? m[2] ?? "").toLowerCase();
  if (tok === "t" || tok.startsWith("tril")) return 1e12;
  if (tok === "b" || tok.startsWith("bil")) return 1e9;
  if (tok === "m" || tok === "mm" || tok.startsWith("mil")) return 1e6;
  if (tok === "k" || tok.startsWith("thou")) return 1e3;
  return undefined;
}

function inferSweepScaleFromText(text: string): number | undefined {
  const m = text.match(
    new RegExp(
      `\\b(?:client\\s+)?(?:cash\\s+sweep|sweep\\s+balances?|sweep\\s+deposits?)\\s+(?:in\\s+)?(?:${CCY_TOK}\\s*)?(?:in\\s+)?(trillions?|billions?|millions?|thousands?|mm|[TBMK])(?=$|[\\s,;)\\]])|\\b(?:client\\s+)?(?:cash\\s+sweep|sweep\\s+balances?)\\s*\\(\\s*(?:${CCY_TOK}\\s*)?(?:in\\s+)?(trillions?|billions?|millions?|thousands?|mm|[TBMK])\\s*\\)`,
      "i",
    ),
  );
  if (!m) return undefined;
  const tok = (m[1] ?? m[2] ?? "").toLowerCase();
  if (tok === "t" || tok.startsWith("tril")) return 1e12;
  if (tok === "b" || tok.startsWith("bil")) return 1e9;
  if (tok === "m" || tok === "mm" || tok.startsWith("mil")) return 1e6;
  if (tok === "k" || tok.startsWith("thou")) return 1e3;
  return undefined;
}

function inferDartsScaleFromText(text: string): number | undefined {
  const m = text.match(
    /\b(?:darts?|dats?|daily\s+average\s+(?:revenue\s+)?trades?|trades?)\s+(?:in\s+)?(billions?|millions?|thousands?|'?000s?)\b|\b(?:darts?|dats?|daily\s+average\s+(?:revenue\s+)?trades?|trades?)\s*\(\s*(?:in\s+)?(billions?|millions?|thousands?|'?000s?)\s*\)/i,
  );
  if (!m) return undefined;
  const tok = (m[1] ?? m[2] ?? "").toLowerCase();
  if (tok.startsWith("bil")) return 1e9;
  if (tok.startsWith("mil")) return 1e6;
  if (tok.startsWith("thou") || tok.includes("000")) return 1e3;
  return undefined;
}

/** RT69-01: Strip labeled AUM / Cash Sweep / Margin Loan / DARTs scale clauses before inferring general P&L money scale. */
function stripNonPnlScaleClauses(text: string): string {
  return text
    .replace(
      new RegExp(
        `\\b(?:aum|assets?\\s+under\\s+management|client\\s+assets?|invested\\s+assets?|(?:client\\s+)?cash\\s+sweep|sweep\\s+balances?|margin\\s+loans?)\\s*\\(\\s*(?:${CCY_TOK}\\s*)?(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|mm|[TBMK])\\s*\\)`,
        "gi",
      ),
      " ",
    )
    .replace(
      new RegExp(
        `\\b(?:aum|assets?\\s+under\\s+management|client\\s+assets?|invested\\s+assets?|(?:client\\s+)?cash\\s+sweep|sweep\\s+balances?|margin\\s+loans?)\\s+(?:in\\s+)?(?:${CCY_TOK}\\s*)?(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|mm|[TBMK])(?=$|[\\s,;)\\]])`,
        "gi",
      ),
      " ",
    )
    .replace(/\b(?:darts?|dats?|daily\s+average\s+(?:revenue\s+)?trades?|trades?)\s*(?:\(\s*)?(?:in\s+)?(?:billions?|millions?|thousands?|'?000s?)(?:\s*\))?/gi, " ");
}

function cellEffectiveValue(cell?: XlsxCellModel): number | string | boolean | null | undefined {
  if (!cell) return undefined;
  if (cell.evaluatedValue !== undefined && cell.evaluatedValue !== null) return cell.evaluatedValue;
  return cell.cachedValue;
}

function cellErrorCode(cell?: XlsxCellModel): string | null {
  if (!cell) return null;
  if (cell.rawType === "error") return String(cell.evaluatedValue ?? cell.cachedValue ?? "#ERR");
  const eff = cellEffectiveValue(cell);
  if (typeof eff === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!)$/i.test(eff.trim())) {
    return eff.trim().toUpperCase();
  }
  return null;
}

function cellHasRealPercentFmt(cell?: XlsxCellModel): boolean {
  if (!cell?.numFmt) return false;
  const stripped = cell.numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return stripped.includes("%");
}

function parseNumericWithCurrency(cell?: XlsxCellModel): {
  value?: number;
  explicitCcy?: string;
  hadPercentSign?: boolean;
  hadBps?: boolean;
  hasInlineSuffix?: boolean;
  isZeroDash?: boolean;
} {
  if (!cell) return {};
  if (cell.isZeroDash) return { value: 0, isZeroDash: true };
  if (cellErrorCode(cell) !== null) return {};
  const eff = cellEffectiveValue(cell);
  const nfBps = Boolean(cell.numFmt && /\bbps\b/i.test(cell.numFmt));
  if (typeof eff === "number" && Number.isFinite(eff)) {
    return { value: eff, hadBps: nfBps || undefined, hasInlineSuffix: cell.inlineSuffixScaled || undefined };
  }
  if (typeof eff === "string") {
    let s = eff.trim();
    if (!s || /^(?:n\/?a|nm|n\/?m|none)$/i.test(s)) return { value: undefined };
    if (/^[-–—\u2212]+$/.test(s) || /^nil$/i.test(s)) return { value: 0, isZeroDash: true };
    const explicitCcy = inferCurrencyFromText(s);
    const hadPercentSign = s.includes("%");
    const hadBps = nfBps || /\bbps\b/i.test(s);
    s = s
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/gi, "")
      .replace(/CN(?=¥)/gi, "")
      .replace(/(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$/gi, "")
      .replace(/[$€£¥₹₩%]/g, "")
      .replace(/\bbps\b/gi, "")
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\s+\b(?:days?|trades?|x)\b/gi, "")
      .replace(/(?<=\d)(?:x|days?)\b/gi, "")
      .trim();

    let neg = false;
    if (/^\(.*\)$/.test(s)) {
      neg = true;
      s = s.slice(1, -1).trim();
    }
    s = s.replace(/^[\u2212\u2013]/, "-").replace(/,/g, "").trim();
    let mult = 1;
    let hasInlineSuffix = false;
    const sufM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*(MM|[TBMK])$/i);
    if (sufM) {
      s = sufM[1]!;
      const u = sufM[2]!.toUpperCase();
      mult = u === "T" ? 1e12 : u === "B" ? 1e9 : u === "M" || u === "MM" ? 1e6 : 1e3;
      hasInlineSuffix = true;
    }
    if (!/^[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:e[+-]?\d+)?$/i.test(s)) return { value: undefined };
    let v = Number(s) * mult;
    if (neg) v = -Math.abs(v);
    if (!Number.isFinite(v)) return { value: undefined };
    return { value: v, explicitCcy, hadPercentSign, hadBps: hadBps || undefined, hasInlineSuffix };
  }
  return { value: undefined };
}

function isPeriodHeader(text: string): boolean {
  const t = text.trim();
  if (!t || t.length > 42) return false;
  if (/^(?:fy\s*)?(?:19|20)\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)'?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:q[1-4]|[1-4]q)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?'?(?:19|20)?\d{2}\s*(?:q[1-4]|[1-4]q)(?:\s+ytd)?(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*(?:fy\s*)?'?(?:19|20)?\d{2}(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:fy\s*)?(?:19|20)?\d{2}\s*(?:h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)(?:\s*[eapf]|\s*\([eapf]\))?$/i.test(t)) return true;
  if (/^(?:ltm|ttm)$/i.test(t)) return true;
  if (/^(?:(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+\d{1,2},?\s+(?:19|20)\d{2}|\d{4}-\d{2}-\d{2})$/i.test(t)) {
    return true;
  }
  return false;
}

interface PeriodKindInfo {
  kind: "FY" | "Q" | "H" | "M3" | "M6" | "M9" | "YTD" | "LTM" | "OTHER";
  year: number;
  sub: number;
  months: number;
  defaultTradingDays: number;
}

function parsePeriodInfo(period: string): PeriodKindInfo {
  const p = period.trim();
  const yrM =
    p.match(/(?:19|20)\d{2}/) ??
    p.match(/(?:fy|q[1-4]|[1-4]q|h[12]|[12]h|3m|6m|9m|ytd|ltm|ttm)\s*'?(\d{2})(?=$|\b|q[1-4]|[1-4]q|h[12]|[12]h|[eapf]\b|\s*\([eapf]\))/i);
  const rawY = yrM ? Number(yrM[1] ?? yrM[0]) : 0;
  const year = rawY > 0 && rawY < 100 ? 2000 + rawY : rawY;
  if (/(?:^|[\s\-_/]|(?<=\d))9m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M9", year, sub: 3, months: 9, defaultTradingDays: 189 };
  if (/(?:^|[\s\-_/]|(?<=\d))6m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M6", year, sub: 2, months: 6, defaultTradingDays: 126 };
  if (/(?:^|[\s\-_/]|(?<=\d))3m(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "M3", year, sub: 1, months: 3, defaultTradingDays: 63 };
  if (/(?:^|[\s\-_/]|(?<=\d))ytd(?:$|[\s\-_/']|(?=\d))/i.test(p)) {
    const qYtd = p.match(/(?:^|\b|(?<=\d))(?:q([1-4])|([1-4])q)(?:\b|(?=\d)|(?=\s|$))/i);
    if (qYtd) {
      const q = Number(qYtd[1] ?? qYtd[2]);
      return { kind: "YTD", year, sub: q, months: q * 3, defaultTradingDays: q * 63 };
    }
    return { kind: "YTD", year, sub: 0, months: 12, defaultTradingDays: 252 };
  }
  if (/(?:^|[\s\-_/]|(?<=\d))(?:ltm|ttm)(?:$|[\s\-_/']|(?=\d))/i.test(p)) return { kind: "LTM", year, sub: 0, months: 12, defaultTradingDays: 252 };
  const qM = p.match(/(?:^|\b|(?<=\d))(?:q([1-4])|([1-4])q)(?:\b|(?=\d)|(?=\s|$))/i);
  if (qM) return { kind: "Q", year, sub: Number(qM[1] ?? qM[2]), months: 3, defaultTradingDays: 63 };
  const hM = p.match(/(?:^|\b|(?<=\d))(?:h([12])|([12])h)(?:\b|(?=\d)|(?=\s|$))/i);
  if (hM) return { kind: "H", year, sub: Number(hM[1] ?? hM[2]), months: 6, defaultTradingDays: 126 };
  if (year > 0) return { kind: "FY", year, sub: 0, months: 12, defaultTradingDays: 252 };
  return { kind: "OTHER", year: 0, sub: 0, months: 12, defaultTradingDays: 252 };
}

function periodChronoKey(period: string, idx: number): number {
  const p = period.trim();
  const iso = p.match(/^((?:19|20)\d{2})-(\d{2})-(\d{2})$/);
  if (iso) return Number(iso[1]) * 10000 + Number(iso[2]) * 100 + Number(iso[3]) + idx * 0.0001;
  const mMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12,
  };
  const mon = p.match(/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i);
  if (mon) {
    const mm = mMap[mon[1]!.toLowerCase()] ?? 0;
    if (mm > 0) return Number(mon[3]) * 10000 + mm * 100 + Number(mon[2]) + idx * 0.0001;
  }
  const info = parsePeriodInfo(p);
  if (info.year === 0) return 99990000 + idx;
  let sub = 1200;
  if (info.kind === "Q") sub = info.sub * 300;
  else if (info.kind === "H") sub = info.sub === 1 ? 600 : 1200;
  else if (info.kind === "M3") sub = 301;
  else if (info.kind === "M6") sub = 601;
  else if (info.kind === "M9") sub = 901;
  else if (info.kind === "YTD") sub = info.sub > 0 ? info.sub * 300 + 2 : 1150;
  return info.year * 10000 + sub + idx * 0.0001;
}

function parseExplicitDateMs(period: string): number | null {
  const p = period.trim();
  const iso = p.match(/^((?:19|20)\d{2})-(\d{2})-(\d{2})$/);
  if (iso) return Date.UTC(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
  const mMap: Record<string, number> = {
    jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5,
    jul: 6, aug: 7, sep: 8, sept: 8, oct: 9, nov: 10, dec: 11,
  };
  const mon = p.match(/^(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i);
  if (mon) {
    const mm = mMap[mon[1]!.toLowerCase()];
    if (mm !== undefined) return Date.UTC(Number(mon[3]), mm, Number(mon[2]));
  }
  return null;
}

function areContiguousPeriods(prevPeriod: string, nextPeriod: string): boolean {
  const dA = parseExplicitDateMs(prevPeriod);
  const dB = parseExplicitDateMs(nextPeriod);
  if (dA !== null && dB !== null) {
    const deltaDays = (dB - dA) / 86_400_000;
    return deltaDays >= 75 && deltaDays <= 380;
  }
  const a = parsePeriodInfo(prevPeriod);
  const b = parsePeriodInfo(nextPeriod);
  if (a.year === 0 || b.year === 0) return false;
  if (a.kind === "FY" && b.kind === "FY") return b.year === a.year + 1;
  if (a.kind === "Q" && b.kind === "Q") {
    return (b.year === a.year && b.sub === a.sub + 1) || (b.year === a.year + 1 && a.sub === 4 && b.sub === 1);
  }
  if (a.kind === "H" && b.kind === "H") {
    return (b.year === a.year && a.sub === 1 && b.sub === 2) || (b.year === a.year + 1 && a.sub === 2 && b.sub === 1);
  }
  return false;
}

type WealthKey =
  | "BEG_AUM"
  | "NET_NEW_ASSETS"
  | "MARKET_APPRECIATION"
  | "FX_IMPACT_AUM"
  | "END_AUM"
  | "FEE_BASED_AUM"
  | "FEE_BASED_MIX"
  | "NNA_GROWTH_PCT"
  | "ADVISORY_FEES"
  | "EFFECTIVE_FEE_BPS"
  | "CLIENT_CASH_SWEEP"
  | "SWEEP_NII"
  | "SWEEP_YIELD"
  | "MARGIN_LOANS"
  | "MARGIN_NII"
  | "MARGIN_YIELD"
  | "DARTS"
  | "TRADING_DAYS"
  | "REV_PER_TRADE"
  | "TRADING_REV"
  | "TOTAL_NII"
  | "OTHER_REV"
  | "TOTAL_REV"
  | "COMP_EXPENSE"
  | "COMP_RATIO"
  | "TOTAL_OPEX"
  | "PRETAX_INCOME"
  | "PRETAX_MARGIN";

interface ClassifiedWealthRow {
  key: WealthKey;
  priority: number;
  isGeneric?: boolean;
  isFeePctNotBps?: boolean;
  isOutflowSign?: boolean;
}

function classifyWealthRow(rawLabel: string): ClassifiedWealthRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 130) return null;

  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|yoy|qoq|mom|bps\s+ch(?:g|ange)|delta\s+vs|variance)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b/i.test(l);
  const hasBpsMarker = /\bbps\b|basis\s+points?/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isAdjusted = /\b(?:adjusted|non[- ]gaap|core|normalized)\b/i.test(l);
  const prio = isAdjusted ? 1 : isTotal ? 3 : 2;
  const hasMoneyMarker = new RegExp(`\\(\\s*(?:in\\s+)?${CCY_TOK}|\\bin\\s+(?:trillions?|millions?|billions?|thousands?)\\b`, "i").test(l);
  const hasPerTrade = /\bper\s+trade\b|\/\s*trade\b/i.test(l);
  const hasRateSlash = /\bper\s+(?:share|advisor|employee|account|client)\b|\/\s*(?:share|advisor|employee|account|client)\b/i.test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actual)|mm|[TBMK])?|in\s+(?:trillions?|billions?|millions?|thousands?|actual)|'?000s?|actual|exact|unscaled|%|bps|basis\s+points?|days?|trades?)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. AUM Rollforward & Mix
  if (/\b(?:(?:organic\s+)?(?:net\s+new\s+assets?|nna|aum)\s+(?:organic\s+)?growth(?:\s+rate)?|organic\s+(?:base\s+fee\s+|aum\s+)?growth(?:\s+rate)?)\b/i.test(lClean) && !hasMoneyMarker && !hasBpsMarker) {
    return { key: "NNA_GROWTH_PCT", priority: prio };
  }
  if (
    (/\b(?:fee[- ]based|advisory|managed)\s+(?:aum\s+|assets?\s+)?(?:mix|share|%|pct|ratio)(?=$|[\s,;:)/])/i.test(l) ||
      (hasPctMarker && /\b(?:fee[- ]based|advisory)\s+(?:aum|client\s+assets?)\b/i.test(lClean) && !/\b(?:growth|change|margin)\b/i.test(lClean))) &&
    !hasMoneyMarker &&
    !hasBpsMarker &&
    !/\bnon[- ]?(?:fee[- ]based|advisory)\b/i.test(l)
  ) {
    return { key: "FEE_BASED_MIX", priority: prio };
  }
  if (/\b(?:(?:beginning|opening)\s+(?:total\s+)?(?:aum|assets?\s+under\s+management|client\s+assets?|invested\s+assets?)|(?:aum|assets?\s+under\s+management|invested\s+assets?),?\s+(?:beginning|opening))\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasRateSlash) {
    return { key: "BEG_AUM", priority: prio };
  }
  if (
    /\b(?:(?:core\s+)?net\s+new\s+(?:client\s+|advisory\s+|fee[- ]based\s+|fee[- ]generating\s+)?assets?|net\s+(?:client\s+|long[- ]term\s+)?(?:inflows?|outflows?|flows?)|\bnna\b)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasBpsMarker &&
    !hasRateSlash &&
    !/\b(?:growth|rate)\b/i.test(l)
  ) {
    const isSubSeries = /\b(?:fee[- ]based|fee[- ]generating|advisory|institutional|retail)\b/i.test(lClean);
    const isOutflowOnly = /\boutflows?\b/i.test(lClean) && !/\binflows?\b/i.test(lClean);
    return { key: "NET_NEW_ASSETS", priority: isSubSeries ? Math.max(1, prio - 1) : prio + 1, isOutflowSign: isOutflowOnly };
  }
  if (/\b(?:market\s+(?:appreciation|performance|change|impact|gains?\/?\(?losses?\)?)|investment\s+(?:appreciation|performance)\s+(?:on\s+)?aum)\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasRateSlash) {
    return { key: "MARKET_APPRECIATION", priority: prio };
  }
  if (/\b(?:(?:fx|foreign\s+exchange|currency)\s+(?:impact|translation)\s+(?:on\s+)?aum|aum\s+(?:fx|currency)\s+impact)\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasRateSlash) {
    return { key: "FX_IMPACT_AUM", priority: prio };
  }
  if (
    /\b(?:fee[- ]based\s+(?:client\s+)?(?:aum|assets?)|advisory\s+(?:client\s+)?(?:aum|assets?))\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasBpsMarker &&
    !hasRateSlash &&
    !/\bnon[- ]?(?:fee[- ]based|advisory)\b/i.test(l) &&
    !/\b(?:revenues?|income|growth|mix|share|net\s+new|advisory\s+fees?|management\s+fees?)\b/i.test(l)
  ) {
    return { key: "FEE_BASED_AUM", priority: prio };
  }
  if (/\b(?:(?:ending|closing)\s+(?:total\s+)?(?:aum|assets?\s+under\s+management|client\s+assets?|invested\s+assets?)|(?:total\s+)?(?:aum|assets?\s+under\s+management|total\s+client\s+assets?|invested\s+assets?)(?:,?\s+(?:ending|closing))?)\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasRateSlash && !/\b(?:beginning|opening|average|avg|fee[- ]based|advisory|net\s+new|growth|change|fx|market|sweep|cash)\b/i.test(l)) {
    return { key: "END_AUM", priority: /\b(?:ending|closing)\b/i.test(l) ? prio + 1 : prio };
  }

  // 2. Advisory Fee Rate, Sweep Cash & Margin Lending
  if (
    /\b(?:(?:effective|average|blended|base)\s+(?:advisory|management)\s+fee\s+rate|(?:advisory|management)\s+fee\s+(?:rate|yield)|base\s+fee\s+rate|bps\s+on\s+aum)\b/i.test(lClean) &&
    !hasMoneyMarker &&
    !/\bsub[- ]?advisory\b/i.test(l)
  ) {
    return { key: "EFFECTIVE_FEE_BPS", priority: prio, isFeePctNotBps: hasPctMarker && !hasBpsMarker };
  }
  if (
    /\b(?:(?:investment\s+)?(?:advisory|management)(?:\s+and\s+administration)?\s+fees?(?:\s+and\s+revenues?)?|asset\s+management\s+fees?|base\s+(?:management\s+)?fees?|advisory\s+revenues?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !hasBpsMarker &&
    !hasRateSlash &&
    !/\bsub[- ]?advisory\b/i.test(l) &&
    !/\b(?:rate|yield|bps|ratio|margin|expense|aum)\b/i.test(l)
  ) {
    const isBareMgmtFee = !/\b(?:asset|investment|advisory|base)\b/i.test(lClean);
    return { key: "ADVISORY_FEES", priority: prio, isGeneric: isBareMgmtFee };
  }
  if (/\b(?:(?:client\s+)?(?:cash\s+)?sweep\s+(?:nii\s+)?yield|bank\s+deposit\s+sweep\s+yield|sweep\s+cash\s+yield)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "SWEEP_YIELD", priority: prio };
  }
  if (/\b(?:(?:client\s+)?(?:cash\s+)?sweep\s+(?:net\s+interest\s+income|nii|revenues?|fees?)|bank\s+deposit\s+(?:sweep|account)\s+(?:nii|revenues?|income|fees?))\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasRateSlash) {
    return { key: "SWEEP_NII", priority: prio };
  }
  if (/\b(?:client\s+cash\s+sweep(?:\s+balances?)?|bank\s+deposit\s+sweep\s+(?:balances?|cash)|cash\s+sweep\s+balances?|sweep\s+deposits?)\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasRateSlash && !/\b(?:yield|rate|nii|income|revenue|fee|share|%)\b/i.test(l)) {
    return { key: "CLIENT_CASH_SWEEP", priority: prio };
  }
  if (/\b(?:margin\s+(?:loan(?:s)?\s+)?(?:yield|nim|net\s+interest\s+margin|rate))\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "MARGIN_YIELD", priority: prio };
  }
  if (/\b(?:margin\s+(?:loan(?:s)?\s+)?(?:net\s+interest\s+income|interest\s+income|nii))\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasRateSlash) {
    return { key: "MARGIN_NII", priority: prio };
  }
  if (/\b(?:(?:client\s+|customer\s+)?margin\s+loan(?:s)?(?:\s+receivables?|\s+balances?)?)\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasRateSlash && !/\b(?:yield|nim|rate|income|nii|interest)\b/i.test(l)) {
    return { key: "MARGIN_LOANS", priority: prio };
  }

  // 3. Brokerage DARTs & Trading Commissions
  if (/\b(?:darts?|dats?|daily\s+average\s+(?:revenue\s+)?trades?)\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasPerTrade) {
    return { key: "DARTS", priority: prio };
  }
  if (/\b(?:trading\s+days?|market\s+days?)\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasMoneyMarker) {
    return { key: "TRADING_DAYS", priority: prio };
  }
  if (/\b(?:(?:average\s+)?(?:revenue|commission)\s+per\s+trade|rev\/trade|avg\s+commission\/trade)\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker) {
    return { key: "REV_PER_TRADE", priority: prio };
  }
  if (/\b(?:trading\s+(?:and\s+commission\s+)?revenues?|brokerage\s+(?:and\s+trading\s+)?(?:commissions?|revenues?)|commissions?\s+and\s+execution\s+fees?|commission\s+revenues?|transactional\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasPerTrade && !hasRateSlash) {
    return { key: "TRADING_REV", priority: prio };
  }

  // 4. Wealth P&L & Operating Leverage
  if (/\b(?:(?:advisor\s+|employee\s+)?compensation\s+ratio|comp(?:\s+and\s+benefits?)?\s+ratio|compensation\s+(?:as\s+)?%\s+of\s+rev(?:enue)?)\b/i.test(lClean) && !hasMoneyMarker && !hasBpsMarker) {
    return { key: "COMP_RATIO", priority: prio };
  }
  if (/\b(?:(?:advisor\s+|employee\s+)?compensation(?:\s+and\s+benefits?)?(?:\s+expense)?)\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasRateSlash && !/\b(?:ratio|%|margin|stock[- ]based|sbc)\b/i.test(l)) {
    return { key: "COMP_EXPENSE", priority: prio, isGeneric: !/\badvisor\b/i.test(l) };
  }
  if (/\b(?:(?:adjusted\s+)?pre[- ]?tax\s+(?:operating\s+)?margin)\b/i.test(lClean) && !hasMoneyMarker && !hasBpsMarker) {
    return { key: "PRETAX_MARGIN", priority: prio + 1, isGeneric: true };
  }
  if (/\b(?:(?:adjusted\s+)?pre[- ]?tax\s+(?:operating\s+)?income|income\s+before\s+(?:income\s+)?taxes)\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasRateSlash && !/\bmargin\b/i.test(l)) {
    return { key: "PRETAX_INCOME", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:total\s+)?(?:non[- ]interest\s+|operating\s+)?expenses?|total\s+opex)\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasRateSlash && !/\b(?:ratio|margin|compensation|tax|interest\s+expense)\b/i.test(l)) {
    return { key: "TOTAL_OPEX", priority: prio, isGeneric: true };
  }
  if (/\b(?:(?:total\s+)?net\s+interest\s+(?:income|revenue)|\bnii\b)\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasRateSlash && !/\b(?:sweep|margin|yield|ratio|nim)\b/i.test(l)) {
    return { key: "TOTAL_NII", priority: prio, isGeneric: true };
  }
  if (/\b(?:other\s+(?:fee\s+|wealth\s+|service\s+)?revenues?|distribution\s+and\s+other\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !hasRateSlash) {
    return { key: "OTHER_REV", priority: prio, isGeneric: true };
  }
  if (
    (/\b(?:(?:total|consolidated|net|wealth\s+management|asset\s+management|brokerage)\s+(?:net\s+)?revenues?|total\s+net\s+revenues?)\b/i.test(lClean) || /^revenues?$/i.test(lClean)) &&
    !hasPctMarker &&
    !hasBpsMarker &&
    !hasRateSlash &&
    !hasPerTrade &&
    !/\b(?:advisory|management\s+fee|sweep|trading|commission|other|interest|margin|ratio|growth)\b/i.test(l)
  ) {
    return { key: "TOTAL_REV", priority: /^revenues?$/i.test(lClean) ? 1 : prio, isGeneric: true };
  }

  return null;
}

const PCT_KEYS = new Set<WealthKey>(["NNA_GROWTH_PCT", "FEE_BASED_MIX", "SWEEP_YIELD", "MARGIN_YIELD", "COMP_RATIO", "PRETAX_MARGIN"]);
const AUM_KEYS = new Set<WealthKey>(["BEG_AUM", "NET_NEW_ASSETS", "MARKET_APPRECIATION", "FX_IMPACT_AUM", "END_AUM", "FEE_BASED_AUM"]);
const MONEY_KEYS = new Set<WealthKey>([
  "ADVISORY_FEES",
  "CLIENT_CASH_SWEEP",
  "SWEEP_NII",
  "MARGIN_LOANS",
  "MARGIN_NII",
  "TRADING_REV",
  "TOTAL_NII",
  "OTHER_REV",
  "TOTAL_REV",
  "COMP_EXPENSE",
  "TOTAL_OPEX",
  "PRETAX_INCOME",
]);
const PER_TRADE_KEYS = new Set<WealthKey>(["REV_PER_TRADE"]);
const DARTS_KEYS = new Set<WealthKey>(["DARTS"]);
const DAY_KEYS = new Set<WealthKey>(["TRADING_DAYS"]);
const BPS_KEYS = new Set<WealthKey>(["EFFECTIVE_FEE_BPS"]);

const UNMISTAKABLE_WEALTH_KEYS = new Set<WealthKey>([
  "BEG_AUM",
  "NET_NEW_ASSETS",
  "MARKET_APPRECIATION",
  "FX_IMPACT_AUM",
  "END_AUM",
  "FEE_BASED_AUM",
  "FEE_BASED_MIX",
  "NNA_GROWTH_PCT",
  "ADVISORY_FEES",
  "EFFECTIVE_FEE_BPS",
  "CLIENT_CASH_SWEEP",
  "SWEEP_NII",
  "SWEEP_YIELD",
  "MARGIN_LOANS",
  "MARGIN_NII",
  "MARGIN_YIELD",
  "DARTS",
  "REV_PER_TRADE",
  "TRADING_REV",
  "COMP_RATIO",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedWealthRow;
  sectionMoneyScale?: number;
  sectionAumScale?: number;
  sectionSweepScale?: number;
  sectionDartsScale?: number;
  sectionCcy?: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonWealthSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const unmistakable = rows.some((r) => !r.classified.isGeneric && UNMISTAKABLE_WEALTH_KEYS.has(r.classified.key));
  const combined = `${sheetName} ${bannerText}`;
  const isNonFinBrokerage =
    /\b(?:freight|trucking|logistics|real\s+estate|commercial\s+property|insurance|customs|mortgage)\s+brokerage\b/i.test(combined);
  if (isNonFinBrokerage) return true;

  const hasExplicitBanner =
    /\b(?:wealth\s+management|asset\s+management|private\s+bank(?:ing)?|blackrock|morgan\s+stanley\s+wealth|charles\s+schwab|schwab|lpl\s+financial|interactive\s+brokers|ibkr|ubs\s+(?:global\s+)?wealth|t\.?\s*rowe\s+price|raymond\s+james|franklin\s+templeton|invesco|aum\s+rollforward|darts?|(?:retail|online|equity|securities|discount)\s+brokerage)\b/i.test(
      combined,
    );
  const allDataText = `${combined} ${numericDataLabels}`;
  // Strictly reject Basel III Commercial Banks (CET1/RWA/LCR/NSFR numeric data rows), PE/VC Fund NAV (TVPI/DPI/Carried Interest),
  // Insurance, REITs, SaaS, Payments/TPV, Healthcare, Agri/CPG, Industrial/Rental, Defense, Airlines!
  // RT69-08: Never match "Bid-Ask Spread" (`\bask\b` removed!) and ignore footnote-only parent bank mentions when wealth rows dominate!
  const isOtherSectorData =
    /\b(?:basel\s*iii|cet1\b|risk[- ]weighted\s+assets?|\brwa\b|\blcr\b|\bnsfr\b|tier\s*1\s+capital|call\s+report|tvpi\b|dpi\b|rvpi\b|moic\b|carried\s+interest|hurdle\s+rate|ilpa\b|asc\s*946|asc\s*944|ifrs\s*17|combined\s+ratio|medical\s+loss\s+ratio|reit\b|ffo\b|affo\b|saas\b|arr\b|ndr\b|tpv\b|gpv\b|interchange|take\s+rate|vamp\b|fleet\s+oec|time\s+utilization|percentage[- ]of[- ]completion|crop\s+yield|stumpage|oilseed\s+crush|funded\s+backlog|wafer\s+asp|rpk\b|available\s+seat\s+kilomet(?:er|re)s?|\bcask\b)\b/i.test(
      allDataText,
    );
  if (isOtherSectorData) return true;
  if (!unmistakable && !hasExplicitBanner) return true;
  return false;
}

export function runWealthBrokerageAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: WealthAuditOptions,
): WealthAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: WealthAuditCheck[] = [];
  const schedule: WealthPeriodSchedule[] = [];
  let checkSeq = 0;

  const addWarning = (w: string) => {
    if (!warnings.includes(w)) warnings.push(w);
  };

  if (!input.xlsxModel) {
    addWarning("Asset & Wealth Management / Brokerage audit requires an .xlsx, .csv, or .tsv workbook.");
    return {
      sourceName,
      currency: opts?.currency ? opts.currency.trim().toUpperCase() : "USD",
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        standardLabel: "Institutional Asset & Wealth Management, Private Banking & Brokerage Economics",
        periodCount: 0,
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const userMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0
      ? opts.materiality
      : undefined;
  const userCcy = opts?.currency ? opts.currency.trim().toUpperCase() : undefined;

  let workbookCurrency = userCcy ?? "USD";
  let currencyDetected = Boolean(userCcy);

  for (const sheet of input.xlsxModel.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    let headerRow = -1;
    let labelCol = 1;
    let periodCols: Array<{ col: number; label: string }> = [];
    let headerLabelText = "";

    for (let r = 1; r <= Math.min(sheet.rowCount, 18); r++) {
      const found: Array<{ col: number; label: string }> = [];
      for (let c = 1; c <= Math.min(sheet.colCount, 28); c++) {
        const txt = getRowString(sheet, r, c);
        if (isPeriodHeader(txt)) found.push({ col: c, label: txt });
      }
      if (found.length >= 1) {
        headerRow = r;
        periodCols = found;
        const firstPCol = found[0]!.col;
        for (let c = 1; c < firstPCol; c++) {
          const t = getRowString(sheet, r, c);
          if (t) {
            labelCol = c;
            headerLabelText += " " + t;
            break;
          }
        }
        break;
      }
    }

    if (headerRow === -1 || periodCols.length === 0) continue;

    let bannerText = sheet.name;
    let sheetCcy: string | undefined = userCcy;
    let sheetMoneyScale: number | undefined;
    let sheetAumScale: number | undefined;
    let sheetSweepScale: number | undefined;
    let sheetDartsScale: number | undefined;

    for (let r = 1; r < headerRow; r++) {
      for (let c = 1; c <= Math.min(sheet.colCount, 10); c++) {
        const txt = getRowString(sheet, r, c);
        if (!txt) continue;
        bannerText += " " + txt;
        if (!sheetCcy) sheetCcy = inferCurrencyFromText(txt);
        if (sheetAumScale === undefined) sheetAumScale = inferAumScaleFromText(txt);
        if (sheetSweepScale === undefined) sheetSweepScale = inferSweepScaleFromText(txt);
        if (sheetDartsScale === undefined) sheetDartsScale = inferDartsScaleFromText(txt);
        if (sheetMoneyScale === undefined) {
          sheetMoneyScale = inferMoneyScaleFromText(stripNonPnlScaleClauses(txt));
        }
      }
    }
    if (headerLabelText) {
      bannerText += " " + headerLabelText;
      if (!sheetCcy) sheetCcy = inferCurrencyFromText(headerLabelText);
      if (sheetAumScale === undefined) sheetAumScale = inferAumScaleFromText(headerLabelText);
      if (sheetSweepScale === undefined) sheetSweepScale = inferSweepScaleFromText(headerLabelText);
      if (sheetDartsScale === undefined) sheetDartsScale = inferDartsScaleFromText(headerLabelText);
      if (sheetMoneyScale === undefined) sheetMoneyScale = inferMoneyScaleFromText(stripNonPnlScaleClauses(headerLabelText));
    }

    if (!sheetCcy) {
      for (let r = headerRow + 1; r <= Math.min(sheet.rowCount, headerRow + 45) && !sheetCcy; r++) {
        for (const pc of periodCols) {
          const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
          const nfCcy = inferCurrencyFromNumFmt(cell?.numFmt);
          if (nfCcy) {
            sheetCcy = nfCcy;
            break;
          }
        }
      }
    }

    const resolvedSheetCcy = sheetCcy ?? "USD";
    const baseMoneyScale = sheetMoneyScale ?? 1;
    const baseAumScale = sheetAumScale ?? baseMoneyScale;
    const baseSweepScale = sheetSweepScale ?? baseMoneyScale;
    const baseDartsScale = sheetDartsScale ?? 1;

    const extractedRows: ExtractedRow[] = [];
    const numericDataRowLabels: string[] = [];
    let hasUnclassifiedRevRow = false;
    let curMoneyScale = baseMoneyScale;
    let curAumScale = baseAumScale;
    let curSweepScale = baseSweepScale;
    let curDartsScale = baseDartsScale;
    let curSectionCcy = resolvedSheetCcy;

    for (let r = headerRow + 1; r <= sheet.rowCount; r++) {
      let label = getRowString(sheet, r, labelCol);
      if (!label && labelCol > 1) label = getRowString(sheet, r, 1);
      if (!label) continue;

      let hasAnyNumeric = false;
      for (const pc of periodCols) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
        if (cellErrorCode(cell) !== null || parseNumericWithCurrency(cell).value !== undefined) {
          hasAnyNumeric = true;
          break;
        }
      }

      if (!hasAnyNumeric) {
        // Ignore pure footnotes (e.g. "Note: Parent Bank CET1 ratio is 15.3%") for scale/sector heuristics
        if (/^\s*(?:note|footnote|source)\b/i.test(label)) continue;
        const isAumSection = /\b(?:aum|assets?\s+under\s+management|client\s+assets?|invested\s+assets?)\b/i.test(label);
        const subAum = inferAumScaleFromText(label) ?? (isAumSection ? inferMoneyScaleFromText(label) : undefined);
        const subSweep = inferSweepScaleFromText(label);
        const subDarts = inferDartsScaleFromText(label);
        const hasExplicitMoneyCcy = new RegExp(CCY_TOK, "i").test(label);
        const isStructuralScaleHeader =
          /\b(?:p&l|income\s+statement|statement\s+of\s+operations|revenues?|expenses?|balance\s+sheet|brokerage)\b/i.test(label) &&
          /\(\s*(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|'?000s?)\s*\)/i.test(label);
        const strippedSec = stripNonPnlScaleClauses(label);
        const subMoney = !isAumSection && (hasExplicitMoneyCcy || isStructuralScaleHeader) ? inferMoneyScaleFromText(strippedSec) : undefined;
        const isStructuralCcy = new RegExp(`\\([^)]*${CCY_TOK}[^)]*\\)|\\bin\\s+(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\\b`, "i").test(label);
        const subCcy = isStructuralCcy ? inferCurrencyFromText(label) : undefined;
        if (subAum !== undefined) curAumScale = subAum;
        if (subSweep !== undefined) curSweepScale = subSweep;
        if (subMoney !== undefined) curMoneyScale = subMoney;
        if (subDarts !== undefined) curDartsScale = subDarts;
        if (subCcy) curSectionCcy = subCcy;
        continue;
      }

      numericDataRowLabels.push(label);
      const classified = classifyWealthRow(label);
      if (!classified) {
        if (/\b(?:revenues?|fees?|aladdin|securities\s+lending|performance\s+fees?|investment\s+banking)\b/i.test(label) && !/\b(?:ratio|margin|%|bps|growth)\b/i.test(label)) {
          hasUnclassifiedRevRow = true;
        }
        continue;
      }

      extractedRows.push({
        row: r,
        label,
        classified,
        sectionMoneyScale: curMoneyScale,
        sectionAumScale: curAumScale,
        sectionSweepScale: curSweepScale,
        sectionDartsScale: curDartsScale,
        sectionCcy: curSectionCcy,
      });
    }

    if (isNonWealthSheet(sheet.name, bannerText, extractedRows, numericDataRowLabels.join(" "))) continue;

    let finalSheetCcy = resolvedSheetCcy;
    if (!sheetCcy) {
      const ccyCounts = new Map<string, number>();
      for (const er of extractedRows) {
        const rowC = inferCurrencyFromText(er.label);
        if (rowC) ccyCounts.set(rowC, (ccyCounts.get(rowC) ?? 0) + 1);
      }
      if (ccyCounts.size === 1) {
        const onlyCcy = [...ccyCounts.keys()][0]!;
        sheetCcy = onlyCcy;
        finalSheetCcy = onlyCcy;
        for (const er of extractedRows) {
          if (er.sectionCcy === "USD") er.sectionCcy = onlyCcy;
        }
      }
    }

    if (!currencyDetected && sheetCcy) {
      workbookCurrency = sheetCcy;
      currencyDetected = true;
    }

    // Sheet-level whole-percent voting (immune to out-of-bounds [1..2.5] decimals!)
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
        if (av >= 2.5 && av <= 100) sheetWholePctVotes += 3;
        else if (av > 0 && av <= 1) sheetDecPctVotes += 2;
      }
    }
    const sheetUsesWholePct = sheetWholePctVotes > 0 && sheetWholePctVotes >= sheetDecPctVotes;

    const sortedPeriodCols = [...periodCols].sort(
      (a, b) => periodChronoKey(a.label, a.col) - periodChronoKey(b.label, b.col),
    );
    // RT69-13: Infer period months for explicit quarter-end/half-year dates ("Mar 31, 2025", "Jun 30, 2025") from consecutive date deltas!
    let inferredExplicitDateMonths: number | undefined;
    const explicitDates = sortedPeriodCols.map((c) => parseExplicitDateMs(c.label)).filter((d): d is number => d !== null);
    if (explicitDates.length >= 2) {
      const deltas: number[] = [];
      for (let i = 1; i < explicitDates.length; i++) {
        const d = (explicitDates[i]! - explicitDates[i - 1]!) / 86_400_000;
        if (d > 20 && d < 400) deltas.push(d);
      }
      if (deltas.length > 0) {
        const avgDays = deltas.reduce((a, b) => a + b, 0) / deltas.length;
        const approxMo = avgDays / 30.44;
        inferredExplicitDateMonths = approxMo < 4.5 ? 3 : approxMo < 7.5 ? 6 : approxMo < 10.5 ? 9 : 12;
      }
    }
    const sheetSchedules: WealthPeriodSchedule[] = [];
    const prevSweepBySeries = new Map<string, { period: string; value: number; ref: WealthCellRef }>();
    const prevMarginBySeries = new Map<string, { period: string; value: number; ref: WealthCellRef }>();

    for (const pc of sortedPeriodCols) {
      const rawPInfo = parsePeriodInfo(pc.label);
      const isExpDate = parseExplicitDateMs(pc.label) !== null;
      const pInfo: PeriodKindInfo =
        isExpDate && inferredExplicitDateMonths !== undefined
          ? {
              ...rawPInfo,
              months: inferredExplicitDateMonths,
              defaultTradingDays: inferredExplicitDateMonths * 21,
            }
          : rawPInfo;

      interface ValEntry {
        value: number;
        ref: WealthCellRef;
        priority: number;
        localScale: number;
        rowCcy: string;
        crossCcyBlocked?: boolean;
      }

      const vals = new Map<WealthKey, ValEntry>();
      const erroredKeys = new Map<WealthKey, { code: string; ref: WealthCellRef }>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        const ref: WealthCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const errCode = cellErrorCode(cell);
        if (errCode !== null) {
          if (!erroredKeys.has(er.classified.key)) erroredKeys.set(er.classified.key, { code: errCode, ref });
          continue;
        }
        const parsed = parseNumericWithCurrency(cell);
        if (parsed.value === undefined) continue;

        let val = parsed.value;
        let localScale = 1;
        let rowCcy = er.sectionCcy ?? finalSheetCcy;
        const k = er.classified.key;

        if (AUM_KEYS.has(k) || MONEY_KEYS.has(k) || PER_TRADE_KEYS.has(k)) {
          const explicitCellCcy = parsed.explicitCcy ?? inferCurrencyFromNumFmt(cell?.numFmt) ?? inferCurrencyFromText(er.label);
          if (explicitCellCcy) rowCcy = explicitCellCcy;
        }

        if (AUM_KEYS.has(k)) {
          const rowSc = inferAumScaleFromText(er.label) ?? inferMoneyScaleFromText(er.label);
          localScale = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionAumScale ?? baseAumScale);
          val *= localScale;
          if (k === "NET_NEW_ASSETS" && er.classified.isOutflowSign && val > 0) val = -val;
        } else if (k === "CLIENT_CASH_SWEEP") {
          const rowSc = inferSweepScaleFromText(er.label) ?? inferMoneyScaleFromText(er.label);
          localScale = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionSweepScale ?? baseSweepScale);
          val *= localScale;
        } else if (MONEY_KEYS.has(k)) {
          const rowSc = inferMoneyScaleFromText(er.label);
          localScale = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionMoneyScale ?? baseMoneyScale);
          val *= localScale;
        } else if (DARTS_KEYS.has(k)) {
          const rowSc = inferDartsScaleFromText(er.label) ?? inferMoneyScaleFromText(er.label);
          localScale = parsed.hasInlineSuffix ? 1 : (rowSc ?? er.sectionDartsScale ?? baseDartsScale);
          val *= localScale;
        } else if (BPS_KEYS.has(k)) {
          // RT69-06: Respect explicit bps, Excel % numFmt, "%" sign, sheetUsesWholePct & low-fee ETF decimals cleanly!
          if (parsed.hadBps || /\bbps\b|basis\s+points?/i.test(er.label)) {
            // Already in bps
          } else if (cellHasRealPercentFmt(cell)) {
            val *= 10_000;
          } else if (parsed.hadPercentSign) {
            val *= 100; // "0.35%" -> 35 bps, "0.08%" -> 8 bps
          } else if (er.classified.isFeePctNotBps) {
            if (sheetUsesWholePct) {
              val *= 100;
            } else {
              val = Math.abs(val) < 0.05 ? val * 10_000 : val * 100;
            }
          } else if (sheetUsesWholePct && Math.abs(val) > 0 && Math.abs(val) < 5) {
            val *= 100; // Whole-pct sheet unlabeled "0.35" -> 35 bps, "0.04" -> 4 bps
          } else if (Math.abs(val) > 0 && Math.abs(val) < 0.02) {
            val *= 10_000; // Decimal fee rate like 0.0035 -> 35 bps
          } else if (Math.abs(val) >= 0.02 && Math.abs(val) < 1.5) {
            val *= 100; // Unlabeled whole-pct fee rate like 0.04 -> 4 bps, 0.35 -> 35 bps
          }
        } else if (PCT_KEYS.has(k)) {
          if (cellHasRealPercentFmt(cell)) {
            // Excel decimal percent already normalized
          } else if (parsed.hadBps || /\bbps\b/i.test(er.label)) {
            val /= 10_000;
          } else if (parsed.hadPercentSign) {
            val /= 100;
          } else if (sheetUsesWholePct) {
            val /= 100;
          }
        }

        let crossCcyBlocked = false;
        if ((AUM_KEYS.has(k) || MONEY_KEYS.has(k) || PER_TRADE_KEYS.has(k)) && rowCcy !== finalSheetCcy) {
          crossCcyBlocked = true;
          addWarning(
            `Cross-currency row detected on ${sheet.name}!${addr} (${er.label}: ${rowCcy} vs sheet ${finalSheetCcy}) — excluded from arithmetic proofs to prevent silent FX mixing.`,
          );
        }

        const prev = vals.get(k);
        if (!prev || er.classified.priority > prev.priority) {
          vals.set(k, { value: val, ref, priority: er.classified.priority, localScale, rowCcy, crossCcyBlocked });
        }
      }

      const unitForKey = (k: WealthKey): WealthCheckUnit => {
        if (PCT_KEYS.has(k)) return "PERCENT";
        if (BPS_KEYS.has(k)) return "BPS";
        if (DARTS_KEYS.has(k)) return "COUNT";
        if (DAY_KEYS.has(k)) return "DAYS";
        return "CURRENCY";
      };

      for (const [ek, info] of erroredKeys.entries()) {
        checkSeq++;
        checks.push({
          id: `WM-${checkSeq}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: finalSheetCcy,
          accountKey: `WM_ERR_${ek}`,
          label: `Formula Error in ${info.ref.label ?? ek} (${pc.label})`,
          expected: "Finite Value",
          actual: info.code,
          unit: unitForKey(ek),
          status: "FAIL",
          detail: `${info.ref.sheet}!${info.ref.address} (${info.ref.label ?? ek}) evaluated to Excel error ${info.code}.`,
          refs: [info.ref],
        });
      }

      const localMoneyTol = (...entries: Array<ValEntry | undefined>): number => {
        if (userMat !== undefined) return Math.max(userMat, 1e-6);
        let maxSc = 1;
        for (const e of entries) if (e && e.localScale > maxSc) maxSc = e.localScale;
        return Math.max(0.015 * maxSc, 1e-2);
      };
      const moneyTol = userMat !== undefined ? Math.max(userMat, 1e-6) : Math.max(0.015 * baseMoneyScale, 1e-2);
      const pctTol = userMat === 0 ? 1e-4 : 0.0025;
      const bpsTol = userMat === 0 ? 0.05 : 0.5;

      const getVal = (k: WealthKey): ValEntry | undefined => {
        if (erroredKeys.has(k)) return undefined;
        const v = vals.get(k);
        if (!v || v.crossCcyBlocked) return undefined;
        return v;
      };

      const begAumE = getVal("BEG_AUM");
      const nnaE = getVal("NET_NEW_ASSETS");
      const mktAppE = getVal("MARKET_APPRECIATION");
      const fxAumE = getVal("FX_IMPACT_AUM");
      const endAumE = getVal("END_AUM");
      const feeAumE = getVal("FEE_BASED_AUM");
      const feeMixE = getVal("FEE_BASED_MIX");
      const nnaGrE = getVal("NNA_GROWTH_PCT");
      const advFeeE = getVal("ADVISORY_FEES");
      const feeBpsE = getVal("EFFECTIVE_FEE_BPS");
      const sweepBalE = getVal("CLIENT_CASH_SWEEP");
      const sweepNiiE = getVal("SWEEP_NII");
      const sweepYldE = getVal("SWEEP_YIELD");
      const marginLoanE = getVal("MARGIN_LOANS");
      const marginNiiE = getVal("MARGIN_NII");
      const marginYldE = getVal("MARGIN_YIELD");
      const dartsE = getVal("DARTS");
      const tradDaysE = getVal("TRADING_DAYS");
      const revTradeE = getVal("REV_PER_TRADE");
      const tradRevE = getVal("TRADING_REV");
      const totNiiE = getVal("TOTAL_NII");
      const otherRevE = getVal("OTHER_REV");
      const totRevE = getVal("TOTAL_REV");
      const compExpE = getVal("COMP_EXPENSE");
      const compRatioE = getVal("COMP_RATIO");
      const opexE = getVal("TOTAL_OPEX");
      const preTaxE = getVal("PRETAX_INCOME");
      const preTaxMgnE = getVal("PRETAX_MARGIN");

      const sched: WealthPeriodSchedule = {
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: finalSheetCcy,
        monthsInPeriod: pInfo.months,
        begAum: begAumE?.value,
        netNewAssets: nnaE?.value,
        marketAppreciation: mktAppE?.value,
        fxImpactAum: fxAumE?.value,
        endAum: endAumE?.value,
        feeBasedAum: feeAumE?.value,
        feeBasedMixPct: feeMixE?.value,
        nnaGrowthPct: nnaGrE?.value,
        advisoryFees: advFeeE?.value,
        effectiveFeeBps: feeBpsE?.value,
        clientCashSweep: sweepBalE?.value,
        sweepNii: sweepNiiE?.value,
        sweepYieldPct: sweepYldE?.value,
        marginLoans: marginLoanE?.value,
        marginNii: marginNiiE?.value,
        marginYieldPct: marginYldE?.value,
        darts: dartsE?.value,
        tradingDays: tradDaysE?.value,
        revPerTrade: revTradeE?.value,
        tradingRev: tradRevE?.value,
        totalNii: totNiiE?.value,
        otherRev: otherRevE?.value,
        totalRevenue: totRevE?.value,
        compExpense: compExpE?.value,
        compRatioPct: compRatioE?.value,
        totalOpex: opexE?.value,
        preTaxIncome: preTaxE?.value,
        preTaxMarginPct: preTaxMgnE?.value,
        moneyTol,
        begAumRefAddr: begAumE?.ref.address,
        endAumRefAddr: endAumE?.ref.address,
      };

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: WealthCheckUnit,
        status: WealthCheckStatus,
        detail: string,
        refs: WealthCellRef[],
        variance?: number,
      ) => {
        checkSeq++;
        checks.push({
          id: `WM-${checkSeq}`,
          sheet: sheet.name,
          period: pc.label,
          periodColIdx: pc.col,
          currency: finalSheetCcy,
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

      // Comprehensive domain guards
      let begAumInvalid = false;
      let endAumInvalid = false;
      let feeAumInvalid = false;
      let feeMixInvalid = false;
      let feeBpsInvalid = false;
      let advFeeInvalid = false;
      let sweepBalInvalid = false;
      let sweepYldInvalid = false;
      let marginLoanInvalid = false;
      let marginYldInvalid = false;
      let dartsInvalid = false;
      let tradDaysInvalid = false;
      let revTradeInvalid = false;
      let tradRevInvalid = false;
      let totRevInvalid = false;
      let compRatioInvalid = false;
      let preTaxMgnInvalid = false;

      if (begAumE && begAumE.value < 0) {
        begAumInvalid = true;
        pushCheck("WM_BEG_AUM_DOMAIN_ERR", `Negative Beginning AUM (${pc.label})`, ">= 0", begAumE.value, "CURRENCY", "FAIL", `Beginning AUM (${formatWealthMoney(begAumE.value, finalSheetCcy)}) cannot be negative.`, [begAumE.ref]);
      }
      if (endAumE && endAumE.value < 0) {
        endAumInvalid = true;
        pushCheck("WM_END_AUM_DOMAIN_ERR", `Negative Ending AUM (${pc.label})`, ">= 0", endAumE.value, "CURRENCY", "FAIL", `Ending AUM (${formatWealthMoney(endAumE.value, finalSheetCcy)}) cannot be negative.`, [endAumE.ref]);
      }
      if (feeAumE && feeAumE.value < 0) {
        feeAumInvalid = true;
        pushCheck("WM_FEE_AUM_DOMAIN_ERR", `Negative Fee-Based AUM (${pc.label})`, ">= 0", feeAumE.value, "CURRENCY", "FAIL", `Fee-Based AUM (${formatWealthMoney(feeAumE.value, finalSheetCcy)}) cannot be negative.`, [feeAumE.ref]);
      } else if (feeAumE && endAumE && !endAumInvalid && endAumE.value > 0 && feeAumE.value > endAumE.value * 1.001) {
        feeAumInvalid = true;
        pushCheck("WM_FEE_AUM_DOMAIN_ERR", `Fee-Based AUM Exceeds Total AUM (${pc.label})`, `<= ${formatWealthMoney(endAumE.value, finalSheetCcy)}`, feeAumE.value, "CURRENCY", "FAIL", `Fee-Based AUM (${formatWealthMoney(feeAumE.value, finalSheetCcy)}) exceeds Total Ending AUM (${formatWealthMoney(endAumE.value, finalSheetCcy)}).`, [feeAumE.ref, endAumE.ref]);
      }
      if (feeMixE && (feeMixE.value < 0 || feeMixE.value > 1.0)) {
        feeMixInvalid = true;
        pushCheck("WM_FEE_MIX_DOMAIN_ERR", `Fee-Based AUM Mix Out of Bounds (${pc.label})`, "0.00% .. 100.00%", feeMixE.value, "PERCENT", "FAIL", `Fee-Based Mix (${(feeMixE.value * 100).toFixed(2)}%) must be in [0%, 100%].`, [feeMixE.ref]);
      }
      if (feeBpsE && (feeBpsE.value < 0 || feeBpsE.value > 500)) {
        feeBpsInvalid = true;
        pushCheck("WM_FEE_BPS_DOMAIN_ERR", `Effective Advisory Fee Rate Out of Bounds (${pc.label})`, "0.0 .. 500.0 bps", feeBpsE.value, "BPS", "FAIL", `Effective Advisory Fee Rate (${feeBpsE.value.toFixed(1)} bps) is outside institutional bounds [0, 500 bps].`, [feeBpsE.ref]);
      }
      if (advFeeE && advFeeE.value < 0) {
        advFeeInvalid = true;
        pushCheck("WM_ADV_FEES_DOMAIN_ERR", `Negative Advisory & Management Fees (${pc.label})`, ">= 0", advFeeE.value, "CURRENCY", "FAIL", `Advisory Fees (${formatWealthMoney(advFeeE.value, finalSheetCcy)}) cannot be negative.`, [advFeeE.ref]);
      }
      if (sweepBalE && sweepBalE.value < 0) {
        sweepBalInvalid = true;
        pushCheck("WM_SWEEP_BAL_DOMAIN_ERR", `Negative Client Cash Sweep Balance (${pc.label})`, ">= 0", sweepBalE.value, "CURRENCY", "FAIL", `Client Cash Sweep (${formatWealthMoney(sweepBalE.value, finalSheetCcy)}) cannot be negative.`, [sweepBalE.ref]);
      }
      if (sweepYldE && (sweepYldE.value < 0 || sweepYldE.value > 0.25)) {
        sweepYldInvalid = true;
        pushCheck("WM_SWEEP_YIELD_DOMAIN_ERR", `Client Cash Sweep Yield Out of Bounds (${pc.label})`, "0.00% .. 25.00%", sweepYldE.value, "PERCENT", "FAIL", `Client Cash Sweep Yield (${(sweepYldE.value * 100).toFixed(2)}%) is outside institutional bounds [0%, 25%].`, [sweepYldE.ref]);
      }
      if (marginLoanE && marginLoanE.value < 0) {
        marginLoanInvalid = true;
        pushCheck("WM_MARGIN_LOAN_DOMAIN_ERR", `Negative Margin Loan Receivables (${pc.label})`, ">= 0", marginLoanE.value, "CURRENCY", "FAIL", `Margin Loans (${formatWealthMoney(marginLoanE.value, finalSheetCcy)}) cannot be negative.`, [marginLoanE.ref]);
      }
      if (marginYldE && (marginYldE.value < 0 || marginYldE.value > 0.35)) {
        marginYldInvalid = true;
        pushCheck("WM_MARGIN_YIELD_DOMAIN_ERR", `Margin Loan Yield Out of Bounds (${pc.label})`, "0.00% .. 35.00%", marginYldE.value, "PERCENT", "FAIL", `Margin Loan Yield (${(marginYldE.value * 100).toFixed(2)}%) is outside institutional bounds [0%, 35%].`, [marginYldE.ref]);
      }
      if (dartsE && dartsE.value < 0) {
        dartsInvalid = true;
        pushCheck("WM_DARTS_DOMAIN_ERR", `Negative DARTs Volume (${pc.label})`, ">= 0", dartsE.value, "COUNT", "FAIL", `DARTs (${formatQty(dartsE.value)}) cannot be negative.`, [dartsE.ref]);
      }
      if (tradDaysE && (tradDaysE.value <= 0 || tradDaysE.value > 366)) {
        tradDaysInvalid = true;
        pushCheck("WM_TRADING_DAYS_DOMAIN_ERR", `Trading Days Out of Bounds (${pc.label})`, "1 .. 366 days", tradDaysE.value, "DAYS", "FAIL", `Trading Days (${tradDaysE.value}) must be in [1, 366].`, [tradDaysE.ref]);
      }
      if (revTradeE && revTradeE.value < 0) {
        revTradeInvalid = true;
        pushCheck("WM_REV_TRADE_DOMAIN_ERR", `Negative Revenue per Trade (${pc.label})`, ">= 0", revTradeE.value, "CURRENCY", "FAIL", `Revenue per Trade (${formatWealthMoney(revTradeE.value, finalSheetCcy)}) cannot be negative.`, [revTradeE.ref]);
      }
      if (tradRevE && tradRevE.value < 0) {
        tradRevInvalid = true;
        pushCheck("WM_TRADING_REV_DOMAIN_ERR", `Negative Trading & Commission Revenue (${pc.label})`, ">= 0", tradRevE.value, "CURRENCY", "FAIL", `Trading & Commission Revenue (${formatWealthMoney(tradRevE.value, finalSheetCcy)}) cannot be negative.`, [tradRevE.ref]);
      }
      if (totRevE && totRevE.value < 0) {
        totRevInvalid = true;
        pushCheck("WM_TOTAL_REV_DOMAIN_ERR", `Negative Total Revenue (${pc.label})`, ">= 0", totRevE.value, "CURRENCY", "FAIL", `Total Revenue (${formatWealthMoney(totRevE.value, finalSheetCcy)}) cannot be negative.`, [totRevE.ref]);
      }
      if (compRatioE && (compRatioE.value < 0 || compRatioE.value > 1.5)) {
        compRatioInvalid = true;
        pushCheck("WM_COMP_RATIO_DOMAIN_ERR", `Compensation Ratio Out of Bounds (${pc.label})`, "0.00% .. 150.00%", compRatioE.value, "PERCENT", "FAIL", `Compensation Ratio (${(compRatioE.value * 100).toFixed(2)}%) is outside institutional bounds.`, [compRatioE.ref]);
      }
      if (preTaxMgnE && preTaxMgnE.value > 1.0) {
        preTaxMgnInvalid = true;
        pushCheck("WM_PRETAX_MGN_DOMAIN_ERR", `Pre-Tax Margin Exceeds 100% (${pc.label})`, "<= 100.00%", preTaxMgnE.value, "PERCENT", "FAIL", `Pre-Tax Margin (${(preTaxMgnE.value * 100).toFixed(2)}%) cannot exceed 100%.`, [preTaxMgnE.ref]);
      }

      // 1. AUM Rollforward Proof (Beg AUM + NNA + Market Appreciation [+ FX] = End AUM)
      if (begAumE && !begAumInvalid && nnaE && mktAppE && endAumE && !endAumInvalid) {
        const fxVal = fxAumE ? fxAumE.value : 0;
        const expEnd = begAumE.value + nnaE.value + mktAppE.value + fxVal;
        const diff = endAumE.value - expEnd;
        const tol = Math.max(
          localMoneyTol(begAumE, nnaE, mktAppE, fxAumE, endAumE),
          userMat === 0 ? 1e-4 : 0.001 * Math.max(Math.abs(expEnd), Math.abs(endAumE.value)),
        );
        const refs: WealthCellRef[] = [begAumE.ref, nnaE.ref, mktAppE.ref];
        if (fxAumE) refs.push(fxAumE.ref);
        refs.push(endAumE.ref);
        pushCheck(
          "WM_AUM_ROLLFORWARD_PROOF",
          `AUM Rollforward Bridge Proof (${pc.label})`,
          expEnd,
          endAumE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Beg AUM (${formatWealthMoney(begAumE.value, finalSheetCcy)}) + NNA (${formatWealthMoney(nnaE.value, finalSheetCcy)}) + Market (${formatWealthMoney(mktAppE.value, finalSheetCcy)})${fxAumE ? ` + FX (${formatWealthMoney(fxVal, finalSheetCcy)})` : ""} = ${formatWealthMoney(expEnd, finalSheetCcy)} vs Ending AUM ${formatWealthMoney(endAumE.value, finalSheetCcy)}.`,
          refs,
          diff,
        );
      }

      // 3. Organic Net New Asset (NNA) Growth Rate Proof
      if (nnaE && begAumE && !begAumInvalid && begAumE.value > 0 && nnaGrE) {
        const annFactor = 12 / pInfo.months;
        let expGr = (nnaE.value * annFactor) / begAumE.value;
        let modeNote = pInfo.months < 12 ? "Annualized NNA" : "NNA";
        if (pInfo.months < 12 && Math.abs(nnaGrE.value - expGr) > pctTol) {
          const unann = nnaE.value / begAumE.value;
          if (Math.abs(nnaGrE.value - unann) <= pctTol) {
            expGr = unann;
            modeNote = "Period NNA";
          }
        }
        const diff = nnaGrE.value - expGr;
        pushCheck(
          "WM_NNA_GROWTH_PROOF",
          `Organic Net New Asset (NNA) Growth Rate Proof (${pc.label})`,
          expGr,
          nnaGrE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `${modeNote} (${formatWealthMoney(nnaE.value, finalSheetCcy)}) / Beginning AUM (${formatWealthMoney(begAumE.value, finalSheetCcy)}) = ${(expGr * 100).toFixed(2)}% vs reported ${(nnaGrE.value * 100).toFixed(2)}%.`,
          [nnaE.ref, begAumE.ref, nnaGrE.ref],
          diff,
        );
      }

      // 4. Effective Advisory / Management Fee Rate (bps) Proof
      const validBegAum = begAumE && !begAumInvalid ? begAumE.value : undefined;
      const validEndAum = endAumE && !endAumInvalid ? endAumE.value : undefined;
      const avgAum =
        validBegAum !== undefined && validEndAum !== undefined && validBegAum + validEndAum > 0
          ? (validBegAum + validEndAum) / 2
          : undefined;
      const primaryAum = avgAum ?? (validEndAum !== undefined && validEndAum > 0 ? validEndAum : undefined);
      if (advFeeE && !advFeeInvalid && primaryAum !== undefined && feeBpsE && !feeBpsInvalid) {
        const annFactor = 12 / pInfo.months;
        const annFee = advFeeE.value * annFactor;
        let usedAum = primaryAum;
        let aumLabel = avgAum ? "Avg AUM" : "Ending AUM";
        let expBps = (annFee / usedAum) * 10_000;
        if (avgAum && validEndAum && validEndAum > 0 && Math.abs(feeBpsE.value - expBps) > bpsTol) {
          const endBps = (annFee / validEndAum) * 10_000;
          if (Math.abs(feeBpsE.value - endBps) <= bpsTol) {
            usedAum = validEndAum;
            aumLabel = "Ending AUM";
            expBps = endBps;
          }
        }
        const refs: WealthCellRef[] = [advFeeE.ref];
        if (begAumE && !begAumInvalid && aumLabel === "Avg AUM") refs.push(begAumE.ref);
        if (endAumE && !endAumInvalid) refs.push(endAumE.ref);
        refs.push(feeBpsE.ref);
        const diff = feeBpsE.value - expBps;
        pushCheck(
          "WM_FEE_RATE_BPS_PROOF",
          `Effective Advisory Fee Rate (bps) Proof (${pc.label})`,
          expBps,
          feeBpsE.value,
          "BPS",
          Math.abs(diff) <= bpsTol ? "PASS" : "FAIL",
          `Annualized Advisory Fees (${formatWealthMoney(annFee, finalSheetCcy)}) / ${aumLabel} (${formatWealthMoney(usedAum, finalSheetCcy)}) × 10,000 = ${expBps.toFixed(1)} bps vs reported ${feeBpsE.value.toFixed(1)} bps.`,
          refs,
          diff,
        );
      }

      // 5. Fee-Based / Advisory AUM Mix % Proof
      if (feeAumE && !feeAumInvalid && endAumE && !endAumInvalid && endAumE.value > 0 && feeMixE && !feeMixInvalid) {
        const expMix = feeAumE.value / endAumE.value;
        const diff = feeMixE.value - expMix;
        pushCheck(
          "WM_FEE_BASED_MIX_PROOF",
          `Fee-Based Advisory AUM Mix % Proof (${pc.label})`,
          expMix,
          feeMixE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Fee-Based AUM (${formatWealthMoney(feeAumE.value, finalSheetCcy)}) / Ending AUM (${formatWealthMoney(endAumE.value, finalSheetCcy)}) = ${(expMix * 100).toFixed(2)}% vs reported ${(feeMixE.value * 100).toFixed(2)}%.`,
          [feeAumE.ref, endAumE.ref, feeMixE.ref],
          diff,
        );
      }

      // 6. Client Cash Sweep / Bank Deposit NII Yield Proof (supports Avg Sweep Balance across contiguous periods + Ending fallback!)
      const seriesKey = isExpDate ? "DATE" : pInfo.kind;
      const prevSw = prevSweepBySeries.get(seriesKey);
      const validPrevSw = prevSw && areContiguousPeriods(prevSw.period, pc.label) && prevSw.value >= 0 ? prevSw : undefined;
      if (sweepNiiE && sweepBalE && !sweepBalInvalid && sweepBalE.value > 0 && sweepYldE && !sweepYldInvalid) {
        const annNii = sweepNiiE.value * (12 / pInfo.months);
        const avgSw = validPrevSw ? (validPrevSw.value + sweepBalE.value) / 2 : undefined;
        let usedSw = avgSw ?? sweepBalE.value;
        let swLabel = avgSw ? "Avg Sweep Balance" : "Ending Sweep Balance";
        let expYld = annNii / usedSw;
        if (avgSw && Math.abs(sweepYldE.value - expYld) > pctTol) {
          const endYld = annNii / sweepBalE.value;
          if (Math.abs(sweepYldE.value - endYld) <= pctTol) {
            usedSw = sweepBalE.value;
            swLabel = "Ending Sweep Balance";
            expYld = endYld;
          }
        }
        const refs: WealthCellRef[] = [sweepNiiE.ref];
        if (validPrevSw && swLabel === "Avg Sweep Balance") refs.push(validPrevSw.ref);
        refs.push(sweepBalE.ref, sweepYldE.ref);
        const diff = sweepYldE.value - expYld;
        pushCheck(
          "WM_SWEEP_YIELD_PROOF",
          `Client Cash Sweep NII Yield Proof (${pc.label})`,
          expYld,
          sweepYldE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Annualized Sweep NII (${formatWealthMoney(annNii, finalSheetCcy)}) / ${swLabel} (${formatWealthMoney(usedSw, finalSheetCcy)}) = ${(expYld * 100).toFixed(2)}% vs reported ${(sweepYldE.value * 100).toFixed(2)}%.`,
          refs,
          diff,
        );
      }
      if (sweepBalE && !sweepBalInvalid) {
        prevSweepBySeries.set(seriesKey, { period: pc.label, value: sweepBalE.value, ref: sweepBalE.ref });
      }

      // 7. Brokerage Trading Revenue (DARTs × Trading Days × Rev/Trade) Proof
      if (dartsE && !dartsInvalid && revTradeE && !revTradeInvalid && tradRevE && !tradRevInvalid && (!tradDaysE || !tradDaysInvalid)) {
        const daysUsed = tradDaysE ? tradDaysE.value : pInfo.defaultTradingDays;
        const expTradRev = dartsE.value * daysUsed * revTradeE.value;
        const diff = tradRevE.value - expTradRev;
        const tol = Math.max(
          localMoneyTol(tradRevE),
          userMat === 0 ? 1e-4 : 0.005 * Math.max(Math.abs(expTradRev), Math.abs(tradRevE.value)),
        );
        // RT69-13: When TRADING_DAYS is omitted on quarterly periods, actual US equity quarters span 60..65 trading days!
        let status: WealthCheckStatus = Math.abs(diff) <= tol ? "PASS" : "FAIL";
        let detailDaysNote = `${daysUsed} trading days`;
        if (status === "FAIL" && !tradDaysE && pInfo.months === 3 && dartsE.value > 0 && revTradeE.value > 0) {
          const impliedDays = tradRevE.value / (dartsE.value * revTradeE.value);
          if (impliedDays >= 59.5 && impliedDays <= 65.5) {
            status = "PASS";
            detailDaysNote = `~${impliedDays.toFixed(1)} trading days (within 60–65 Qtr range; default 63)`;
          }
        }
        const refs: WealthCellRef[] = [dartsE.ref];
        if (tradDaysE) refs.push(tradDaysE.ref);
        refs.push(revTradeE.ref, tradRevE.ref);
        pushCheck(
          "WM_DARTS_REV_PROOF",
          `Brokerage Trading Revenue (DARTs × Days × Rev/Trade) Proof (${pc.label})`,
          expTradRev,
          tradRevE.value,
          "CURRENCY",
          status,
          `DARTs (${formatQty(dartsE.value)}) × ${detailDaysNote} × Rev/Trade (${formatWealthMoney(revTradeE.value, finalSheetCcy)}) = ${formatWealthMoney(expTradRev, finalSheetCcy)} vs reported ${formatWealthMoney(tradRevE.value, finalSheetCcy)}.`,
          refs,
          diff,
        );
      }

      // 8. Margin Loan Yield / NIM Proof (supports Avg Margin Loans across contiguous periods + Ending fallback!)
      const prevMg = prevMarginBySeries.get(seriesKey);
      const validPrevMg = prevMg && areContiguousPeriods(prevMg.period, pc.label) && prevMg.value >= 0 ? prevMg : undefined;
      if (marginNiiE && marginLoanE && !marginLoanInvalid && marginLoanE.value > 0 && marginYldE && !marginYldInvalid) {
        const annMargin = marginNiiE.value * (12 / pInfo.months);
        const avgMg = validPrevMg ? (validPrevMg.value + marginLoanE.value) / 2 : undefined;
        let usedMg = avgMg ?? marginLoanE.value;
        let mgLabel = avgMg ? "Avg Margin Loans" : "Ending Margin Loans";
        let expMY = annMargin / usedMg;
        if (avgMg && Math.abs(marginYldE.value - expMY) > pctTol) {
          const endMY = annMargin / marginLoanE.value;
          if (Math.abs(marginYldE.value - endMY) <= pctTol) {
            usedMg = marginLoanE.value;
            mgLabel = "Ending Margin Loans";
            expMY = endMY;
          }
        }
        const refs: WealthCellRef[] = [marginNiiE.ref];
        if (validPrevMg && mgLabel === "Avg Margin Loans") refs.push(validPrevMg.ref);
        refs.push(marginLoanE.ref, marginYldE.ref);
        const diff = marginYldE.value - expMY;
        pushCheck(
          "WM_MARGIN_NIM_PROOF",
          `Margin Loan Yield / NIM Proof (${pc.label})`,
          expMY,
          marginYldE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Annualized Margin Interest (${formatWealthMoney(annMargin, finalSheetCcy)}) / ${mgLabel} (${formatWealthMoney(usedMg, finalSheetCcy)}) = ${(expMY * 100).toFixed(2)}% vs reported ${(marginYldE.value * 100).toFixed(2)}%.`,
          refs,
          diff,
        );
      }
      if (marginLoanE && !marginLoanInvalid) {
        prevMarginBySeries.set(seriesKey, { period: pc.label, value: marginLoanE.value, ref: marginLoanE.ref });
      }

      // 9. Total Wealth / Asset Management Revenue Bridge Proof (RT69-05: include BOTH Sweep + Margin NII when Total NII omitted & skip partial bridges with unlisted Aladdin/Tech/Perf fee rows!)
      const niiParts: ValEntry[] = totNiiE ? [totNiiE] : [sweepNiiE, marginNiiE].filter((x): x is ValEntry => Boolean(x));
      const revParts = [advFeeE, ...niiParts, tradRevE, otherRevE].filter((x): x is ValEntry => Boolean(x));
      const canRunRevBridge =
        totRevE &&
        !totRevInvalid &&
        !hasUnclassifiedRevRow &&
        revParts.length >= 2 &&
        (otherRevE !== undefined || revParts.length >= 3 || (totNiiE !== undefined && tradRevE !== undefined));
      if (canRunRevBridge) {
        const expTot = revParts.reduce((a, b) => a + b.value, 0);
        const diff = totRevE.value - expTot;
        const tol = Math.max(
          localMoneyTol(totRevE, ...revParts),
          userMat === 0 ? 1e-4 : 0.0015 * Math.max(Math.abs(expTot), Math.abs(totRevE.value)),
        );
        pushCheck(
          "WM_TOTAL_REV_BRIDGE_PROOF",
          `Wealth & Brokerage Total Revenue Bridge Proof (${pc.label})`,
          expTot,
          totRevE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Sum of ${revParts.length} Revenue Streams = ${formatWealthMoney(expTot, finalSheetCcy)} vs Total Revenue ${formatWealthMoney(totRevE.value, finalSheetCcy)}.`,
          [...revParts.map((p) => p.ref), totRevE.ref],
          diff,
        );
      }

      // 10. Advisor / Employee Compensation Ratio Proof
      if (compExpE && totRevE && !totRevInvalid && totRevE.value > 0 && compRatioE && !compRatioInvalid) {
        const expComp = Math.abs(compExpE.value) / totRevE.value;
        const diff = compRatioE.value - expComp;
        pushCheck(
          "WM_COMP_RATIO_PROOF",
          `Advisor & Employee Compensation Ratio Proof (${pc.label})`,
          expComp,
          compRatioE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Compensation (${formatWealthMoney(Math.abs(compExpE.value), finalSheetCcy)}) / Total Revenue (${formatWealthMoney(totRevE.value, finalSheetCcy)}) = ${(expComp * 100).toFixed(2)}% vs reported ${(compRatioE.value * 100).toFixed(2)}%.`,
          [compExpE.ref, totRevE.ref, compRatioE.ref],
          diff,
        );
      }

      // 11. Pre-Tax Income Bridge Proof (Total Revenue - Total Operating Expenses = Pre-Tax Income)
      if (totRevE && !totRevInvalid && opexE && preTaxE) {
        const expPt = totRevE.value - Math.abs(opexE.value);
        const diff = preTaxE.value - expPt;
        const tol = Math.max(
          localMoneyTol(totRevE, opexE, preTaxE),
          userMat === 0 ? 1e-4 : 0.0015 * Math.max(Math.abs(expPt), Math.abs(preTaxE.value)),
        );
        pushCheck(
          "WM_PRETAX_BRIDGE_PROOF",
          `Pre-Tax Operating Income Bridge Proof (${pc.label})`,
          expPt,
          preTaxE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `Total Revenue (${formatWealthMoney(totRevE.value, finalSheetCcy)}) − Total Expenses (${formatWealthMoney(Math.abs(opexE.value), finalSheetCcy)}) = ${formatWealthMoney(expPt, finalSheetCcy)} vs Pre-Tax Income ${formatWealthMoney(preTaxE.value, finalSheetCcy)}.`,
          [totRevE.ref, opexE.ref, preTaxE.ref],
          diff,
        );
      }

      // 12. Pre-Tax Operating Margin Proof
      if (preTaxE && totRevE && !totRevInvalid && totRevE.value > 0 && preTaxMgnE && !preTaxMgnInvalid) {
        const expPtm = preTaxE.value / totRevE.value;
        const diff = preTaxMgnE.value - expPtm;
        pushCheck(
          "WM_PRETAX_MARGIN_PROOF",
          `Pre-Tax Operating Margin Proof (${pc.label})`,
          expPtm,
          preTaxMgnE.value,
          "PERCENT",
          Math.abs(diff) <= pctTol ? "PASS" : "FAIL",
          `Pre-Tax Income (${formatWealthMoney(preTaxE.value, finalSheetCcy)}) / Total Revenue (${formatWealthMoney(totRevE.value, finalSheetCcy)}) = ${(expPtm * 100).toFixed(2)}% vs reported ${(preTaxMgnE.value * 100).toFixed(2)}%.`,
          [preTaxE.ref, totRevE.ref, preTaxMgnE.ref],
          diff,
        );
      }

      // ── 5 Independent AMBER Institutional Wealth & Brokerage Risk Watches ──
      // Watch 1: Net Client Asset Outflows (NNA < 0 or NNA Organic Growth < 0%)
      if ((nnaE && nnaE.value < 0) || (!nnaE && nnaGrE && nnaGrE.value < 0)) {
        const refs = [nnaE?.ref, nnaGrE?.ref].filter((x): x is WealthCellRef => Boolean(x));
        pushCheck(
          "WM_WATCH_NET_OUTFLOWS",
          `Net Client Asset Outflows (${pc.label})`,
          ">= 0",
          nnaE ? nnaE.value : nnaGrE!.value,
          nnaE ? "CURRENCY" : "PERCENT",
          "WARNING",
          nnaE
            ? `Net New Assets (${formatWealthMoney(nnaE.value, finalSheetCcy)}) are negative — institutional mandate redemptions or advisor attrition.`
            : `Organic NNA Growth (${(nnaGrE!.value * 100).toFixed(2)}%) is negative — net client asset outflows.`,
          refs,
        );
      }

      // Watch 2: Advisory Fee Rate Compression (< 25 bps)
      const effFeeBps =
        feeBpsE && !feeBpsInvalid
          ? feeBpsE.value
          : !feeBpsE && advFeeE && advFeeE.value >= 0 && primaryAum !== undefined
            ? ((advFeeE.value * (12 / pInfo.months)) / primaryAum) * 10_000
            : undefined;
      if (effFeeBps !== undefined && effFeeBps < 25) {
        const refs: WealthCellRef[] = [];
        if (feeBpsE?.ref) refs.push(feeBpsE.ref);
        if (advFeeE?.ref) refs.push(advFeeE.ref);
        if (begAumE && !begAumInvalid && avgAum !== undefined) refs.push(begAumE.ref);
        if (endAumE && !endAumInvalid) refs.push(endAumE.ref);
        pushCheck(
          "WM_WATCH_FEE_COMPRESSION",
          `Advisory Fee Rate Compression < 25 bps (${pc.label})`,
          ">= 25.0 bps",
          effFeeBps,
          "BPS",
          "WARNING",
          `Effective Advisory Fee Rate (${effFeeBps.toFixed(1)} bps) is below 25 bps — passive ETF/index mix shift or institutional fee compression.`,
          refs,
        );
      }

      // Watch 3: Elevated Advisor / Employee Compensation Ratio (> 60%)
      const effComp =
        compRatioE && !compRatioInvalid
          ? compRatioE.value
          : !compRatioE && compExpE && totRevE && !totRevInvalid && totRevE.value > 0
            ? Math.abs(compExpE.value) / totRevE.value
            : undefined;
      if (effComp !== undefined && effComp > 0.6) {
        const refs = [compRatioE?.ref, compExpE?.ref, totRevE?.ref].filter((x): x is WealthCellRef => Boolean(x));
        pushCheck(
          "WM_WATCH_HIGH_COMP_RATIO",
          `Elevated Compensation Ratio > 60% (${pc.label})`,
          "<= 60.00%",
          effComp,
          "PERCENT",
          "WARNING",
          `Compensation Ratio (${(effComp * 100).toFixed(2)}%) exceeds 60% — advisor payout grid inflation compressing operating leverage.`,
          refs,
        );
      }

      // Watch 4: Low Pre-Tax Operating Margin (< 20%)
      const effPtm =
        preTaxMgnE && !preTaxMgnInvalid
          ? preTaxMgnE.value
          : !preTaxMgnE && preTaxE && totRevE && !totRevInvalid && totRevE.value > 0
            ? preTaxE.value / totRevE.value
            : undefined;
      if (effPtm !== undefined && effPtm < 0.2) {
        const refs = [preTaxMgnE?.ref, preTaxE?.ref, totRevE?.ref].filter((x): x is WealthCellRef => Boolean(x));
        pushCheck(
          "WM_WATCH_LOW_PRETAX_MARGIN",
          `Low Wealth Pre-Tax Operating Margin < 20% (${pc.label})`,
          ">= 20.00%",
          effPtm,
          "PERCENT",
          "WARNING",
          `Pre-Tax Operating Margin (${(effPtm * 100).toFixed(2)}%) is below 20% — inspect platform scale and compliance/technology overhead.`,
          refs,
        );
      }

      // Watch 5: Cash Sorting Risk — Low Client Cash Sweep Share (< 2.5% of Ending Total AUM)
      if (sweepBalE && !sweepBalInvalid && endAumE && !endAumInvalid && endAumE.value > 0) {
        const sweepShare = sweepBalE.value / endAumE.value;
        if (sweepShare < 0.025) {
          pushCheck(
            "WM_WATCH_LOW_CASH_SWEEP",
            `Client Cash Sorting Risk — Sweep Cash < 2.5% of AUM (${pc.label})`,
            ">= 2.50%",
            sweepShare,
            "PERCENT",
            "WARNING",
            `Client Cash Sweep (${formatWealthMoney(sweepBalE.value, finalSheetCcy)}, ${(sweepShare * 100).toFixed(2)}% of AUM) is below 2.5% — cash sorting into money-market funds threatens high-margin bank sweep NII.`,
            [sweepBalE.ref, endAumE.ref],
          );
        }
      }

      const hasAnyVal =
        sched.begAum !== undefined ||
        sched.netNewAssets !== undefined ||
        sched.endAum !== undefined ||
        sched.feeBasedAum !== undefined ||
        sched.advisoryFees !== undefined ||
        sched.effectiveFeeBps !== undefined ||
        sched.clientCashSweep !== undefined ||
        sched.sweepNii !== undefined ||
        sched.sweepYieldPct !== undefined ||
        sched.marginLoans !== undefined ||
        sched.marginNii !== undefined ||
        sched.marginYieldPct !== undefined ||
        sched.darts !== undefined ||
        sched.tradingRev !== undefined ||
        sched.totalNii !== undefined ||
        sched.otherRev !== undefined ||
        sched.totalRevenue !== undefined ||
        sched.compExpense !== undefined ||
        sched.compRatioPct !== undefined ||
        sched.totalOpex !== undefined ||
        sched.preTaxIncome !== undefined ||
        sched.preTaxMarginPct !== undefined;
      if (hasAnyVal) {
        sheetSchedules.push(sched);
        schedule.push(sched);
      }
    }

    // 2. Contiguous Series-Grouped AUM Carryforward Proof (FY/Q/H isolated)
    const seriesBuckets = new Map<string, WealthPeriodSchedule[]>();
    for (const s of sheetSchedules) {
      const k = parsePeriodInfo(s.period).kind;
      if (k === "FY" || k === "Q" || k === "H") {
        const arr = seriesBuckets.get(k) ?? [];
        arr.push(s);
        seriesBuckets.set(k, arr);
      }
    }
    for (const bucket of seriesBuckets.values()) {
      for (let i = 1; i < bucket.length; i++) {
        const prev = bucket[i - 1]!;
        const curr = bucket[i]!;
        if (!areContiguousPeriods(prev.period, curr.period)) continue;
        if (
          prev.endAum !== undefined &&
          prev.endAum >= 0 &&
          curr.begAum !== undefined &&
          curr.begAum >= 0 &&
          prev.currency === curr.currency
        ) {
          const diff = curr.begAum - prev.endAum;
          const tol = Math.max(
            prev.moneyTol,
            curr.moneyTol,
            userMat === 0 ? 1e-4 : 0.001 * Math.max(Math.abs(prev.endAum), Math.abs(curr.begAum)),
          );
          checkSeq++;
          checks.push({
            id: `WM-${checkSeq}`,
            sheet: curr.sheet,
            period: `${prev.period} → ${curr.period}`,
            periodColIdx: curr.periodColIdx,
            currency: curr.currency,
            accountKey: "WM_AUM_CARRYFORWARD_PROOF",
            label: `AUM Period Carryforward Proof (${prev.period} → ${curr.period})`,
            expected: prev.endAum,
            actual: curr.begAum,
            variance: diff,
            unit: "CURRENCY",
            status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
            detail: `Prior Ending AUM (${formatWealthMoney(prev.endAum, curr.currency)}) vs Next Beginning AUM (${formatWealthMoney(curr.begAum, curr.currency)}).`,
            refs: [
              ...(prev.endAumRefAddr ? [{ sheet: prev.sheet, address: prev.endAumRefAddr, label: `Ending AUM (${prev.period})` }] : []),
              ...(curr.begAumRefAddr ? [{ sheet: curr.sheet, address: curr.begAumRefAddr, label: `Beginning AUM (${curr.period})` }] : []),
            ],
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: WealthAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let latestEndAum: number | undefined;
  let latestAumCurrency: string | undefined;
  let latestNnaGrowthPct: number | undefined;
  let latestEffectiveFeeBps: number | undefined;
  let latestFeeBasedMixPct: number | undefined;
  let latestSweepYieldPct: number | undefined;
  let latestDarts: number | undefined;
  let latestCompRatioPct: number | undefined;
  let latestPreTaxMarginPct: number | undefined;
  for (let i = schedule.length - 1; i >= 0; i--) {
    const s = schedule[i]!;
    if (latestEndAum === undefined && s.endAum !== undefined && s.endAum >= 0) {
      latestEndAum = s.endAum;
      latestAumCurrency = s.currency;
    }
    if (latestNnaGrowthPct === undefined && s.nnaGrowthPct !== undefined) latestNnaGrowthPct = s.nnaGrowthPct;
    if (latestEffectiveFeeBps === undefined && s.effectiveFeeBps !== undefined && s.effectiveFeeBps >= 0 && s.effectiveFeeBps <= 500) {
      latestEffectiveFeeBps = s.effectiveFeeBps;
    }
    if (latestFeeBasedMixPct === undefined && s.feeBasedMixPct !== undefined && s.feeBasedMixPct >= 0 && s.feeBasedMixPct <= 1) {
      latestFeeBasedMixPct = s.feeBasedMixPct;
    }
    if (latestSweepYieldPct === undefined && s.sweepYieldPct !== undefined) latestSweepYieldPct = s.sweepYieldPct;
    if (latestDarts === undefined && s.darts !== undefined && s.darts >= 0) latestDarts = s.darts;
    if (latestCompRatioPct === undefined && s.compRatioPct !== undefined && s.compRatioPct >= 0 && s.compRatioPct <= 1.5) {
      latestCompRatioPct = s.compRatioPct;
    }
    if (latestPreTaxMarginPct === undefined && s.preTaxMarginPct !== undefined && s.preTaxMarginPct <= 1) {
      latestPreTaxMarginPct = s.preTaxMarginPct;
    }
  }

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional Asset & Wealth Management, Private Banking & Brokerage Economics",
      periodCount: schedule.length,
      latestPeriod: schedule[schedule.length - 1]?.period,
      latestEndAum,
      latestAumCurrency,
      latestNnaGrowthPct,
      latestEffectiveFeeBps,
      latestFeeBasedMixPct,
      latestSweepYieldPct,
      latestDarts,
      latestCompRatioPct,
      latestPreTaxMarginPct,
    },
    schedule,
    checks,
    warnings,
  };
}

function mdEsc(s: string): string {
  return s
    .replace(/\x1b\[[0-9;]*[A-Za-z]/g, "")
    .replace(/[\r\n]+/g, " ")
    .replace(/[\x00-\x1f\x7f-\x9f]/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/`/g, "\\`")
    .trim();
}

export function buildWealthBrokerageAuditMemoMarkdown(
  report: WealthAuditReport,
  engagement?: EngagementMetadata,
): string {
  const fmtVal = (v: number | string, u: WealthCheckUnit, ccy: string): string => {
    if (typeof v === "string") return mdEsc(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "BPS") return `${v.toFixed(1)} bps`;
    if (u === "COUNT") return formatQty(v);
    if (u === "DAYS") return `${Math.round(v)} days`;
    return formatWealthMoney(v, ccy);
  };

  const lines: string[] = [
    `# Crossfoot Institutional Asset & Wealth Management, Private Banking & Brokerage Audit Memo`,
    ``,
    `- **Engine:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Client / Source:** ${mdEsc(engagement?.clientName ?? report.sourceName)}`,
    ...(engagement?.engagementPeriod ? [`- **Period:** ${mdEsc(engagement.engagementPeriod)}`] : []),
    `- **Standard:** ${report.metrics.standardLabel}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${mdEsc(report.currency)} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (report.metrics.latestEndAum !== undefined) {
    lines.push(`- **Latest Ending AUM:** ${formatWealthMoney(report.metrics.latestEndAum, report.metrics.latestAumCurrency ?? report.currency)}`);
  }
  if (report.metrics.latestNnaGrowthPct !== undefined) {
    lines.push(`- **Latest Organic NNA Growth:** ${(report.metrics.latestNnaGrowthPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestEffectiveFeeBps !== undefined) {
    lines.push(`- **Latest Effective Advisory Fee Rate:** ${report.metrics.latestEffectiveFeeBps.toFixed(1)} bps`);
  }
  if (report.metrics.latestFeeBasedMixPct !== undefined) {
    lines.push(`- **Latest Fee-Based AUM Mix:** ${(report.metrics.latestFeeBasedMixPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestSweepYieldPct !== undefined) {
    lines.push(`- **Latest Client Cash Sweep Yield:** ${(report.metrics.latestSweepYieldPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestDarts !== undefined) {
    lines.push(`- **Latest Brokerage DARTs:** ${formatQty(report.metrics.latestDarts)}`);
  }
  if (report.metrics.latestCompRatioPct !== undefined) {
    lines.push(`- **Latest Compensation Ratio:** ${(report.metrics.latestCompRatioPct * 100).toFixed(2)}%`);
  }
  if (report.metrics.latestPreTaxMarginPct !== undefined) {
    lines.push(`- **Latest Pre-Tax Operating Margin:** ${(report.metrics.latestPreTaxMarginPct * 100).toFixed(2)}%`);
  }
  lines.push(``);

  if (report.checks.length > 0) {
    lines.push(
      `## Audit Checks`,
      ``,
      `| ID | Period | Check | Expected | Actual | Cells | Status | Detail |`,
      `| --- | --- | --- | ---: | ---: | --- | :---: | --- |`,
    );
    for (const c of report.checks) {
      const cells = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—";
      lines.push(
        `| ${c.id} | ${mdEsc(c.period)} | ${mdEsc(c.label)} | ${fmtVal(c.expected, c.unit, c.currency)} | ${fmtVal(c.actual, c.unit, c.currency)} | ${mdEsc(cells)} | **${c.status}** | ${mdEsc(c.detail)} |`,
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
