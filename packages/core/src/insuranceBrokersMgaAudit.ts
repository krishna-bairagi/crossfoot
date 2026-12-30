/**
 * Crossfoot Institutional P&C Insurance Brokers, Reinsurance Brokers & MGAs Audit Engine
 * (Commercial Engine #81 — Crossfoot v10.3.0, 100% MIT/Apache-2.0, zero network).
 *
 * Covers global commercial insurance brokers, reinsurance intermediaries & managing general agents (MGAs):
 *   Marsh McLennan (MMC: Marsh, Guy Carpenter, Mercer, Oliver Wyman), Aon (AON),
 *   Arthur J. Gallagher (AJG), Willis Towers Watson (WTW), Brown & Brown (BRO),
 *   Ryan Specialty (RYAN), Goosehead Insurance (GSHD), Baldwin / BRP Group (BWIN),
 *   Howden, Lockton, Hub International, Acrisure, Amwins, Truist Insurance (TIH).
 */

import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export type BrokerCheckStatus = "PASS" | "WARNING" | "FAIL";

export type BrokerCheckUnit = "CURRENCY" | "PERCENT" | "PRODUCERS" | "MULTIPLE";

export interface BrokerCellRef {
  sheet: string;
  address: string;
  label: string;
}

export interface BrokerAuditCheck {
  id: string;
  sheet: string;
  period: string;
  accountKey: string;
  label: string;
  expected: number | string;
  actual: number | string;
  variance?: number;
  unit: BrokerCheckUnit;
  currency: string;
  status: BrokerCheckStatus;
  detail: string;
  refs: BrokerCellRef[];
}

export interface BrokerPeriodSchedule {
  sheet: string;
  period: string;
  currency: string;
  monthsInPeriod: number;
  moneyTol: number;
  // Premium Placement & Commission Economics
  placedPremium?: number;
  commissionRatePct?: number;
  coreCommissionsFees?: number;
  contingentCommissions?: number;
  contingentMixPct?: number;
  fiduciaryInvIncome?: number;
  consultingAdvisoryRev?: number;
  otherRev?: number;
  totalRevenue?: number;
  // Organic Growth & Retention
  totalRevGrowthPct?: number;
  organicGrowthPct?: number;
  maGrowthPct?: number;
  fxGrowthPct?: number;
  clientRetentionPct?: number;
  // Producer Headcount & Productivity
  begProducers?: number;
  producersHired?: number;
  producersDeparted?: number;
  endProducers?: number;
  revPerProducer?: number;
  // Cost Structure, EBIT & Adjusted EBITDAC
  compBenefits?: number;
  compRatioPct?: number;
  otherOpex?: number;
  otherOpexRatioPct?: number;
  daExpense?: number;
  earnoutChange?: number;
  sbcExpense?: number;
  ebit?: number;
  ebitMarginPct?: number;
  adjEbitdac?: number;
  adjEbitdacMarginPct?: number;
  adjNetIncome?: number;
  // Cash Flow, Fiduciary Trust Parity & Corporate Net Leverage
  ocf?: number;
  capex?: number;
  fcf?: number;
  fcfMarginPct?: number;
  fcfConversionPct?: number;
  fiduciaryAssets?: number;
  fiduciaryLiabilities?: number;
  fiduciaryYieldPct?: number;
  totalDebt?: number;
  corporateCash?: number;
  netDebt?: number;
  netLeverageX?: number;
}

export interface BrokerAuditMetrics {
  periodCount: number;
  latestPeriod?: string;
  latestCurrency?: string;
  latestPlacedPremium?: number;
  latestPlacedPremiumCurrency?: string;
  latestCommissionRatePct?: number;
  latestTotalRevenue?: number;
  latestTotalRevenueCurrency?: string;
  latestOrganicGrowthPct?: number;
  latestClientRetentionPct?: number;
  latestContingentMixPct?: number;
  latestEndProducers?: number;
  latestRevPerProducer?: number;
  latestRevPerProducerCurrency?: string;
  latestCompRatioPct?: number;
  latestEbitMarginPct?: number;
  latestAdjEbitdac?: number;
  latestAdjEbitdacCurrency?: string;
  latestAdjEbitdacMarginPct?: number;
  latestFcf?: number;
  latestFcfCurrency?: string;
  latestFcfConversionPct?: number;
  latestFiduciaryAssets?: number;
  latestFiduciaryAssetsCurrency?: string;
  latestFiduciaryYieldPct?: number;
  latestNetDebt?: number;
  latestNetDebtCurrency?: string;
  latestNetLeverageX?: number;
}

export interface BrokerAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  checks: BrokerAuditCheck[];
  schedule: BrokerPeriodSchedule[];
  metrics: BrokerAuditMetrics;
  warnings: string[];
}

export interface BrokerAuditOptions {
  materiality?: number;
  currency?: string;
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
  if (typeof v === "string" && /^#(?:DIV\/0!|N\/A|VALUE!|REF!|NAME\?|NUM!|NULL!|CALC!|SPILL!|ERROR!)$/i.test(v.trim())) {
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

function inferCurrencyFromNumFmt(fmt: string | undefined): string | undefined {
  if (!fmt) return undefined;
  const mIso = fmt.match(/\[\$(USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)(?:-[^\]]+)?\]/i);
  if (mIso) {
    const u = mIso[1]!.toUpperCase();
    return u === "RMB" ? "CNY" : u;
  }
  const mSym = fmt.match(/\[\$([^\]-]+)(?:-[^\]]+)?\]/);
  if (mSym) {
    const sym = mSym[1]!.trim();
    if (sym === "€") return "EUR";
    if (sym === "£") return "GBP";
    if (sym === "¥") return "JPY";
    if (sym === "₹") return "INR";
    if (sym === "₩") return "KRW";
    if (sym === "CHF") return "CHF";
    if (sym === "C$" || sym === "CA$") return "CAD";
    if (sym === "A$" || sym === "AU$") return "AUD";
    if (sym === "HK$") return "HKD";
    if (sym === "S$") return "SGD";
    if (sym === "R$") return "BRL";
    if (sym === "MX$") return "MXN";
    if (sym === "US$" || sym === "$") return "USD";
  }
  if (/€/.test(fmt)) return "EUR";
  if (/£/.test(fmt)) return "GBP";
  if (/¥/.test(fmt)) return "JPY";
  if (/₹/.test(fmt)) return "INR";
  if (/₩/.test(fmt)) return "KRW";
  if (/(?:^|[^A-Za-z])\$/.test(fmt.replace(/"[^"]*"/g, ""))) return "USD";
  return undefined;
}

const CCY_TOK =
  "(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)";

function inferCurrencyFromText(text: string): string | undefined {
  const s = text;
  if (/\bEUR\b|€|\beuros?\b/i.test(s)) return "EUR";
  if (/\bGBP\b|£|\bpounds?\b|\bsterling\b/i.test(s)) return "GBP";
  if (/\bCHF\b|\bswiss\s+francs?\b/i.test(s)) return "CHF";
  if (/\bCAD\b|(?<![A-Za-z])(?:C|CA)\$/i.test(s)) return "CAD";
  if (/\bAUD\b|(?<![A-Za-z])(?:A|AU)\$/i.test(s)) return "AUD";
  if (/\bSEK\b/i.test(s)) return "SEK";
  if (/\bDKK\b/i.test(s)) return "DKK";
  if (/\bNOK\b/i.test(s)) return "NOK";
  if (/\bJPY\b|¥|\byen\b/i.test(s)) return "JPY";
  if (/\bCNY\b|\bRMB\b|CN¥/i.test(s)) return "CNY";
  if (/\bHKD\b|(?<![A-Za-z])HK\$/i.test(s)) return "HKD";
  if (/\bSGD\b|(?<![A-Za-z])S\$/i.test(s)) return "SGD";
  if (/\bMXN\b|(?<![A-Za-z])MX\$/i.test(s)) return "MXN";
  if (/\bBRL\b|(?<![A-Za-z])R\$/i.test(s)) return "BRL";
  if (/\bINR\b|₹/i.test(s)) return "INR";
  if (/\bKRW\b|₩/i.test(s)) return "KRW";
  if (/\bUSD\b|(?<![A-Za-z])US\$|(?<![A-Za-z])\$|\bdollars?\b/i.test(s)) return "USD";
  return undefined;
}

function resolveCellCurrency(cellCcy: string | undefined, rowLabelCcy: string | undefined, sectionCcy: string): string {
  return cellCcy ?? rowLabelCcy ?? sectionCcy;
}

export function formatBrokerMoney(v: number, ccy = "USD"): string {
  const sign = v < 0 ? "-" : "";
  const a = Math.abs(v);
  const sym =
    ccy === "EUR"
      ? "€"
      : ccy === "GBP"
        ? "£"
        : ccy === "JPY" || ccy === "CNY"
          ? "¥"
          : ccy === "CHF"
            ? "CHF "
            : ccy === "CAD"
              ? "C$"
              : ccy === "USD"
                ? "$"
                : `${ccy} `;
  if (a >= 1e12) return `${sign}${sym}${(a / 1e12).toFixed(2)}T`;
  if (a >= 1e9) return `${sign}${sym}${(a / 1e9).toFixed(2)}B`;
  if (a >= 1e6) return `${sign}${sym}${(a / 1e6).toFixed(2)}M`;
  if (a >= 1e3) return `${sign}${sym}${(a / 1e3).toFixed(2)}K`;
  return `${sign}${sym}${a.toFixed(2)}`;
}

interface ParsedNumResult {
  value?: number;
  hadPercentSign?: boolean;
  hadBps?: boolean;
  hadMultipleX?: boolean;
  inlineScale?: number;
  currency?: string;
  isZeroDash?: boolean;
}

function parseNumericWithCurrency(cell: XlsxCellModel | undefined, isEuLocale = false): ParsedNumResult {
  if (!cell) return {};
  const v = cellEffectiveValue(cell);
  const fmtCcy = inferCurrencyFromNumFmt(cell.numFmt);
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, currency: fmtCcy };
  }
  if (typeof v === "string") {
    let s = v.trim();
    if (!s) return {};
    if (/^(?:—|–|-|n\/a|na|nm|n\/m|-0\.0%?)$/i.test(s)) {
      return { value: 0, isZeroDash: true, currency: fmtCcy };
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
    if (/\bbps$/i.test(s)) {
      hadBps = true;
      s = s.replace(/\bbps$/i, "").trim();
    }
    let hadMultipleX = false;
    if (/x$/i.test(s) && !/[a-z]x$/i.test(s)) {
      hadMultipleX = true;
      s = s.slice(0, -1).trim();
    }
    s = s.replace(/\s*(?:producers?|brokers?|agents?|headcount|\/\s*producer)$/i, "").trim();
    s = s
      .replace(/^(?:(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR|[$€£¥₹₩])\s*/i, "")
      .replace(/\s*(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR|[$€£¥₹₩])$/i, "")
      .trim();
    let inlineScale: number | undefined;
    if (!hadPercentSign && !hadBps && !hadMultipleX) {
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
    if (/^[-−]/.test(s)) {
      neg = !neg;
      s = s.slice(1).trim();
    }
    s = s.replace(/[\s'\u00A0]/g, "");
    if (/^\d{1,3}(?:\.\d{3}){2,}(?:,\d+)?$/.test(s) || /^\d{1,3}\.\d{3},\d+$/.test(s)) {
      s = s.replace(/\./g, "").replace(",", ".");
    } else if (hadPercentSign && /^\d+,\d{1,4}$/.test(s)) {
      s = s.replace(",", ".");
    } else if (/^[1-9]\d{0,2}(?:,\d{3}){2,}(?:\.\d+)?$/.test(s) || /^[1-9]\d{0,2}(?:,\d{3})+\.\d+$/.test(s)) {
      s = s.replace(/,/g, "");
    } else if (isEuLocale && /^\d+,\d+$/.test(s)) {
      s = s.replace(",", ".");
    } else if (isEuLocale && /^\d{1,3}\.\d{3}$/.test(s)) {
      s = s.replace(".", "");
    } else if (/^[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+)?$/.test(s)) {
      s = s.replace(/,/g, "");
    } else if (/^\d+,\d{1,2}$/.test(s) || /^0,\d+$/.test(s)) {
      s = s.replace(",", ".");
    } else {
      s = s.replace(/,/g, "");
    }
    if (/^[+-]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(s)) {
      const n = Number(s);
      if (Number.isFinite(n)) {
        return { value: neg ? -n : n, hadPercentSign, hadBps, hadMultipleX, inlineScale, currency: strCcy };
      }
    }
  }
  return {};
}

function inferMoneyScaleFromText(text: string): number | undefined {
  const t = text;
  const bareIso = "USD|EUR|GBP|CHF|JPY|CAD|SEK|DKK|NOK|AUD|HKD|SGD|CNY|RMB|KRW|INR|MXN|BRL";
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)?(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:trillions?|tn|T)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?trillions?\\b|\\(\\s*(?:in\\s+)?(?:trillions?|tn)\\s*\\)|\\b(?:${bareIso})\\s*(?:trillions?|tn|T)\\b`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:billions?|bn|B)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?billions?\\b|\\(\\s*(?:in\\s+)?(?:billions?|bn)\\s*\\)|\\b(?:${bareIso})\\s*(?:billions?|bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:millions?|mm|mn|M)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?millions?\\b|\\(\\s*(?:in\\s+)?(?:millions?|mm|mn)\\s*\\)|\\b(?:${bareIso})\\s*(?:millions?|mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:thousands?|'?000s?|K)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:thousands?|'?000s?)\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:${bareIso})\\s*(?:thousands?|K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferCountScaleFromText(label: string): number {
  const unit = "(?:\\s*(?:producers?|brokers?|agents?|headcount))?";
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:millions?(?:\\s+of)?${unit}|(?:M|MM|Mn)${unit})\\s*\\)|\\bin\\s+millions?\\b`, "i").test(label)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:thousands?(?:\\s+of)?${unit}|(?:K|'?000s?)${unit})\\s*\\)|\\bin\\s+thousands?\\b`, "i").test(label)) return 1e3;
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

type BrokerKey =
  | "PLACED_PREMIUM"
  | "COMMISSION_RATE_PCT"
  | "CORE_COMMISSIONS_FEES"
  | "CONTINGENT_COMMISSIONS"
  | "CONTINGENT_MIX_PCT"
  | "FIDUCIARY_INV_INCOME"
  | "CONSULTING_ADVISORY_REV"
  | "OTHER_REV"
  | "TOTAL_REVENUE"
  | "TOTAL_REV_GROWTH_PCT"
  | "ORGANIC_GROWTH_PCT"
  | "MA_GROWTH_PCT"
  | "FX_GROWTH_PCT"
  | "CLIENT_RETENTION_PCT"
  | "BEG_PRODUCERS"
  | "PRODUCERS_HIRED"
  | "PRODUCERS_DEPARTED"
  | "END_PRODUCERS"
  | "REV_PER_PRODUCER"
  | "COMP_BENEFITS"
  | "COMP_RATIO_PCT"
  | "OTHER_OPEX"
  | "OTHER_OPEX_RATIO_PCT"
  | "DA_EXPENSE"
  | "EARNOUT_CHANGE"
  | "SBC_EXPENSE"
  | "EBIT"
  | "EBIT_MARGIN_PCT"
  | "ADJ_EBITDAC"
  | "ADJ_EBITDAC_MARGIN_PCT"
  | "ADJ_NET_INCOME"
  | "OCF"
  | "CAPEX"
  | "FCF"
  | "FCF_MARGIN_PCT"
  | "FCF_CONVERSION_PCT"
  | "FIDUCIARY_ASSETS"
  | "FIDUCIARY_LIABILITIES"
  | "FIDUCIARY_YIELD_PCT"
  | "TOTAL_DEBT"
  | "CORPORATE_CASH"
  | "NET_DEBT"
  | "NET_LEVERAGE_X";

interface ClassifiedBrokerRow {
  key: BrokerKey;
  priority: number;
  additive?: boolean;
}

function classifyBrokerRow(rawLabel: string): ClassifiedBrokerRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 165) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|ch(?:g|ange)\s*\(\s*bps\s*\)|delta\s+vs|variance|intercompany|eliminations?)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b/i.test(l);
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
  const hasPerProducerMarker = /\/\s*producer\b|\bper\s+producer\b/i.test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR),?\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|(?:dollars?|euros?)\s+in\s+(?:trillions?|billions?|millions?|thousands?)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)(?:\s+of\s+(?:producers?|brokers?))?|trillions?|billions?|millions?|thousands?|tn|bn|'?000s?|actuals?|exact|unscaled|gaap|non[- ]gaap|%|x|producers?|brokers?|\$\/producer|M|MM|Mn|B|T|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();
  const isMemoOrSubItem = /\b(?:of\s+which|including|incl\.?|memo|footnote)\b/i.test(lClean);
  const isSegmentOrNonOp =
    /\b(?:segment|division|non[- ]operating|noncontrolling|minority|attributable\s+to\s+noncontrolling)\b/i.test(lClean);

  if (isMemoOrSubItem && /\b(?:memo|footnote)\b/i.test(lClean)) return null;

  // 1. Growth Bridge %, Rates, Ratios & Margins
  if (/\b(?:(?:effective\s+|average\s+|blended\s+)?commission\s+rate)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "COMMISSION_RATE_PCT", priority: prio };
  }
  if (
    (/\b(?:contingent(?:\s+commissions?)?\s+(?:revenue\s+)?(?:mix|share|%))\b/i.test(lClean) ||
      (hasPctMarker && /\bcontingent\s+commissions?\b/i.test(lClean))) &&
    !hasMoneyScaleMarker
  ) {
    return { key: "CONTINGENT_MIX_PCT", priority: prio };
  }
  if (/\b(?:fiduciary\s+(?:interest\s+|investment\s+|funds?\s+)?yield)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "FIDUCIARY_YIELD_PCT", priority: prio };
  }
  if (/\b(?:(?:total|reported)\s+(?:brokerage\s+)?(?:revenues?|commissions?\s+(?:and|&)\s+fees?)\s+growth|^revenues?\s+growth$)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "TOTAL_REV_GROWTH_PCT", priority: prio };
  }
  if (/\b(?:(?:underlying|acquisition[- ]adjusted|core)?\s*organic\s+(?:revenues?|commissions?\s+(?:and|&)\s+fees?)?\s*growth)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "ORGANIC_GROWTH_PCT", priority: prio };
  }
  // RT93-06: Support verbatim "Acquisitions / divestitures", "Acquisitions and divestitures", "Acquisitions, net of divestitures"
  if (
    (/\b(?:(?:m&a|acquisitions?(?:\s+(?:and|&|\/)\s+divestitures?)?|net\s+acquisitions?)\s+(?:growth|impact|contribution))\b/i.test(lClean) ||
      /^(?:acquisitions?\s*(?:\/|and|&|,?\s*net\s+of)\s*divestitures?|m&a\s+impact)$/i.test(lClean)) &&
    !hasMoneyScaleMarker
  ) {
    return { key: "MA_GROWTH_PCT", priority: prio };
  }
  // RT93-06: Support verbatim "Foreign currency translation"
  if (
    (/\b(?:(?:fx|foreign\s+(?:exchange|currency))\s+(?:growth|impact|translation(?:\s+impact)?))\b/i.test(lClean) ||
      /^foreign\s+(?:currency|exchange)\s+translation$/i.test(lClean)) &&
    !hasMoneyScaleMarker
  ) {
    return { key: "FX_GROWTH_PCT", priority: prio };
  }
  // RT93-06: Support verbatim "Renewal retention"
  if (/\b(?:(?:client|policy|premium|account|renewal)\s+retention(?:\s+rate)?)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "CLIENT_RETENTION_PCT", priority: prio };
  }
  if (
    (/\b(?:(?:compensation|comp)(?:\s+(?:and|&)\s+benefits?)?\s+(?:ratio|%\s+of\s+revenues?))\b/i.test(lClean) ||
      (hasPctMarker && /\b(?:compensation|comp)\s+(?:and|&)\s+benefits?\b/i.test(lClean))) &&
    !hasMoneyScaleMarker
  ) {
    return { key: "COMP_RATIO_PCT", priority: prio };
  }
  if (
    (/\b(?:other\s+operating\s+expenses?\s+(?:ratio|%\s+of\s+revenues?)|opex\s+ratio)\b/i.test(lClean) ||
      (hasPctMarker && /\bother\s+operating\s+expenses?\b/i.test(lClean))) &&
    !hasMoneyScaleMarker
  ) {
    return { key: "OTHER_OPEX_RATIO_PCT", priority: prio };
  }
  if (/\b(?:(?:adjusted\s+|adj\.?\s+)?(?:operating|ebit)\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    const isAdj = /\b(?:adjusted|adj\.?|non[- ]gaap)\b/i.test(l);
    return { key: "EBIT_MARGIN_PCT", priority: isNonGaap || isAdj ? 1 : prio };
  }
  if (/\b(?:(?:adjusted\s+|adj\.?\s+)?ebitdac?\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "ADJ_EBITDAC_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:(?:fcf|free\s+cash\s+flow)\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "FCF_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:(?:fcf|free\s+cash\s+flow)\s+conversion(?:\s+rate)?)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "FCF_CONVERSION_PCT", priority: prio };
  }
  if (/\b(?:(?:corporate\s+)?net\s+(?:debt\s*(?:\/|to)\s*(?:adj\.?\s*)?ebitdac?|leverage(?:\s+ratio)?))\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker) {
    return { key: "NET_LEVERAGE_X", priority: prio };
  }
  if ((hasPerProducerMarker || /\brevenues?\s+per\s+producer\b/i.test(lClean) || /\bproducer\s+productivity\b/i.test(lClean)) && !hasPctMarker && !hasLargeMoneyScaleMarker) {
    return { key: "REV_PER_PRODUCER", priority: prio };
  }

  // 2. Producer Headcount Rollforward (Counts — no money scale)
  if (!hasMoneyScaleMarker && !hasPctMarker && !/\b(?:revenues?|commissions?|expense|compensation|productivity)\b/i.test(lClean)) {
    if (/\b(?:beginning|opening|beg\.?)\s+(?:producers?|producing\s+brokers?|licensed\s+producers?)\b/i.test(lClean)) {
      return { key: "BEG_PRODUCERS", priority: prio };
    }
    if (/\b(?:(?:new\s+)?producers?\s+(?:hired|added|acquired)|producer\s+(?:hires?|additions?))\b/i.test(lClean)) {
      return { key: "PRODUCERS_HIRED", priority: prio, additive: !isTotal };
    }
    if (/\b(?:producers?\s+(?:departed|attrition|terminated|retired)|producer\s+(?:departures?|attrition))\b/i.test(lClean)) {
      return { key: "PRODUCERS_DEPARTED", priority: prio, additive: !isTotal };
    }
    if (/^(?:(?:ending|end\.?|total|period[- ]end)\s+)?(?:producers?|producing\s+brokers?|licensed\s+producers?)$/i.test(lClean)) {
      return { key: "END_PRODUCERS", priority: isTotal ? 3 : prio };
    }
  }

  // 3. Fiduciary Investment Income (BEFORE Fiduciary BS & isNonRevGuard — RT93-02!) & Fiduciary Trust Assets / Liabilities (RT93-05 + RT93-06!)
  if (!isMemoOrSubItem && !hasPctMarker && /\b(?:fiduciary\s+(?:investment|interest)\s+income|interest\s+income\s+on\s+fiduciary\s+funds?)\b/i.test(lClean)) {
    return { key: "FIDUCIARY_INV_INCOME", priority: prio };
  }
  if (!hasPctMarker && !/\b(?:income|interest|yield|margin|growth|cash\s+flow|flow|change\s+in|net\s+change|increase\s+in|decrease\s+in|delta)\b/i.test(lClean)) {
    if (/\b(?:fiduciary\s+(?:assets?|funds?|cash(?:\s+(?:and|&)\s+(?:short[- ]term\s+investments?|receivables?))?)|cash\s+(?:and\s+(?:cash\s+equivalents?|receivables?|short[- ]term\s+investments?)\s+)?held\s+(?:in\s+a?\s*fiduciary\s+capacity|for\s+clients?|on\s+behalf\s+of\s+clients?)|funds?\s+held\s+(?:for\s+clients?|on\s+behalf\s+of\s+clients?))\b/i.test(lClean)) {
      return { key: "FIDUCIARY_ASSETS", priority: prio };
    }
    if (/\b(?:fiduciary\s+(?:liabilities?|payables?)|premiums?\s+payable\s+to\s+(?:insurers?|carriers?|insurance\s+companies)|obligations?\s+for\s+fiduciary\s+funds?)\b/i.test(lClean)) {
      return { key: "FIDUCIARY_LIABILITIES", priority: prio };
    }
  }

  // 4. Placed Premium Volume (MGA / Broker Flow — NOT Revenue!)
  if (
    !hasPctMarker &&
    /\b(?:(?:gross\s+)?(?:written\s+)?premiums?\s+placed|placed\s+premiums?(?:\s+volume)?|brokered\s+premiums?(?:\s+volume)?|total\s+premiums?\s+placed)\b/i.test(lClean) &&
    !/\b(?:commissions?|fees?|rate|payable|revenues?)\b/i.test(lClean)
  ) {
    return { key: "PLACED_PREMIUM", priority: prio };
  }

  // 5. Brokerage Revenue Streams & Total Revenue
  const isNonRevGuard =
    /\b(?:expense|compensation|comp\b|benefits?|opex|margin|ratio|growth|ebit|ebitdac?|earnout|contingent\s+consideration|deferred|unearned|receivable|payable|fiduciary\s+(?:assets?|liabilities?|cash|funds?)|retention|producers?|capex|amortization|depreciation)\b/i.test(
      lClean,
    );
  if (!isNonRevGuard && !hasPctMarker) {
    if (
      !isSegmentOrNonOp &&
      !isMemoOrSubItem &&
      /\b(?:total\s+(?:consolidated\s+)?(?:brokerage\s+|net\s+|operating\s+)?(?:revenues?|commissions?,?\s+fees?\s+(?:and|&)\s+other)|consolidated\s+(?:net\s+)?revenues?|^(?:total\s+)?revenues?$)\b/i.test(lClean) &&
      !/\b(?:core|base|contingent|fiduciary|consulting|advisory|other\s+revenues?)\b/i.test(lClean)
    ) {
      return { key: "TOTAL_REVENUE", priority: isNonGaap ? 1 : isConsolidated ? 4 : isTotal ? 3 : prio };
    }
    if (!isMemoOrSubItem && /\b(?:contingent(?:\s+(?:and|&)\s+supplemental)?\s+commissions?|profit[- ]sharing\s+commissions?|supplemental\s+commissions?|override\s+commissions?)\b/i.test(lClean)) {
      return { key: "CONTINGENT_COMMISSIONS", priority: prio, additive: !isTotal };
    }
    if (!isMemoOrSubItem && /\b(?:fiduciary\s+(?:investment|interest)\s+income|interest\s+income\s+on\s+fiduciary\s+funds?)\b/i.test(lClean)) {
      return { key: "FIDUCIARY_INV_INCOME", priority: prio };
    }
    // RT93-06: Support bare "Fees" and "Binding authority fees" alongside "Commissions and fees"
    if (
      !isMemoOrSubItem &&
      (/\b(?:(?:core|base|retail|wholesale|reinsurance|binding\s+authority|brokerage)?\s*commissions?\s+(?:and|&)\s+fees?|binding\s+authority\s+fees?)\b/i.test(lClean) ||
        /^(?:core\s+|base\s+)?(?:commissions?|fees?)$/i.test(lClean))
    ) {
      return { key: "CORE_COMMISSIONS_FEES", priority: prio, additive: !isTotal };
    }
    if (!isMemoOrSubItem && /\b(?:(?:risk\s+)?consulting(?:\s+(?:and|&)\s+advisory)?|advisory(?:\s+(?:and|&)\s+consulting)?|benefits?\s+consulting|human\s+capital|mercer|oliver\s+wyman)\s+(?:revenues?|fees?)\b/i.test(lClean)) {
      return { key: "CONSULTING_ADVISORY_REV", priority: prio, additive: !isTotal };
    }
    if (!isMemoOrSubItem && /\b(?:other\s+(?:brokerage\s+|operating\s+)?(?:revenues?|income))\b/i.test(lClean)) {
      return { key: "OTHER_REV", priority: prio, additive: !isTotal };
    }
  }

  // 6. Comp & Benefits, Other OpEx, D&A, Earnout Change (Contingent Consideration), SBC, EBIT, Adj. EBITDAC, FCF, Debt & Corporate Cash
  if (!isMemoOrSubItem && /\b(?:compensation\s+(?:and|&)\s+benefits?|employee\s+compensation(?:\s+(?:and|&)\s+benefits?)?|salaries,?\s+wages\s+(?:and|&)\s+benefits?|producer\s+compensation)\b/i.test(lClean) && !hasPctMarker && !/\b(?:ratio|%|stock[- ]based|share[- ]based)\b/i.test(l)) {
    const isTotalComp = isTotal || /^(?:compensation\s+(?:and|&)\s+benefits?|employee\s+compensation\s+(?:and|&)\s+benefits?)$/i.test(lClean);
    return { key: "COMP_BENEFITS", priority: isTotalComp ? 3 : 2, additive: !isTotalComp };
  }
  // RT93-06: Support verbatim "Change in fair value of contingent consideration" & "Change in earnout liability/payables"
  if (!isMemoOrSubItem && /\b(?:change\s+in\s+(?:estimated\s+|fair\s+value\s+of\s+)?(?:acquisition\s+)?(?:earnout\s+(?:payables?|liabilit(?:y|ies))|contingent\s+consideration)|acquisition\s+earnout\s+(?:adjustment|change)|earnout\s+remeasurement)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "EARNOUT_CHANGE", priority: prio };
  }
  if (!isMemoOrSubItem && /\b(?:other\s+operating\s+(?:expenses?|costs?)|general\s+(?:and|&)\s+administrative(?:\s+expenses?)?|occupancy\s+(?:and|&)\s+(?:other\s+)?operating\s+expenses?|restructuring\s+(?:costs?|charges?))\b/i.test(lClean) && !hasPctMarker && !/\b(?:ratio|%|accrual|reserve|liabilit|payable)\b/i.test(l)) {
    return { key: "OTHER_OPEX", priority: prio, additive: !isTotal };
  }
  if (!isMemoOrSubItem && /\b(?:depreciation(?:\s+(?:and|&)\s+amortization)?|\bd&a\b|amortization\s+of\s+(?:acquired\s+)?(?:customer\s+relationships?|intangibles?|intangible\s+assets?))\b/i.test(lClean) && !hasPctMarker && !/\b(?:accumulated|ebitdac?)\b/i.test(l)) {
    const isCombinedDa = /\b(?:depreciation\s+(?:and|&)\s+amortization|\bd&a\b)\b/i.test(lClean);
    return { key: "DA_EXPENSE", priority: isCombinedDa || isTotal ? 3 : 2, additive: !isCombinedDa && !isTotal };
  }
  if (/\b(?:(?:stock|share)[- ]based\s+compensation|\bsbc\b)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "SBC_EXPENSE", priority: prio };
  }
  if (!isSegmentOrNonOp && /\b(?:(?:consolidated\s+|adjusted\s+|adj\.?\s+)?(?:operating\s+(?:income|profit)|income\s+from\s+operations)|\bebit\b)\b/i.test(lClean) && !hasPctMarker && !/\b(?:margin|cash\s+flow|activities|ebitdac?|non[- ]operating)\b/i.test(l)) {
    const isAdj = /\b(?:adjusted|adj\.?|non[- ]gaap)\b/i.test(l);
    return { key: "EBIT", priority: isNonGaap || isAdj ? 1 : isConsolidated ? 4 : prio };
  }
  if (!isSegmentOrNonOp && /\b(?:(?:adjusted|adj\.?|consolidated|total)?\s*ebitdac?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:margin|leverage|debt|multiple|ratio)\b/i.test(l)) {
    const isEbitdac = /\bebitdac\b/i.test(lClean);
    const isAdj = /\b(?:adjusted|adj\.?)\b/i.test(lClean);
    return { key: "ADJ_EBITDAC", priority: isNonGaap ? 1 : isEbitdac ? 4 : isAdj ? 3 : prio };
  }
  if (!isSegmentOrNonOp && /\b(?:(?:adjusted|adj\.?)\s+net\s+income|net\s+income)\b/i.test(lClean) && !hasPctMarker && !/\b(?:margin|per\s+share|eps|noncontrolling|minority)\b/i.test(l)) {
    const isAdj = /\b(?:adjusted|adj\.?)\b/i.test(lClean);
    return { key: "ADJ_NET_INCOME", priority: isAdj ? 3 : 2 };
  }
  if (
    /\b(?:operating\s+cash\s+flow|(?:net\s+)?cash\s+(?:provided\s+by|generated\s+(?:by|from)|from)\s+(?:operating\s+activities|operations)|\bocf\b)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:change\s+in|fiduciary|funds\s+held|working\s+capital|before\s+changes)\b/i.test(l)
  ) {
    return { key: "OCF", priority: prio };
  }
  if (!isMemoOrSubItem && /\b(?:capital\s+(?:expenditures?|spending)|purchases\s+of\s+property,?\s+(?:and\s+)?equipment|\bcapex\b)\b/i.test(lClean) && !hasPctMarker && !/\b(?:intensity|%)\b/i.test(l)) {
    const isTotalCapex = isTotal || /^(?:capital\s+(?:expenditures?|spending)|purchases\s+of\s+property,?\s+(?:and\s+)?equipment|capex)$/i.test(lClean);
    return { key: "CAPEX", priority: isNonGaap ? 1 : isTotalCapex ? 3 : 2, additive: !isTotalCapex };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(lClean) && !hasPctMarker && !/\b(?:margin|conversion|yield)\b/i.test(l)) {
    const isAdjFcf = /\b(?:adjusted|adj\.?|non[- ]gaap)\b/i.test(l);
    return { key: "FCF", priority: isNonGaap || isAdjFcf ? 1 : prio };
  }
  if (/\b(?:(?:corporate\s+)?net\s+debt)\b/i.test(lClean) && !hasPctMarker && !/\b(?:ebitdac?|leverage|ratio)\b/i.test(l)) {
    return { key: "NET_DEBT", priority: prio };
  }
  if (
    !isMemoOrSubItem &&
    /\b(?:(?:total|gross|corporate)\s+(?:debt|borrowings)|short[- ]term\s+(?:debt|borrowings)|current\s+(?:portion|maturities)\s+of\s+long[- ]term\s+debt|long[- ]term\s+(?:debt|borrowings))\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:ebitdac?|leverage|service|issuance\s+of|repayment|net\s+debt)\b/i.test(l) &&
    (!/\bnet\b/i.test(l) || /\bnet\s+of\s+(?:unamortized|debt\s+issuance|deferred|discount)/i.test(l))
  ) {
    const isTotalDebt = /\b(?:total|gross|corporate)\s+(?:debt|borrowings)\b/i.test(lClean);
    return { key: "TOTAL_DEBT", priority: isNonGaap ? 1 : isTotalDebt ? 3 : 2, additive: !isTotalDebt };
  }
  // Strictly isolate Corporate / Unrestricted Cash from Fiduciary Cash Held for Clients!
  if (
    /\b(?:(?:unrestricted\s+|corporate\s+)?cash\s+and\s+cash\s+equivalents?|(?:unrestricted|corporate)\s+cash|\bcash\b)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:fiduciary|held\s+for\s+clients?|on\s+behalf\s+of\s+clients?|restricted|flow|operating|free|provided|used|paid|beginning|ending|opening|closing|change\s+in|taxes?|interest|bonus|dividends?|financing|acquisition|settlement)\b/i.test(l)
  ) {
    return { key: "CORPORATE_CASH", priority: prio };
  }

  return null;
}

const PCT_KEYS = new Set<BrokerKey>([
  "COMMISSION_RATE_PCT",
  "CONTINGENT_MIX_PCT",
  "FIDUCIARY_YIELD_PCT",
  "TOTAL_REV_GROWTH_PCT",
  "ORGANIC_GROWTH_PCT",
  "MA_GROWTH_PCT",
  "FX_GROWTH_PCT",
  "CLIENT_RETENTION_PCT",
  "COMP_RATIO_PCT",
  "OTHER_OPEX_RATIO_PCT",
  "EBIT_MARGIN_PCT",
  "ADJ_EBITDAC_MARGIN_PCT",
  "FCF_MARGIN_PCT",
  "FCF_CONVERSION_PCT",
]);
const MONEY_KEYS = new Set<BrokerKey>([
  "PLACED_PREMIUM",
  "CORE_COMMISSIONS_FEES",
  "CONTINGENT_COMMISSIONS",
  "FIDUCIARY_INV_INCOME",
  "CONSULTING_ADVISORY_REV",
  "OTHER_REV",
  "TOTAL_REVENUE",
  "COMP_BENEFITS",
  "OTHER_OPEX",
  "DA_EXPENSE",
  "EARNOUT_CHANGE",
  "SBC_EXPENSE",
  "EBIT",
  "ADJ_EBITDAC",
  "ADJ_NET_INCOME",
  "OCF",
  "CAPEX",
  "FCF",
  "FIDUCIARY_ASSETS",
  "FIDUCIARY_LIABILITIES",
  "TOTAL_DEBT",
  "CORPORATE_CASH",
  "NET_DEBT",
]);
const UNIT_MONEY_KEYS = new Set<BrokerKey>(["REV_PER_PRODUCER"]);
const COUNT_KEYS = new Set<BrokerKey>([
  "BEG_PRODUCERS",
  "PRODUCERS_HIRED",
  "PRODUCERS_DEPARTED",
  "END_PRODUCERS",
]);
const SIGNATURE_BROKER_KEYS = new Set<BrokerKey>([
  "PLACED_PREMIUM",
  "COMMISSION_RATE_PCT",
  "CORE_COMMISSIONS_FEES",
  "CONTINGENT_COMMISSIONS",
  "FIDUCIARY_INV_INCOME",
  "FIDUCIARY_ASSETS",
  "FIDUCIARY_LIABILITIES",
  "FIDUCIARY_YIELD_PCT",
  "EARNOUT_CHANGE",
  "BEG_PRODUCERS",
  "END_PRODUCERS",
  "REV_PER_PRODUCER",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedBrokerRow;
  sectionMoneyScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonBrokerSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitBanner =
    /\b(?:marsh\s*(?:&|and)?\s*mclennan|mmc\b|guy\s+carpenter|aon\s+plc|\baon\b|arthur\s+j\.?\s*gallagher|\bajg\b|willis\s+towers\s+watson|\bwtw\b|brown\s*(?:&|and)\s*brown|\bbro\b|ryan\s+specialty|\bryan\b|goosehead|\bgshd\b|baldwin\s+insurance|brp\s+group|howden\b|lockton\b|hub\s+international|acrisure|amwins|insurance\s+brok(?:er|erage)|reinsurance\s+brok(?:er|erage)|managing\s+general\s+agent|\bmga\b)\b/i.test(
      combined,
    );
  const sigKeys = new Set(rows.map((r) => r.classified.key).filter((k) => SIGNATURE_BROKER_KEYS.has(k)));
  // RT93-07: Do NOT let bare FIDUCIARY_ASSETS alone trigger (requires >=2 broker signature keys or broker-exclusive PLACED_PREMIUM / CONTINGENT_COMMISSIONS / FIDUCIARY_INV_INCOME / EARNOUT_CHANGE / EBITDAC)
  const hasStrongSignature =
    sigKeys.size >= 2 ||
    sigKeys.has("PLACED_PREMIUM") ||
    sigKeys.has("CONTINGENT_COMMISSIONS") ||
    sigKeys.has("FIDUCIARY_INV_INCOME") ||
    sigKeys.has("EARNOUT_CHANGE") ||
    /\bebitdac\b/i.test(allDataText);
  // RT93-07: Hard non-broker entities (always rejected) vs ambiguous terms (gated on !hasExplicitBanner so MMC OCIO AUM & Aon Loss Ratio Analytics pass!)
  const isStrictOtherSector =
    /\b(?:combined\s+ratio|underwriting\s+income|claims\s+incurred|policyholder\s+benefits?|contractual\s+service\s+margin|\bcsm\b|asc\s*944|ifrs\s*17|unearned\s+premiums?|incurred\s+but\s+not\s+reported|\bibnr\b|chubb\b|travelers\b|progressive\b|allstate\b|metlife\b|prudential\b|aig\b|kinsale\b|markel\b|arch\s+capital|w\.?\s*r\.?\s*berkley|berkshire\s+hathaway\s+re|swiss\s+re|munich\s+re|hannover\s+re|cbre\b|jones\s+lang\s+lasalle|\bjll\b|cushman\s*(?:&|and)\s*wakefield|real\s+estate\s+brok|morgan\s+stanley|goldman\s+sachs|charles\s+schwab|interactive\s+brokers|robert\s+half|aggregates?\s+shipments?|crushed\s+stone|costs?\s+in\s+excess\s+of\s+billings?|intuitive\s+surgical|installed\s+base|procedures?\s+performed|rate\s+per\s+contract|\brpc\b|clearing\s+(?:and|&)\s+transaction|average\s+daily\s+volume|guaranty\s+fund|cet1\b|basel\s*iii|net\s+interest\s+margin|\bnim\b|revpar\b|\bffo\b|\baffo\b|homes?\s+delivered|containerboard|prasm\b|casm\b|carloads?\b|1940\s+act|pik\s+interest|\bcafd\b|\bbess\b|bioreactor|gross[- ]to[- ]net|\bgtn\b|rnpv\b|pue\b|critical\s+it\s+load|crack\s+spread|proved\s+reserves|magic\s+number|cac\s+payback|annual\s+subscription\s+value|\basv\b|rated\s+debt\s+issuance|medical\s+loss\s+ratio|\bmlr\b)\b/i.test(
      allDataText,
    );
  const isAdjacentOtherSector =
    !hasExplicitBanner &&
    /\b(?:loss\s+ratio|assets\s+under\s+management|\baum\b|tvpi\b|moic\b|\barr\b|\bmrr\b|\bnrr\b|\bgrr\b|saas\b|billable\s+hours|consultant\s+utilization|investment\s+banking|advisory\s+backlog|broker[- ]dealer|net\s+capital\s+rule|staffing\b|recruiting\b)\b/i.test(
      allDataText,
    );
  if (isStrictOtherSector || isAdjacentOtherSector) return true;
  if (!hasExplicitBanner && !hasStrongSignature) return true;
  return false;
}

export function runInsuranceBrokersMgaAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: BrokerAuditOptions,
): BrokerAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: BrokerAuditCheck[] = [];
  const schedule: BrokerPeriodSchedule[] = [];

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
      checks,
      schedule,
      metrics: { periodCount: 0 },
      warnings: ["Upload an Excel workbook (.xlsx) with a P&C Insurance Broker, Reinsurance Broker or MGA schedule."],
    };
  }

  let checkCounter = 0;

  for (const sheet of input.xlsxModel.sheets) {
    if (sheet.hidden || sheet.name.startsWith("_Crossfoot")) continue;
    const maxRow = Math.min(sheet.rowCount, 400);
    const maxCol = Math.min(sheet.colCount, 40);

    // RT93-01: Detect headerRow FIRST, then build bannerText STRICTLY from rows < headerRow so data rows never hijack sheet currency or scale!
    let headerRow = -1;
    let bestPeriodCols: Array<{ col: number; label: string }> = [];
    for (let r = 1; r <= Math.min(maxRow, 30); r++) {
      const found: Array<{ col: number; label: string }> = [];
      for (let c = 2; c <= maxCol; c++) {
        const s = getRowString(sheet, r, c);
        if (s && isPeriodHeader(s)) found.push({ col: c, label: s });
      }
      if (found.length > bestPeriodCols.length) {
        bestPeriodCols = found;
        headerRow = r;
      }
    }
    if (headerRow < 0 || bestPeriodCols.length === 0) continue;

    let bannerText = "";
    const bannerEndRow = Math.max(1, Math.min(headerRow - 1, 10));
    for (let r = 1; r <= bannerEndRow; r++) {
      for (let c = 1; c <= Math.min(maxCol, 10); c++) {
        const s = getRowString(sheet, r, c);
        if (s) bannerText += " " + s;
      }
    }
    const bannerMoneyScale = inferMoneyScaleFromText(bannerText) ?? 1;
    const bannerCcy = userCcy ?? inferCurrencyFromText(bannerText);

    let labelCol = 1;
    let bestLabelHits = -1;
    const firstPeriodCol = Math.min(...bestPeriodCols.map((p) => p.col));
    for (let c = 1; c < firstPeriodCol && c <= 5; c++) {
      let hits = 0;
      for (let r = headerRow + 1; r <= maxRow; r++) {
        const s = getRowString(sheet, r, c);
        if (s && classifyBrokerRow(s)) hits++;
      }
      if (hits > bestLabelHits) {
        bestLabelHits = hits;
        labelCol = c;
      }
    }

    const periodCols = bestPeriodCols;
    let curSectionScale = bannerMoneyScale;
    let curSectionCcy = bannerCcy ?? "USD";
    const rowLabelCcyVotes = new Map<string, number>();
    const extractedRows: ExtractedRow[] = [];
    let numericDataLabels = "";

    for (let r = headerRow + 1; r <= maxRow; r++) {
      const rawLbl = getRowString(sheet, r, labelCol);
      if (!rawLbl) continue;

      let hasAnyNumeric = false;
      for (const pc of periodCols) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
        if (!cell) continue;
        if (cellErrorCode(cell)) {
          hasAnyNumeric = true;
          break;
        }
        const p = parseNumericWithCurrency(cell, false);
        if (p.value !== undefined && !p.isZeroDash) {
          hasAnyNumeric = true;
          break;
        }
      }

      if (!hasAnyNumeric) {
        const secScale = inferMoneyScaleFromText(rawLbl);
        if (secScale !== undefined) curSectionScale = secScale;
        const secCcy = userCcy ?? inferCurrencyFromText(rawLbl);
        if (secCcy) curSectionCcy = secCcy;
        continue;
      }

      numericDataLabels += " " + rawLbl;
      const classified = classifyBrokerRow(rawLbl);
      if (!classified) continue;

      const lblCcy = inferCurrencyFromText(rawLbl);
      if (lblCcy) rowLabelCcyVotes.set(lblCcy, (rowLabelCcyVotes.get(lblCcy) ?? 0) + 1);

      extractedRows.push({
        row: r,
        label: rawLbl,
        classified,
        sectionMoneyScale: curSectionScale,
        sectionCcy: curSectionCcy,
      });
    }

    if (extractedRows.length < 2) continue;
    if (isNonBrokerSheet(sheet.name, bannerText, extractedRows, numericDataLabels)) continue;

    let finalSheetCcy = bannerCcy ?? "USD";
    if (!bannerCcy && rowLabelCcyVotes.size > 0) {
      let bestC = "USD";
      let bestN = -1;
      for (const [c, n] of rowLabelCcyVotes) {
        if (n > bestN) {
          bestN = n;
          bestC = c;
        }
      }
      finalSheetCcy = bestC;
      for (const er of extractedRows) {
        if (er.sectionCcy === "USD") er.sectionCcy = finalSheetCcy;
      }
    }

    // RT93-09: Track EU decimal-comma separately for money vs pct rows so a single "5,25%" pct cell never flips US "$1,234" money strings!
    let hasEuMoneyComma = false;
    let hasEuPctComma = false;
    for (const er of extractedRows) {
      const isPctRow = PCT_KEYS.has(er.classified.key);
      for (const pc of periodCols) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
        const ev = cellEffectiveValue(cell);
        if (typeof ev !== "string") continue;
        const trimmed = ev.trim();
        if (isPctRow) {
          if (/\d,\d{1,4}\s*%?$/.test(trimmed)) hasEuPctComma = true;
        } else if (/\d\.\d{3},\d|\d,\d{1,2}$/.test(trimmed)) {
          hasEuMoneyComma = true;
        }
      }
    }
    const isEuMoneyLocale = finalSheetCcy === "EUR" || finalSheetCcy === "CHF" || hasEuMoneyComma;
    const isEuPctLocale = finalSheetCcy === "EUR" || finalSheetCcy === "CHF" || hasEuPctComma || hasEuMoneyComma;
    const sheetHeaderText = `${sheet.name} ${bannerText}`;
    const isConsultingHybridPeer = /\b(?:marsh\s*(?:&|and)?\s*mclennan|mmc\b|mercer|oliver\s+wyman|willis\s+towers\s+watson|\bwtw\b)\b/i.test(sheetHeaderText);

    // RT93-04: Strict majority (`wVotes > dVotes`) AND require `av >= 2` when any decimal vote exists so a single typo like `1.55` never flips a decimal row to whole-percent!
    const keyUsesWholePct = new Map<BrokerKey, boolean>();
    for (const pk of PCT_KEYS) {
      let wVotes = 0;
      let dVotes = 0;
      for (const pc of periodCols) {
        for (const er of extractedRows) {
          if (er.classified.key !== pk) continue;
          const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
          if (!cell || cellHasRealPercentFmt(cell)) continue;
          const parsed = parseNumericWithCurrency(cell, isEuPctLocale);
          if (parsed.value === undefined || parsed.isZeroDash || parsed.hadPercentSign || parsed.hadBps || parsed.hadMultipleX) continue;
          const av = Math.abs(parsed.value);
          if (av >= 2 && av <= 250) wVotes += 1;
          else if (av > 0 && av <= 1.5) dVotes += 1;
        }
      }
      keyUsesWholePct.set(pk, wVotes > 0 && wVotes > dVotes);
    }

    const sortedPeriodCols = [...periodCols].sort(
      (a, b) => periodChronoKey(a.label, a.col) - periodChronoKey(b.label, b.col),
    );
    const prevSeriesEndProducers = new Map<string, { value: number; period: string; pInfo: PeriodKindInfo; ref: BrokerCellRef }>();
    const prevSeriesFidAssets = new Map<string, { value: number; ccy: string; pInfo: PeriodKindInfo; ref: BrokerCellRef }>();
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
        ref: BrokerCellRef;
        extraRefs?: BrokerCellRef[];
        priority: number;
        scale: number;
        ccy: string;
        additive?: boolean;
      }

      const vals = new Map<BrokerKey, ValEntry>();
      const errKeys = new Map<BrokerKey, { code: string; ref: BrokerCellRef; priority: number }>();
      const additiveCcyMismatches: Array<{ key: BrokerKey; refs: BrokerCellRef[]; ccys: Set<string> }> = [];
      const additiveSignConflicts = new Map<BrokerKey, BrokerCellRef[]>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: BrokerCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const ec = cellErrorCode(cell);
        if (ec) {
          const prevErr = errKeys.get(er.classified.key);
          if (!prevErr || er.classified.priority > prevErr.priority) {
            errKeys.set(er.classified.key, { code: ec, ref, priority: er.classified.priority });
          }
          continue;
        }
        const key = er.classified.key;
        const useEuForKey = PCT_KEYS.has(key) ? isEuPctLocale : isEuMoneyLocale;
        const parsed = parseNumericWithCurrency(cell, useEuForKey);
        if (parsed.value === undefined) continue;

        let v = parsed.value;
        let usedScale = 1;

        if (PCT_KEYS.has(key)) {
          if (parsed.hadBps || /\bbps\b/i.test(er.label)) v = v / 10000;
          else if (parsed.hadPercentSign) v = v / 100;
          else if (!parsed.hadMultipleX && !cellHasRealPercentFmt(cell) && keyUsesWholePct.get(key)) v = v / 100;
        } else if (UNIT_MONEY_KEYS.has(key)) {
          if (parsed.inlineScale !== undefined) {
            usedScale = parsed.inlineScale;
            v = v * usedScale;
          } else {
            const rowScale = inferMoneyScaleFromText(er.label);
            if (rowScale !== undefined && rowScale <= 1e6) {
              usedScale = rowScale;
              v = v * usedScale;
            }
          }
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
          // RT93-15: Preserve sign-conflict check if a priority-3 COMP_BENEFITS row overwrites an opposite-sign additive COMP_BENEFITS row!
          if (existing && key === "COMP_BENEFITS" && existing.ccy === resolvedCcy && ((existing.value > 0 && v < 0) || (existing.value < 0 && v > 0))) {
            const prevRefs = additiveSignConflicts.get(key) ?? [existing.ref, ...(existing.extraRefs ?? [])];
            prevRefs.push(ref);
            additiveSignConflicts.set(key, prevRefs);
          }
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
            if (
              (key === "CAPEX" || key === "COMP_BENEFITS" || key === "DA_EXPENSE" || key === "TOTAL_DEBT") &&
              ((existing.value > 0 && v < 0) || (existing.value < 0 && v > 0))
            ) {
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
          .filter(([k]) => MONEY_KEYS.has(k) || UNIT_MONEY_KEYS.has(k))
          .map(([, ve]) => ve.ccy)
          .filter(Boolean),
      );
      // RT93-15: Tag mixed-currency periods as "MIXED" in schedule rather than silently stamping a single currency!
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : periodCcys.size > 1 ? "MIXED" : finalSheetCcy;

      const periodFailedKeys = new Set<string>();
      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: BrokerCheckUnit,
        status: BrokerCheckStatus,
        detail: string,
        refs: BrokerCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        if (status === "FAIL") periodFailedKeys.add(accountKey);
        checkCounter++;
        checks.push({
          id: `BRK-${checkCounter}`,
          sheet: sheet.name,
          period: pc.label,
          accountKey,
          label,
          expected,
          actual,
          variance,
          unit,
          currency: overrideCcy ?? periodCcy,
          status,
          detail,
          refs,
        });
      };

      const entryRefs = (e: ValEntry | undefined): BrokerCellRef[] => (e ? [e.ref, ...(e.extraRefs ?? [])] : []);
      const additiveMismatchKeys = new Set(additiveCcyMismatches.map((m) => m.key));
      for (const mm of additiveCcyMismatches) {
        pushCheck(
          "BRK_CURRENCY_MISMATCH",
          `Mixed Currency Across Additive ${mm.key.replace(/_/g, " ")} Rows (${pc.label})`,
          "Single currency",
          [...mm.ccys].join(" vs "),
          "CURRENCY",
          "FAIL",
          `Additive rows for ${mm.key} mix currencies (${[...mm.ccys].join(", ")}) — cannot sum without FX conversion.`,
          mm.refs,
        );
      }
      for (const [k, err] of errKeys) {
        const existing = vals.get(k);
        if (!existing || err.priority >= existing.priority) {
          pushCheck(
            `BRK_FORMULA_ERR_${k}`,
            `Formula Error in ${err.ref.label} (${pc.label})`,
            "Valid numeric value",
            err.code,
            PCT_KEYS.has(k) ? "PERCENT" : COUNT_KEYS.has(k) ? "PRODUCERS" : "CURRENCY",
            "FAIL",
            `Cell ${err.ref.sheet}!${err.ref.address} (${err.ref.label}) evaluates to Excel error ${err.code}.`,
            [err.ref],
          );
          vals.delete(k);
        }
      }

      const moneyEntries = [...vals.entries()].filter(([k]) => MONEY_KEYS.has(k)).map(([, e]) => e);
      const maxScale = moneyEntries.reduce((m, e) => Math.max(m, e.scale), bannerMoneyScale);
      const maxMag = moneyEntries.reduce((m, e) => Math.max(m, Math.abs(e.value)), 0);
      const baseMoneyTol =
        userMat !== undefined
          ? Math.max(userMat, 1e-9 * Math.max(1, maxMag))
          : Math.max(maxScale * 1.5, 0.002 * maxMag, 100);
      const localMoneyTol = (...entries: Array<ValEntry | undefined>): number => {
        const valid = entries.filter((e): e is ValEntry => Boolean(e));
        const lScale = valid.reduce((m, e) => Math.max(m, e.scale), 1);
        const lMag = valid.reduce((m, e) => Math.max(m, Math.abs(e.value)), 0);
        return userMat !== undefined
          ? Math.max(userMat, 1e-9 * Math.max(1, lMag))
          : Math.max(lScale * 1.5, 0.003 * lMag, 100);
      };
      const marginPctTol = 0.0035;
      const tightMarginPctTol = 0.002;
      const hasCurrencyMismatch = (label: string, unit: BrokerCheckUnit, entries: Array<ValEntry | undefined>): boolean => {
        const valid = entries.filter((e): e is ValEntry => Boolean(e));
        const ccys = new Set(valid.map((e) => e.ccy));
        if (ccys.size > 1) {
          pushCheck(
            "BRK_CURRENCY_MISMATCH",
            `Currency Mismatch in ${label} (${pc.label})`,
            "Single currency",
            [...ccys].join(" vs "),
            unit,
            "FAIL",
            `${label} mixes incompatible currencies (${[...ccys].join(", ")}) — cannot reconcile without FX conversion.`,
            valid.flatMap((e) => entryRefs(e)),
          );
          return true;
        }
        return false;
      };

      const expenseOutflow = (e: ValEntry): number => Math.abs(e.value);

      const premE = vals.get("PLACED_PREMIUM");
      const commRateE = vals.get("COMMISSION_RATE_PCT");
      const coreCommE = vals.get("CORE_COMMISSIONS_FEES");
      const contCommE = vals.get("CONTINGENT_COMMISSIONS");
      const contMixE = vals.get("CONTINGENT_MIX_PCT");
      const fidIncE = vals.get("FIDUCIARY_INV_INCOME");
      const consRevE = vals.get("CONSULTING_ADVISORY_REV");
      const othRevE = vals.get("OTHER_REV");
      const totRevE = vals.get("TOTAL_REVENUE");
      const totGrowthE = vals.get("TOTAL_REV_GROWTH_PCT");
      const orgGrowthE = vals.get("ORGANIC_GROWTH_PCT");
      const maGrowthE = vals.get("MA_GROWTH_PCT");
      const fxGrowthE = vals.get("FX_GROWTH_PCT");
      const retE = vals.get("CLIENT_RETENTION_PCT");
      const begProdE = vals.get("BEG_PRODUCERS");
      const hiredProdE = vals.get("PRODUCERS_HIRED");
      const depProdE = vals.get("PRODUCERS_DEPARTED");
      const endProdE = vals.get("END_PRODUCERS");
      const revPerProdE = vals.get("REV_PER_PRODUCER");
      const compE = vals.get("COMP_BENEFITS");
      const compRatioE = vals.get("COMP_RATIO_PCT");
      const otherOpexE = vals.get("OTHER_OPEX");
      const opexRatioE = vals.get("OTHER_OPEX_RATIO_PCT");
      const daE = vals.get("DA_EXPENSE");
      const earnoutE = vals.get("EARNOUT_CHANGE");
      const sbcE = vals.get("SBC_EXPENSE");
      const ebitE = vals.get("EBIT");
      const ebitMgnE = vals.get("EBIT_MARGIN_PCT");
      const ebitdacE = vals.get("ADJ_EBITDAC");
      const ebitdacMgnE = vals.get("ADJ_EBITDAC_MARGIN_PCT");
      const adjNiE = vals.get("ADJ_NET_INCOME");
      const ocfE = vals.get("OCF");
      const capexE = vals.get("CAPEX");
      const fcfE = vals.get("FCF");
      const fcfMgnE = vals.get("FCF_MARGIN_PCT");
      const fcfConvE = vals.get("FCF_CONVERSION_PCT");
      const fidAssetsE = vals.get("FIDUCIARY_ASSETS");
      const fidLiabE = vals.get("FIDUCIARY_LIABILITIES");
      const fidYieldE = vals.get("FIDUCIARY_YIELD_PCT");
      const debtE = vals.get("TOTAL_DEBT");
      const cashE = vals.get("CORPORATE_CASH");
      const netDebtE = vals.get("NET_DEBT");
      const netLevE = vals.get("NET_LEVERAGE_X");

      // Sign-conflict guards
      const compSignRefs = additiveSignConflicts.get("COMP_BENEFITS");
      const daSignRefs = additiveSignConflicts.get("DA_EXPENSE");
      const capexSignRefs = additiveSignConflicts.get("CAPEX");
      const debtSignRefs = additiveSignConflicts.get("TOTAL_DEBT");
      if (compSignRefs) pushCheck("BRK_COMP_SIGN_ERR", `Mixed Sign Convention Across Compensation Rows (${pc.label})`, "Consistent Comp signs", compE!.value, "CURRENCY", "FAIL", "Additive compensation rows mix positive and negative signs.", compSignRefs, undefined, compE!.ccy);
      if (daSignRefs) pushCheck("BRK_DA_SIGN_ERR", `Mixed Sign Convention Across D&A Rows (${pc.label})`, "Consistent D&A signs", daE!.value, "CURRENCY", "FAIL", "Additive D&A rows mix positive and negative signs.", daSignRefs, undefined, daE!.ccy);
      if (capexSignRefs) pushCheck("BRK_CAPEX_SIGN_ERR", `Mixed Sign Convention Across CapEx Rows (${pc.label})`, "Consistent CapEx signs", capexE!.value, "CURRENCY", "FAIL", "Additive CapEx rows mix positive and negative signs.", capexSignRefs, undefined, capexE!.ccy);
      if (debtSignRefs) pushCheck("BRK_DEBT_SIGN_ERR", `Mixed Sign Convention Across Debt Rows (${pc.label})`, "Consistent Debt signs", debtE!.value, "CURRENCY", "FAIL", "Additive Debt rows mix positive and negative signs.", debtSignRefs, undefined, debtE!.ccy);

      const hasCompMismatch = additiveMismatchKeys.has("COMP_BENEFITS") || Boolean(compSignRefs);
      const hasDaMismatch = additiveMismatchKeys.has("DA_EXPENSE") || Boolean(daSignRefs);
      const hasCapexMismatch = additiveMismatchKeys.has("CAPEX") || Boolean(capexSignRefs);
      const hasDebtMismatch = additiveMismatchKeys.has("TOTAL_DEBT") || Boolean(debtSignRefs);

      // Domain Guards
      let premInv = false;
      if (premE && premE.value <= 0) {
        premInv = true;
        pushCheck("BRK_PREMIUM_DOMAIN_ERR", `Non-Positive Placed Premium (${pc.label})`, "> 0", premE.value, "CURRENCY", "FAIL", `Placed Premium (${formatBrokerMoney(premE.value, premE.ccy)}) must be strictly positive.`, [premE.ref], undefined, premE.ccy);
      }
      let commRateInv = false;
      if (commRateE && (commRateE.value <= 0 || commRateE.value > 0.5)) {
        commRateInv = true;
        pushCheck("BRK_COMM_RATE_DOMAIN_ERR", `Commission Rate Out of Domain (${pc.label})`, "(0%, 50%]", commRateE.value, "PERCENT", "FAIL", `Commission Rate (${(commRateE.value * 100).toFixed(2)}%) is outside (0%, 50%].`, [commRateE.ref]);
      }
      let totRevInv = false;
      if (totRevE && totRevE.value <= 0) {
        totRevInv = true;
        pushCheck("BRK_REV_DOMAIN_ERR", `Non-Positive Total Brokerage Revenue (${pc.label})`, "> 0", totRevE.value, "CURRENCY", "FAIL", `Total Revenue (${formatBrokerMoney(totRevE.value, totRevE.ccy)}) must be positive.`, [totRevE.ref], undefined, totRevE.ccy);
      }
      let retInv = false;
      if (retE && (retE.value < 0 || retE.value > 1.05)) {
        retInv = true;
        pushCheck("BRK_RETENTION_DOMAIN_ERR", `Client Retention Out of Domain (${pc.label})`, "[0%, 105%]", retE.value, "PERCENT", "FAIL", `Client Retention (${(retE.value * 100).toFixed(2)}%) is outside [0%, 105%].`, [retE.ref]);
      }
      let prodInv = false;
      if (endProdE && endProdE.value <= 0) {
        prodInv = true;
        pushCheck("BRK_PRODUCER_DOMAIN_ERR", `Non-Positive Ending Producers (${pc.label})`, "> 0", endProdE.value, "PRODUCERS", "FAIL", `Ending Producers (${endProdE.value}) must be strictly positive.`, [endProdE.ref]);
      }
      let debtInv = false;
      if (debtE && debtE.value < 0) {
        debtInv = true;
        pushCheck("BRK_DEBT_DOMAIN_ERR", `Negative Total Debt (${pc.label})`, ">= 0", debtE.value, "CURRENCY", "FAIL", `Total Debt (${formatBrokerMoney(debtE.value, debtE.ccy)}) cannot be negative.`, entryRefs(debtE), undefined, debtE.ccy);
      }
      let cashInv = false;
      if (cashE && cashE.value < 0) {
        cashInv = true;
        pushCheck("BRK_CASH_DOMAIN_ERR", `Negative Corporate Cash (${pc.label})`, ">= 0", cashE.value, "CURRENCY", "FAIL", `Corporate Cash (${formatBrokerMoney(cashE.value, cashE.ccy)}) cannot be negative.`, [cashE.ref], undefined, cashE.ccy);
      }

      const isAmbiguousYtd = pInfo.kind === "YTD" && pInfo.months === 0;
      const annFactors: number[] =
        pInfo.months > 0 && pInfo.months < 12
          ? [12 / pInfo.months]
          : pInfo.weeks === 53
            ? [1, 52 / 53]
            : [1];
      const seriesKey = pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H" ? `${pInfo.kind}` : "";

      // 1. Placed Premium × Commission Rate = Core Commissions & Fees
      if (!premInv && !commRateInv && premE && commRateE && coreCommE && !additiveMismatchKeys.has("CORE_COMMISSIONS_FEES")) {
        if (!hasCurrencyMismatch("Placed Premium × Commission Rate", "CURRENCY", [premE, coreCommE])) {
          const expCore = premE.value * commRateE.value;
          const diff = coreCommE.value - expCore;
          const tol = Math.max(localMoneyTol(coreCommE), 0.005 * Math.abs(expCore));
          pushCheck(
            "BRK_PREMIUM_COMMISSION_PROOF",
            `Premium Placement Commission Proof (Placed Premium × Comm Rate) (${pc.label})`,
            expCore,
            coreCommE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Placed Premium (${formatBrokerMoney(premE.value, coreCommE.ccy)}) × ${(commRateE.value * 100).toFixed(2)}% = ${formatBrokerMoney(expCore, coreCommE.ccy)} vs Core Commissions & Fees ${formatBrokerMoney(coreCommE.value, coreCommE.ccy)}.`,
            [premE.ref, commRateE.ref, ...entryRefs(coreCommE)],
            diff,
            coreCommE.ccy,
          );
        }
      }

      // 2. Brokerage Revenue Mix & Contingent Commission Share
      const hasAdditiveRevMismatch =
        additiveMismatchKeys.has("CORE_COMMISSIONS_FEES") ||
        additiveMismatchKeys.has("CONTINGENT_COMMISSIONS") ||
        additiveMismatchKeys.has("CONSULTING_ADVISORY_REV") ||
        additiveMismatchKeys.has("OTHER_REV");
      const revParts = [coreCommE, contCommE, fidIncE, consRevE, othRevE].filter((x): x is ValEntry => Boolean(x));
      if (totRevE && !totRevInv && revParts.length >= 2 && !hasAdditiveRevMismatch) {
        if (!hasCurrencyMismatch("Brokerage Revenue Mix", "CURRENCY", [...revParts, totRevE])) {
          const expRev = revParts.reduce((s, e) => s + e.value, 0);
          const diff = totRevE.value - expRev;
          const tol = localMoneyTol(...revParts, totRevE);
          pushCheck(
            "BRK_REV_MIX_PROOF",
            `Brokerage Revenue Mix Proof (${revParts.length} Streams = Total Revenue) (${pc.label})`,
            expRev,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of brokerage revenue streams = ${formatBrokerMoney(expRev, totRevE.ccy)} vs Total Revenue ${formatBrokerMoney(totRevE.value, totRevE.ccy)}.`,
            [...revParts.flatMap((e) => entryRefs(e)), totRevE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (contCommE && !additiveMismatchKeys.has("CONTINGENT_COMMISSIONS") && totRevE && !totRevInv && contMixE) {
        if (!hasCurrencyMismatch("Contingent Commission Mix %", "PERCENT", [contCommE, totRevE])) {
          const expContMix = contCommE.value / totRevE.value;
          const diff = contMixE.value - expContMix;
          pushCheck(
            "BRK_CONTINGENT_SHARE_PROOF",
            `Contingent Commission Share Proof (Contingent ÷ Total Revenue) (${pc.label})`,
            expContMix,
            contMixE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Contingent Commissions / Total Revenue = ${(expContMix * 100).toFixed(2)}% vs reported ${(contMixE.value * 100).toFixed(2)}%.`,
            [...entryRefs(contCommE), totRevE.ref, contMixE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 3. Organic Revenue Growth Bridge (Organic + M&A + FX = Total Growth)
      if (totGrowthE && orgGrowthE && (maGrowthE || fxGrowthE)) {
        const expGrowth = orgGrowthE.value + (maGrowthE?.value ?? 0) + (fxGrowthE?.value ?? 0);
        const diff = totGrowthE.value - expGrowth;
        pushCheck(
          "BRK_ORGANIC_GROWTH_BRIDGE",
          `Revenue Growth Bridge Proof (Organic${maGrowthE ? " + M&A" : ""}${fxGrowthE ? " + FX" : ""}) (${pc.label})`,
          expGrowth,
          totGrowthE.value,
          "PERCENT",
          Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
          `Organic (${(orgGrowthE.value * 100).toFixed(2)}%)${maGrowthE ? ` + M&A (${(maGrowthE.value * 100).toFixed(2)}%)` : ""}${fxGrowthE ? ` + FX (${(fxGrowthE.value * 100).toFixed(2)}%)` : ""} = ${(expGrowth * 100).toFixed(2)}% vs Total Growth ${(totGrowthE.value * 100).toFixed(2)}%.`,
          [orgGrowthE.ref, ...(maGrowthE ? [maGrowthE.ref] : []), ...(fxGrowthE ? [fxGrowthE.ref] : []), totGrowthE.ref],
          diff,
        );
      }

      // 4. Producer Headcount Rollforward, Carryforward & Revenue per Producer
      const prevEndProd = seriesKey ? prevSeriesEndProducers.get(seriesKey) : undefined;
      if (!prodInv && begProdE && prevEndProd && isConsecutivePeriod(prevEndProd.pInfo, pInfo)) {
        const diff = begProdE.value - prevEndProd.value;
        pushCheck(
          "BRK_PRODUCER_CARRYFORWARD",
          `Producer Headcount Carryforward (${prevEndProd.period} Ending → ${pc.label} Beginning)`,
          prevEndProd.value,
          begProdE.value,
          "PRODUCERS",
          Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
          `Prior Ending Producers (${Math.round(prevEndProd.value)}) vs Current Beginning Producers (${Math.round(begProdE.value)}).`,
          [prevEndProd.ref, begProdE.ref],
          diff,
        );
      }
      if (!prodInv && begProdE && hiredProdE && endProdE) {
        const depAbs = depProdE ? Math.abs(depProdE.value) : 0;
        const expEndP = begProdE.value + hiredProdE.value - depAbs;
        const diff = endProdE.value - expEndP;
        pushCheck(
          "BRK_PRODUCER_ROLLFORWARD",
          `Producer Headcount Rollforward (Beg + Hires${depProdE ? " − Departures" : ""}) (${pc.label})`,
          expEndP,
          endProdE.value,
          "PRODUCERS",
          Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
          `Beg (${Math.round(begProdE.value)}) + Hires (${Math.round(hiredProdE.value)})${depProdE ? ` − Departures (${Math.round(depAbs)})` : ""} = ${Math.round(expEndP)} vs Ending ${Math.round(endProdE.value)}.`,
          [begProdE.ref, ...entryRefs(hiredProdE), ...entryRefs(depProdE), endProdE.ref],
          diff,
        );
      }
      if (!prodInv && seriesKey && endProdE) {
        prevSeriesEndProducers.set(seriesKey, { value: endProdE.value, period: pc.label, pInfo, ref: endProdE.ref });
      }
      if (!isAmbiguousYtd && !prodInv && endProdE && totRevE && !totRevInv && revPerProdE) {
        if (!hasCurrencyMismatch("Revenue per Producer", "CURRENCY", [totRevE, revPerProdE])) {
          const bases = [endProdE.value];
          if (begProdE && begProdE.value > 0) bases.push((begProdE.value + endProdE.value) / 2);
          const revBases = [totRevE.value, ...(coreCommE && coreCommE.ccy === totRevE.ccy ? [coreCommE.value] : [])];
          const cands: number[] = [];
          for (const rb of revBases) for (const b of bases) for (const af of annFactors) cands.push((rb * af) / b);
          let best = cands[0]!;
          for (const c of cands) if (Math.abs(revPerProdE.value - c) < Math.abs(revPerProdE.value - best)) best = c;
          const diff = revPerProdE.value - best;
          const tol = Math.max(500, 0.015 * Math.abs(best));
          pushCheck(
            "BRK_REV_PER_PRODUCER_PROOF",
            `Revenue per Producer Proof (Annualized Revenue ÷ Producers) (${pc.label})`,
            best,
            revPerProdE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Implied Revenue / Producer = ${formatBrokerMoney(best, revPerProdE.ccy)} vs reported ${formatBrokerMoney(revPerProdE.value, revPerProdE.ccy)}.`,
            [totRevE.ref, endProdE.ref, revPerProdE.ref],
            diff,
            revPerProdE.ccy,
          );
        }
      }

      // 5. Comp Ratio, OpEx Ratio, EBIT Bridge & Margin, Adjusted EBITDAC Bridge & Margin
      if (compE && !hasCompMismatch && totRevE && !totRevInv && compRatioE) {
        if (!hasCurrencyMismatch("Compensation Ratio %", "PERCENT", [compE, totRevE])) {
          const expCr = expenseOutflow(compE) / totRevE.value;
          const diff = compRatioE.value - expCr;
          pushCheck(
            "BRK_COMP_RATIO_PROOF",
            `Compensation & Benefits Ratio Proof (Comp ÷ Total Revenue) (${pc.label})`,
            expCr,
            compRatioE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Comp & Benefits / Total Revenue = ${(expCr * 100).toFixed(2)}% vs reported ${(compRatioE.value * 100).toFixed(2)}%.`,
            [...entryRefs(compE), totRevE.ref, compRatioE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      // RT93-08: Hoist isNegCompConv above BRK_OPEX_RATIO_PROOF so negative OTHER_OPEX (book divestiture gain) uses signed ratio!
      const isNegCompConv = Boolean(compE && compE.value < 0);
      const otherOpexSignedOut = otherOpexE ? (isNegCompConv ? -otherOpexE.value : otherOpexE.value) : 0;
      const earnoutSignedOut = earnoutE ? (isNegCompConv ? -earnoutE.value : earnoutE.value) : 0;
      const daOutVal = daE ? expenseOutflow(daE) : 0;
      const sbcOutVal = sbcE ? expenseOutflow(sbcE) : 0;

      if (otherOpexE && !additiveMismatchKeys.has("OTHER_OPEX") && totRevE && !totRevInv && opexRatioE) {
        if (!hasCurrencyMismatch("Other OpEx Ratio %", "PERCENT", [otherOpexE, totRevE])) {
          const expOr = otherOpexSignedOut / totRevE.value;
          const diff = opexRatioE.value - expOr;
          pushCheck(
            "BRK_OPEX_RATIO_PROOF",
            `Other Operating Expense Ratio Proof (Other OpEx ÷ Total Revenue) (${pc.label})`,
            expOr,
            opexRatioE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Other OpEx / Total Revenue = ${(expOr * 100).toFixed(2)}% vs reported ${(opexRatioE.value * 100).toFixed(2)}%.`,
            [...entryRefs(otherOpexE), totRevE.ref, opexRatioE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      if (totRevE && !totRevInv && compE && !hasCompMismatch && ebitE && !hasDaMismatch) {
        const ebEntries = [
          totRevE,
          compE,
          ...(otherOpexE ? [otherOpexE] : []),
          ...(daE ? [daE] : []),
          ...(earnoutE ? [earnoutE] : []),
          ebitE,
        ];
        if (!hasCurrencyMismatch("Operating Income (EBIT) Bridge", "CURRENCY", ebEntries)) {
          const compDed = expenseOutflow(compE);
          const base = totRevE.value - compDed - otherOpexSignedOut;
          const cands: Array<{ exp: number; suffix: string }> = [
            { exp: base - daOutVal - earnoutSignedOut, suffix: `${daE ? " − D&A" : ""}${earnoutE ? " − Earnout Chg" : ""}` },
            { exp: base - daOutVal, suffix: daE ? " − D&A" : "" },
            { exp: base, suffix: "" },
          ];
          let best = cands[0]!;
          for (const c of cands) if (Math.abs(ebitE.value - c.exp) < Math.abs(ebitE.value - best.exp)) best = c;
          const diff = ebitE.value - best.exp;
          const tol = localMoneyTol(...ebEntries);
          pushCheck(
            "BRK_EBIT_BRIDGE_PROOF",
            `Operating Income (EBIT) Bridge Proof (Rev − Comp${otherOpexE ? " − Other OpEx" : ""}${best.suffix}) (${pc.label})`,
            best.exp,
            ebitE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Expected EBIT (${formatBrokerMoney(best.exp, ebitE.ccy)}) vs reported EBIT ${formatBrokerMoney(ebitE.value, ebitE.ccy)}.`,
            ebEntries.flatMap((e) => entryRefs(e)),
            diff,
            ebitE.ccy,
          );
        }
      }
      if (ebitE && totRevE && !totRevInv && ebitMgnE) {
        if (!hasCurrencyMismatch("Operating Margin", "PERCENT", [ebitE, totRevE])) {
          const expEm = ebitE.value / totRevE.value;
          const diff = ebitMgnE.value - expEm;
          pushCheck(
            "BRK_EBIT_MARGIN_PROOF",
            `Operating (EBIT) Margin Proof (${pc.label})`,
            expEm,
            ebitMgnE.value,
            "PERCENT",
            Math.abs(diff) <= tightMarginPctTol ? "PASS" : "FAIL",
            `EBIT / Total Revenue = ${(expEm * 100).toFixed(2)}% vs reported ${(ebitMgnE.value * 100).toFixed(2)}%.`,
            [ebitE.ref, totRevE.ref, ebitMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      if (ebitE && daE && !hasDaMismatch && ebitdacE) {
        const ecEntries = [ebitE, daE, ...(earnoutE ? [earnoutE] : []), ...(sbcE ? [sbcE] : []), ebitdacE];
        if (!hasCurrencyMismatch("Adjusted EBITDAC Bridge", "CURRENCY", ecEntries)) {
          const cands: Array<{ exp: number; suffix: string }> = [
            { exp: ebitE.value + daOutVal, suffix: " + D&A" },
          ];
          if (earnoutE) cands.push({ exp: ebitE.value + daOutVal + earnoutSignedOut, suffix: " + D&A + Earnout Chg" });
          if (sbcE) {
            cands.push({ exp: ebitE.value + daOutVal + sbcOutVal, suffix: " + D&A + SBC" });
            if (earnoutE) cands.push({ exp: ebitE.value + daOutVal + earnoutSignedOut + sbcOutVal, suffix: " + D&A + Earnout Chg + SBC" });
          }
          let best = cands[0]!;
          for (const c of cands) if (Math.abs(ebitdacE.value - c.exp) < Math.abs(ebitdacE.value - best.exp)) best = c;
          const diff = ebitdacE.value - best.exp;
          const tol = localMoneyTol(...ecEntries);
          pushCheck(
            "BRK_EBITDAC_BRIDGE_PROOF",
            `Adjusted EBITDAC Bridge Proof (EBIT${best.suffix}) (${pc.label})`,
            best.exp,
            ebitdacE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Expected Adj. EBITDAC (${formatBrokerMoney(best.exp, ebitdacE.ccy)}) vs reported ${formatBrokerMoney(ebitdacE.value, ebitdacE.ccy)}.`,
            ecEntries.flatMap((e) => entryRefs(e)),
            diff,
            ebitdacE.ccy,
          );
        }
      }
      if (ebitdacE && totRevE && !totRevInv && ebitdacMgnE) {
        if (!hasCurrencyMismatch("Adjusted EBITDAC Margin", "PERCENT", [ebitdacE, totRevE])) {
          const expCm = ebitdacE.value / totRevE.value;
          const diff = ebitdacMgnE.value - expCm;
          pushCheck(
            "BRK_EBITDAC_MARGIN_PROOF",
            `Adjusted EBITDAC Margin Proof (${pc.label})`,
            expCm,
            ebitdacMgnE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Adj. EBITDAC / Total Revenue = ${(expCm * 100).toFixed(2)}% vs reported ${(ebitdacMgnE.value * 100).toFixed(2)}%.`,
            [ebitdacE.ref, totRevE.ref, ebitdacMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 6. Fiduciary Trust Parity & Yield, FCF Bridge/Conversion, Corporate Net Debt & Net Leverage
      if (fidAssetsE && fidLiabE) {
        if (!hasCurrencyMismatch("Fiduciary Trust Parity", "CURRENCY", [fidAssetsE, fidLiabE])) {
          const diff = fidAssetsE.value - fidLiabE.value;
          const tol = localMoneyTol(fidAssetsE, fidLiabE);
          pushCheck(
            "BRK_FIDUCIARY_PARITY_PROOF",
            `Fiduciary Trust Account Parity (Fiduciary Assets == Fiduciary Liabilities) (${pc.label})`,
            fidLiabE.value,
            fidAssetsE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Fiduciary Assets (${formatBrokerMoney(fidAssetsE.value, fidAssetsE.ccy)}) vs Fiduciary Liabilities (${formatBrokerMoney(fidLiabE.value, fidLiabE.ccy)}).`,
            [fidAssetsE.ref, fidLiabE.ref],
            diff,
            fidAssetsE.ccy,
          );
        }
      }
      const prevFid = seriesKey ? prevSeriesFidAssets.get(seriesKey) : undefined;
      const avgFidVal =
        fidAssetsE && fidAssetsE.value > 0 && prevFid && prevFid.ccy === fidAssetsE.ccy && isConsecutivePeriod(prevFid.pInfo, pInfo)
          ? (prevFid.value + fidAssetsE.value) / 2
          : undefined;
      if (!isAmbiguousYtd && fidIncE && fidAssetsE && fidAssetsE.value > 0 && fidYieldE) {
        if (!hasCurrencyMismatch("Fiduciary Investment Yield", "PERCENT", [fidIncE, fidAssetsE])) {
          const cands: number[] = [];
          for (const af of annFactors) {
            cands.push((fidIncE.value * af) / fidAssetsE.value);
            if (avgFidVal && avgFidVal > 0) cands.push((fidIncE.value * af) / avgFidVal);
          }
          let best = cands[0]!;
          for (const c of cands) if (Math.abs(fidYieldE.value - c) < Math.abs(fidYieldE.value - best)) best = c;
          const diff = fidYieldE.value - best;
          pushCheck(
            "BRK_FIDUCIARY_YIELD_PROOF",
            `Fiduciary Investment Yield Proof (Annualized Fiduciary Income ÷ Fiduciary Funds) (${pc.label})`,
            best,
            fidYieldE.value,
            "PERCENT",
            Math.abs(diff) <= tightMarginPctTol ? "PASS" : "FAIL",
            `Annualized Fiduciary Income / Fiduciary Funds = ${(best * 100).toFixed(2)}% vs reported ${(fidYieldE.value * 100).toFixed(2)}%.`,
            [fidIncE.ref, fidAssetsE.ref, fidYieldE.ref],
            diff,
          );
        }
      }
      if (seriesKey && fidAssetsE && fidAssetsE.value > 0) {
        prevSeriesFidAssets.set(seriesKey, { value: fidAssetsE.value, ccy: fidAssetsE.ccy, pInfo, ref: fidAssetsE.ref });
      }

      if (ocfE && capexE && !hasCapexMismatch && fcfE) {
        if (!hasCurrencyMismatch("Free Cash Flow Bridge", "CURRENCY", [ocfE, capexE, fcfE])) {
          const expFcf = ocfE.value - Math.abs(capexE.value);
          const diff = fcfE.value - expFcf;
          const tol = localMoneyTol(ocfE, capexE, fcfE);
          pushCheck(
            "BRK_FCF_BRIDGE_PROOF",
            `Free Cash Flow Bridge Proof (OCF − CapEx) (${pc.label})`,
            expFcf,
            fcfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `OCF (${formatBrokerMoney(ocfE.value, fcfE.ccy)}) − CapEx (${formatBrokerMoney(Math.abs(capexE.value), fcfE.ccy)}) = ${formatBrokerMoney(expFcf, fcfE.ccy)} vs FCF ${formatBrokerMoney(fcfE.value, fcfE.ccy)}.`,
            [ocfE.ref, ...entryRefs(capexE), fcfE.ref],
            diff,
            fcfE.ccy,
          );
        }
      }
      const effFcfE =
        fcfE ??
        (ocfE && capexE && !hasCapexMismatch && ocfE.ccy === capexE.ccy
          ? { value: ocfE.value - Math.abs(capexE.value), ref: ocfE.ref, priority: ocfE.priority, scale: ocfE.scale, ccy: ocfE.ccy }
          : undefined);
      if (effFcfE && totRevE && !totRevInv && fcfMgnE) {
        const fmEntries = [...(fcfE ? [fcfE] : [ocfE!, capexE!]), totRevE];
        if (!hasCurrencyMismatch("FCF Margin", "PERCENT", fmEntries)) {
          const expFm = effFcfE.value / totRevE.value;
          const diff = fcfMgnE.value - expFm;
          pushCheck(
            "BRK_FCF_MARGIN_PROOF",
            `Free Cash Flow Margin Proof (FCF ÷ Total Revenue) (${pc.label})`,
            expFm,
            fcfMgnE.value,
            "PERCENT",
            Math.abs(diff) <= tightMarginPctTol ? "PASS" : "FAIL",
            `FCF / Total Revenue = ${(expFm * 100).toFixed(2)}% vs reported ${(fcfMgnE.value * 100).toFixed(2)}%.`,
            [...fmEntries.flatMap((e) => entryRefs(e)), fcfMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (effFcfE && fcfConvE && ((ebitdacE && ebitdacE.value > 0) || (adjNiE && adjNiE.value > 0))) {
        const convCands: Array<{ exp: number; lbl: string; ref: BrokerCellRef }> = [];
        if (ebitdacE && ebitdacE.value > 0 && ebitdacE.ccy === effFcfE.ccy) convCands.push({ exp: effFcfE.value / ebitdacE.value, lbl: "Adj. EBITDAC", ref: ebitdacE.ref });
        if (adjNiE && adjNiE.value > 0 && adjNiE.ccy === effFcfE.ccy) convCands.push({ exp: effFcfE.value / adjNiE.value, lbl: "Adj. Net Income", ref: adjNiE.ref });
        if (convCands.length === 0) {
          const denomE = ebitdacE && ebitdacE.value > 0 ? ebitdacE : adjNiE!;
          hasCurrencyMismatch("FCF Conversion", "PERCENT", [effFcfE, denomE]);
        } else {
          let best = convCands[0]!;
          for (const c of convCands) if (Math.abs(fcfConvE.value - c.exp) < Math.abs(fcfConvE.value - best.exp)) best = c;
          const diff = fcfConvE.value - best.exp;
          pushCheck(
            "BRK_FCF_CONVERSION_PROOF",
            `FCF Conversion Proof (FCF ÷ ${best.lbl}) (${pc.label})`,
            best.exp,
            fcfConvE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `FCF / ${best.lbl} = ${(best.exp * 100).toFixed(2)}% vs reported ${(fcfConvE.value * 100).toFixed(2)}%.`,
            [effFcfE.ref, best.ref, fcfConvE.ref],
            diff,
          );
        }
      }

      if (debtE && !debtInv && !hasDebtMismatch && cashE && !cashInv && netDebtE) {
        if (!hasCurrencyMismatch("Corporate Net Debt Bridge", "CURRENCY", [debtE, cashE, netDebtE])) {
          const expNd = debtE.value - cashE.value;
          const diff = netDebtE.value - expNd;
          const tol = localMoneyTol(debtE, cashE, netDebtE);
          pushCheck(
            "BRK_CORPORATE_NET_DEBT_PROOF",
            `Corporate Net Debt Bridge Proof (Total Debt − Unrestricted Corporate Cash) (${pc.label})`,
            expNd,
            netDebtE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Debt (${formatBrokerMoney(debtE.value, netDebtE.ccy)}) − Corporate Cash (${formatBrokerMoney(cashE.value, netDebtE.ccy)}) = ${formatBrokerMoney(expNd, netDebtE.ccy)} vs Net Debt ${formatBrokerMoney(netDebtE.value, netDebtE.ccy)}.`,
            [...entryRefs(debtE), cashE.ref, netDebtE.ref],
            diff,
            netDebtE.ccy,
          );
        }
      }
      const effNdE =
        netDebtE ??
        (debtE && !debtInv && !hasDebtMismatch && cashE && !cashInv && debtE.ccy === cashE.ccy
          ? { value: debtE.value - cashE.value, ref: debtE.ref, extraRefs: [cashE.ref], priority: debtE.priority, scale: debtE.scale, ccy: debtE.ccy }
          : undefined);
      if (!isAmbiguousYtd && effNdE && ebitdacE && ebitdacE.value > 0 && netLevE) {
        if (!hasCurrencyMismatch("Net Leverage Ratio", "MULTIPLE", [effNdE, ebitdacE])) {
          const levCands = annFactors.map((af) => effNdE.value / (ebitdacE.value * af));
          let bestLev = levCands[0]!;
          for (const lv of levCands) if (Math.abs(netLevE.value - lv) < Math.abs(netLevE.value - bestLev)) bestLev = lv;
          const diff = netLevE.value - bestLev;
          pushCheck(
            "BRK_NET_LEVERAGE_PROOF",
            `Corporate Net Leverage Proof (Net Debt ÷ Annualized Adj. EBITDAC) (${pc.label})`,
            bestLev,
            netLevE.value,
            "MULTIPLE",
            Math.abs(diff) <= Math.max(0.05, 0.015 * Math.abs(bestLev)) ? "PASS" : "FAIL",
            `Corporate Net Debt / Annualized Adj. EBITDAC = ${bestLev.toFixed(2)}x vs reported ${netLevE.value.toFixed(2)}x.`,
            [...entryRefs(effNdE), ebitdacE.ref, netLevE.ref],
            diff,
          );
        }
      }

      // 7. 5 Peer-Tiered Institutional AMBER Watches
      if (orgGrowthE && orgGrowthE.value < 0.03 && !periodFailedKeys.has("BRK_ORGANIC_GROWTH_BRIDGE")) {
        pushCheck(
          "BRK_ORGANIC_GROWTH_WATCH",
          `Organic Brokerage Growth Below 3.0% Watch (${pc.label})`,
          ">= 3.0%",
          orgGrowthE.value,
          "PERCENT",
          "WARNING",
          `Organic revenue growth (${(orgGrowthE.value * 100).toFixed(1)}%) is below 3.0% — commercial P&C pricing / retention headwind.`,
          [orgGrowthE.ref],
        );
      }
      if (retE && !retInv && retE.value < 0.9) {
        pushCheck(
          "BRK_RETENTION_WATCH",
          `Client Retention Below 90.0% Watch (${pc.label})`,
          ">= 90.0%",
          retE.value,
          "PERCENT",
          "WARNING",
          `Client retention of ${(retE.value * 100).toFixed(1)}% is below the 90.0% institutional commercial brokerage benchmark.`,
          [retE.ref],
        );
      }
      const effCompRatio = compRatioE?.value ?? (compE && !hasCompMismatch && totRevE && !totRevInv && compE.ccy === totRevE.ccy ? expenseOutflow(compE) / totRevE.value : undefined);
      if (effCompRatio !== undefined && effCompRatio > 0.6 && !periodFailedKeys.has("BRK_COMP_RATIO_PROOF")) {
        pushCheck(
          "BRK_COMP_RATIO_WATCH",
          `Compensation & Benefits Ratio Above 60.0% Watch (${pc.label})`,
          "<= 60.0%",
          effCompRatio,
          "PERCENT",
          "WARNING",
          `Compensation & Benefits ratio (${(effCompRatio * 100).toFixed(1)}%) exceeds 60.0% — producer payout / retention cost pressure.`,
          [...(compRatioE ? [compRatioE.ref] : []), ...entryRefs(compE), ...(totRevE ? [totRevE.ref] : [])],
        );
      }
      const effEbitdacMgn = ebitdacMgnE?.value ?? (ebitdacE && totRevE && !totRevInv && ebitdacE.ccy === totRevE.ccy ? ebitdacE.value / totRevE.value : undefined);
      const ebitdacFloor = isConsultingHybridPeer ? 0.2 : 0.24;
      if (effEbitdacMgn !== undefined && effEbitdacMgn < ebitdacFloor && !periodFailedKeys.has("BRK_EBITDAC_MARGIN_PROOF")) {
        pushCheck(
          "BRK_EBITDAC_MARGIN_WATCH",
          `Adjusted EBITDAC Margin Below Peer Floor (${pc.label})`,
          `>= ${(ebitdacFloor * 100).toFixed(0)}%`,
          effEbitdacMgn,
          "PERCENT",
          "WARNING",
          `Adjusted EBITDAC Margin (${(effEbitdacMgn * 100).toFixed(1)}%) is below the ${(ebitdacFloor * 100).toFixed(0)}% ${isConsultingHybridPeer ? "Broker/Consulting Hybrid" : "Commercial Broker / MGA"} peer floor.`,
          [...(ebitdacMgnE ? [ebitdacMgnE.ref] : []), ...(ebitdacE ? [ebitdacE.ref] : []), ...(totRevE ? [totRevE.ref] : [])],
        );
      }
      const effNetLev =
        netLevE?.value ??
        (!isAmbiguousYtd && effNdE && ebitdacE && ebitdacE.value > 0 && effNdE.ccy === ebitdacE.ccy
          ? effNdE.value / (ebitdacE.value * annFactors[0]!)
          : undefined);
      if (effNetLev !== undefined && effNetLev > 3.5 && !periodFailedKeys.has("BRK_NET_LEVERAGE_PROOF")) {
        pushCheck(
          "BRK_NET_LEVERAGE_WATCH",
          `Corporate Net Leverage Above 3.5x Watch (${pc.label})`,
          "<= 3.5x",
          effNetLev,
          "MULTIPLE",
          "WARNING",
          `Corporate Net Debt / Adj. EBITDAC (${effNetLev.toFixed(2)}x) exceeds 3.5x broker M&A roll-up credit threshold.`,
          [...(netLevE ? [netLevE.ref] : []), ...entryRefs(effNdE), ...(ebitdacE ? [ebitdacE.ref] : [])],
        );
      }

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        moneyTol: baseMoneyTol,
        placedPremium: premE?.value,
        commissionRatePct: commRateE?.value,
        coreCommissionsFees: coreCommE?.value,
        contingentCommissions: contCommE?.value,
        contingentMixPct: contMixE?.value ?? (contCommE && totRevE && totRevE.value > 0 ? contCommE.value / totRevE.value : undefined),
        fiduciaryInvIncome: fidIncE?.value,
        consultingAdvisoryRev: consRevE?.value,
        otherRev: othRevE?.value,
        totalRevenue: totRevE?.value,
        totalRevGrowthPct: totGrowthE?.value,
        organicGrowthPct: orgGrowthE?.value,
        maGrowthPct: maGrowthE?.value,
        fxGrowthPct: fxGrowthE?.value,
        clientRetentionPct: retE?.value,
        begProducers: begProdE?.value,
        producersHired: hiredProdE?.value,
        producersDeparted: depProdE?.value,
        endProducers: endProdE?.value,
        revPerProducer: revPerProdE?.value,
        compBenefits: compE?.value,
        compRatioPct: effCompRatio,
        otherOpex: otherOpexE?.value,
        otherOpexRatioPct: opexRatioE?.value,
        daExpense: daE?.value,
        earnoutChange: earnoutE?.value,
        sbcExpense: sbcE?.value,
        ebit: ebitE?.value,
        ebitMarginPct: ebitMgnE?.value ?? (ebitE && totRevE && totRevE.value > 0 ? ebitE.value / totRevE.value : undefined),
        adjEbitdac: ebitdacE?.value,
        adjEbitdacMarginPct: effEbitdacMgn,
        adjNetIncome: adjNiE?.value,
        ocf: ocfE?.value,
        capex: capexE?.value,
        fcf: effFcfE?.value,
        fcfMarginPct: fcfMgnE?.value,
        fcfConversionPct: fcfConvE?.value,
        fiduciaryAssets: fidAssetsE?.value,
        fiduciaryLiabilities: fidLiabE?.value,
        fiduciaryYieldPct: fidYieldE?.value,
        totalDebt: debtE?.value,
        corporateCash: cashE?.value,
        netDebt: effNdE?.value,
        netLeverageX: effNetLev,
      });
    }
  }

  if (schedule.length === 0 && checks.length === 0) {
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      checks,
      schedule,
      metrics: { periodCount: 0 },
      warnings: ["No P&C Insurance Broker, Reinsurance Broker or MGA schedule detected in this workbook."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const latest = schedule[schedule.length - 1];
  const findLast = <K extends keyof BrokerPeriodSchedule>(k: K): BrokerPeriodSchedule[K] | undefined => {
    for (let i = schedule.length - 1; i >= 0; i--) {
      if (schedule[i]![k] !== undefined) return schedule[i]![k];
    }
    return undefined;
  };
  const findLastWithCcy = (k: keyof BrokerPeriodSchedule): { val?: number; ccy?: string } => {
    for (let i = schedule.length - 1; i >= 0; i--) {
      const v = schedule[i]![k];
      if (typeof v === "number") return { val: v, ccy: schedule[i]!.currency };
    }
    return {};
  };

  const premLast = findLastWithCcy("placedPremium");
  const revLast = findLastWithCcy("totalRevenue");
  const rppLast = findLastWithCcy("revPerProducer");
  const ecLast = findLastWithCcy("adjEbitdac");
  const fcfLast = findLastWithCcy("fcf");
  const fidLast = findLastWithCcy("fiduciaryAssets");
  const ndLast = findLastWithCcy("netDebt");

  const metrics: BrokerAuditMetrics = {
    periodCount: schedule.length,
    latestPeriod: latest?.period,
    latestCurrency: latest?.currency,
    latestPlacedPremium: premLast.val,
    latestPlacedPremiumCurrency: premLast.ccy,
    latestCommissionRatePct: findLast("commissionRatePct"),
    latestTotalRevenue: revLast.val,
    latestTotalRevenueCurrency: revLast.ccy,
    latestOrganicGrowthPct: findLast("organicGrowthPct"),
    latestClientRetentionPct: findLast("clientRetentionPct"),
    latestContingentMixPct: findLast("contingentMixPct"),
    latestEndProducers: findLast("endProducers"),
    latestRevPerProducer: rppLast.val,
    latestRevPerProducerCurrency: rppLast.ccy,
    latestCompRatioPct: findLast("compRatioPct"),
    latestEbitMarginPct: findLast("ebitMarginPct"),
    latestAdjEbitdac: ecLast.val,
    latestAdjEbitdacCurrency: ecLast.ccy,
    latestAdjEbitdacMarginPct: findLast("adjEbitdacMarginPct"),
    latestFcf: fcfLast.val,
    latestFcfCurrency: fcfLast.ccy,
    latestFcfConversionPct: findLast("fcfConversionPct"),
    latestFiduciaryAssets: fidLast.val,
    latestFiduciaryAssetsCurrency: fidLast.ccy,
    latestFiduciaryYieldPct: findLast("fiduciaryYieldPct"),
    latestNetDebt: ndLast.val,
    latestNetDebtCurrency: ndLast.ccy,
    latestNetLeverageX: findLast("netLeverageX"),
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
    metrics,
    warnings,
  };
}

export function buildInsuranceBrokersMgaAuditMemoMarkdown(
  report: BrokerAuditReport,
  meta?: { clientName?: string; engagementPeriod?: string; preparedBy?: string; reviewer?: string },
): string {
  const m = report.metrics;
  const ccy = m.latestCurrency ?? "USD";
  const lines: string[] = [
    `# Institutional P&C Insurance Brokers, Reinsurance Brokers & MGAs Audit Memo`,
    ``,
    `- **Source Workbook:** \`${report.sourceName}\``,
    `- **Engine Version:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
  ];
  if (meta?.clientName) lines.push(`- **Client / Target:** ${meta.clientName}`);
  if (meta?.engagementPeriod) lines.push(`- **Engagement Period:** ${meta.engagementPeriod}`);
  if (meta?.preparedBy) lines.push(`- **Prepared By:** ${meta.preparedBy}`);
  if (meta?.reviewer) lines.push(`- **Reviewer:** ${meta.reviewer}`);
  lines.push(``);
  lines.push(`## Key Headline Telemetry (${m.latestPeriod ?? "Latest Period"})`);
  if (m.latestPlacedPremium !== undefined) lines.push(`- **Placed Premium Volume:** ${formatBrokerMoney(m.latestPlacedPremium, m.latestPlacedPremiumCurrency ?? ccy)}${m.latestCommissionRatePct !== undefined ? ` @ ${(m.latestCommissionRatePct * 100).toFixed(2)}% comm rate` : ""}`);
  if (m.latestTotalRevenue !== undefined) lines.push(`- **Total Brokerage Revenue:** ${formatBrokerMoney(m.latestTotalRevenue, m.latestTotalRevenueCurrency ?? ccy)}`);
  if (m.latestOrganicGrowthPct !== undefined) lines.push(`- **Organic Growth:** ${(m.latestOrganicGrowthPct * 100).toFixed(1)}%`);
  if (m.latestClientRetentionPct !== undefined) lines.push(`- **Client Retention:** ${(m.latestClientRetentionPct * 100).toFixed(1)}%`);
  if (m.latestCompRatioPct !== undefined) lines.push(`- **Compensation & Benefits Ratio:** ${(m.latestCompRatioPct * 100).toFixed(1)}%`);
  if (m.latestAdjEbitdac !== undefined) lines.push(`- **Adjusted EBITDAC:** ${formatBrokerMoney(m.latestAdjEbitdac, m.latestAdjEbitdacCurrency ?? ccy)}${m.latestAdjEbitdacMarginPct !== undefined ? ` (${(m.latestAdjEbitdacMarginPct * 100).toFixed(1)}% margin)` : ""}`);
  if (m.latestFiduciaryAssets !== undefined) lines.push(`- **Fiduciary Funds Held for Clients:** ${formatBrokerMoney(m.latestFiduciaryAssets, m.latestFiduciaryAssetsCurrency ?? ccy)}${m.latestFiduciaryYieldPct !== undefined ? ` (${(m.latestFiduciaryYieldPct * 100).toFixed(2)}% yield)` : ""}`);
  if (m.latestFcf !== undefined) lines.push(`- **Free Cash Flow:** ${formatBrokerMoney(m.latestFcf, m.latestFcfCurrency ?? ccy)}`);
  if (m.latestNetLeverageX !== undefined) lines.push(`- **Corporate Net Leverage:** ${m.latestNetLeverageX.toFixed(2)}x`);

  if (report.checks.length > 0) {
    lines.push(``, `## Audit Verification Findings`);
    lines.push(`| ID | Period | Check | Status | Detail |`);
    lines.push(`| --- | --- | --- | --- | --- |`);
    for (const c of report.checks) {
      lines.push(`| ${c.id} | ${c.period} | ${c.label.replace(/\|/g, "\\|")} | **${c.status}** | ${c.detail.replace(/\|/g, "\\|")} |`);
    }
  }
  lines.push(``, `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic verification)._`);
  return lines.join("\n");
}
