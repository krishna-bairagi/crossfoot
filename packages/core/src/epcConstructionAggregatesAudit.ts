/**
 * Crossfoot Institutional Engineering, EPC Infrastructure, Specialty Construction & Materials Aggregates Audit Engine
 * (Commercial Engine #80 — Crossfoot v10.2.0, 100% MIT/Apache-2.0, zero network).
 *
 * Covers global EPC, engineering services, specialty contracting, and heavy construction materials peers:
 *   - EPC & Specialty Contracting: Jacobs Solutions (J), AECOM (ACM), Quanta Services (PWR),
 *     EMCOR Group (EME), Fluor (FLR), WSP Global (WSP, CAD), AtkinsRéalis (ATRL, CAD),
 *     Vinci (DG, EUR), ACS (ACS, EUR), Ferrovial (FER, EUR), Balfour Beatty (BBY, GBP),
 *     Skanska (SKA, SEK), Bouygues (EN, EUR), Strabag (STR, EUR), KBR (KBR), MasTec (MTZ),
 *     Comfort Systems (FIX).
 *   - Construction Materials & Aggregates / Cement: Vulcan Materials (VMC), Martin Marietta (MLM),
 *     CRH (CRH), Eagle Materials (EXP), Summit Materials (SUM), Knife River (KNF),
 *     Cemex (CX), Holcim (HOLN, CHF), Heidelberg Materials (HEI, EUR), Buzzi (BZU, EUR).
 */

import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export type EpcCheckStatus = "PASS" | "WARNING" | "FAIL";

export type EpcCheckUnit =
  | "CURRENCY"
  | "PERCENT"
  | "TONS"
  | "MULTIPLE"
  | "YEARS"
  | "MONTHS";

export interface EpcCellRef {
  sheet: string;
  address: string;
  label: string;
}

export interface EpcAuditCheck {
  id: string;
  sheet: string;
  period: string;
  accountKey: string;
  label: string;
  expected: number | string;
  actual: number | string;
  variance?: number;
  unit: EpcCheckUnit;
  currency: string;
  status: EpcCheckStatus;
  detail: string;
  refs: EpcCellRef[];
}

export interface EpcPeriodSchedule {
  sheet: string;
  period: string;
  currency: string;
  monthsInPeriod: number;
  moneyTol: number;
  // Backlog & Bookings (EPC & Infrastructure)
  begBacklog?: number;
  newAwards?: number;
  backlogAdjustments?: number;
  endBacklog?: number;
  bookToBillX?: number;
  backlogCoverageYears?: number;
  // Heavy Materials & Aggregates Volume / Pricing
  aggregatesShipmentsTons?: number;
  aggregatesAspPerTon?: number;
  aggregatesMaterialsRev?: number;
  asphaltReadyMixRev?: number;
  cashGrossProfit?: number;
  cashGpPerTon?: number;
  // EPC Contract-Type Revenue Mix
  fixedPriceRev?: number;
  costPlusRev?: number;
  otherRev?: number;
  totalRevenue?: number;
  fixedPriceMixPct?: number;
  // Profitability & Operating Bridges
  costOfSales?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  sgaExpense?: number;
  sgaPctRev?: number;
  daExpense?: number;
  sbcExpense?: number;
  otherOpex?: number;
  ebit?: number;
  ebitMarginPct?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  adjNetIncome?: number;
  // Cash Flow, ASC 606 Percentage-of-Completion Working Capital (CIE / BIE) & Balance Sheet
  ocf?: number;
  capex?: number;
  fcf?: number;
  fcfMarginPct?: number;
  fcfConversionPct?: number;
  unbilledCie?: number;
  overbilledBie?: number;
  netCieBie?: number;
  totalDebt?: number;
  cashEquiv?: number;
  netDebt?: number;
  netLeverageX?: number;
}

export interface EpcAuditMetrics {
  periodCount: number;
  latestPeriod?: string;
  latestCurrency?: string;
  latestTotalRevenue?: number;
  latestTotalRevenueCurrency?: string;
  latestEndBacklog?: number;
  latestEndBacklogCurrency?: string;
  latestNewAwards?: number;
  latestBookToBillX?: number;
  latestBacklogCoverageYears?: number;
  latestAggregatesTons?: number;
  latestAggregatesAsp?: number;
  latestAggregatesAspCurrency?: string;
  latestCashGpPerTon?: number;
  latestCashGpPerTonCurrency?: string;
  latestFixedPriceMixPct?: number;
  latestGrossMarginPct?: number;
  latestEbitMarginPct?: number;
  latestAdjEbitda?: number;
  latestAdjEbitdaCurrency?: string;
  latestAdjEbitdaMarginPct?: number;
  latestFcf?: number;
  latestFcfCurrency?: string;
  latestFcfConversionPct?: number;
  latestUnbilledCie?: number;
  latestNetCieBie?: number;
  latestNetCieBieCurrency?: string;
  latestNetDebt?: number;
  latestNetDebtCurrency?: string;
  latestNetLeverageX?: number;
}

export interface EpcAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  checks: EpcAuditCheck[];
  schedule: EpcPeriodSchedule[];
  metrics: EpcAuditMetrics;
  warnings: string[];
}

export interface EpcAuditOptions {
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
  if (cell.formula && cell.evaluatedValue !== undefined && cell.evaluatedValue !== null) {
    return cell.evaluatedValue;
  }
  return cell.cachedValue;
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

export function formatEpcMoney(v: number, ccy = "USD"): string {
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
              : ccy === "SEK"
                ? "SEK "
                : ccy === "USD"
                  ? "$"
                  : `${ccy} `;
  if (a >= 1e12) return `${sign}${sym}${(a / 1e12).toFixed(2)}T`;
  if (a >= 1e9) return `${sign}${sym}${(a / 1e9).toFixed(2)}B`;
  if (a >= 1e6) return `${sign}${sym}${(a / 1e6).toFixed(2)}M`;
  if (a >= 1e3) return `${sign}${sym}${(a / 1e3).toFixed(2)}K`;
  return `${sign}${sym}${a.toFixed(2)}`;
}

export function formatEpcTons(v: number): string {
  const sign = v < 0 ? "-" : "";
  const a = Math.abs(v);
  if (a >= 1e9) return `${sign}${(a / 1e9).toFixed(2)}B tons`;
  if (a >= 1e6) return `${sign}${(a / 1e6).toFixed(2)}M tons`;
  if (a >= 1e3) return `${sign}${(a / 1e3).toFixed(1)}K tons`;
  return `${sign}${Math.round(a).toLocaleString("en-US")} tons`;
}

interface ParsedNumResult {
  value?: number;
  hadPercentSign?: boolean;
  hadBps?: boolean;
  hadMultipleX?: boolean;
  hadMonths?: boolean;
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
    let hadMonths = false;
    if (/\s*(?:months?|mos?\.?)$/i.test(s)) {
      hadMonths = true;
      s = s.replace(/\s*(?:months?|mos?\.?)$/i, "").trim();
    }
    s = s.replace(/\s*(?:years?|yrs?\.?|short\s+tons?|metric\s+tonnes?|tonnes?|tons?|\/\s*(?:ton|tonne|mt|st))$/i, "").trim();
    // Strip currency tokens BEFORE inlineScale so "$1.5M USD" or "$21.50/ton USD" parses cleanly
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
    // Gate single-dot 3-digit grouping (`1.500`) & single-comma 3-decimal (`21,450`) cleanly on isEuLocale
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
        return { value: neg ? -n : n, hadPercentSign, hadBps, hadMultipleX, hadMonths, inlineScale, currency: strCcy };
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
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferTonScaleFromText(label: string): number {
  const tonUnit = "(?:\\s*(?:short\\s+tons?|metric\\s+tonnes?|tonnes?|tons?))?";
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:billions?(?:\\s+of)?${tonUnit}|(?:B|bn)${tonUnit})\\s*\\)|\\bin\\s+billions?\\b`, "i").test(label)) return 1e9;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:millions?(?:\\s+of)?${tonUnit}|(?:M|MM|Mn|Mt)${tonUnit})\\s*\\)|\\bin\\s+millions?\\b`, "i").test(label)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:thousands?(?:\\s+of)?${tonUnit}|(?:K|kt|'?000s?)${tonUnit})\\s*\\)|\\bin\\s+thousands?\\b`, "i").test(label)) return 1e3;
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

type EpcKey =
  | "BEG_BACKLOG"
  | "NEW_AWARDS"
  | "BACKLOG_ADJUSTMENTS"
  | "END_BACKLOG"
  | "BOOK_TO_BILL_X"
  | "BACKLOG_COVERAGE_YRS"
  | "AGGREGATES_TONS"
  | "AGGREGATES_ASP"
  | "AGGREGATES_MATERIALS_REV"
  | "ASPHALT_READYMIX_REV"
  | "CASH_GROSS_PROFIT"
  | "CASH_GP_PER_TON"
  | "FIXED_PRICE_REV"
  | "COST_PLUS_REV"
  | "OTHER_REV"
  | "TOTAL_REVENUE"
  | "FIXED_PRICE_MIX_PCT"
  | "COST_OF_SALES"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "SGA_EXPENSE"
  | "SGA_PCT_REV"
  | "DA_EXPENSE"
  | "SBC_EXPENSE"
  | "OTHER_OPEX"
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
  | "UNBILLED_CIE"
  | "OVERBILLED_BIE"
  | "NET_CIE_BIE"
  | "TOTAL_DEBT"
  | "CASH_EQUIV"
  | "NET_DEBT"
  | "NET_LEVERAGE_X";

interface ClassifiedEpcRow {
  key: EpcKey;
  priority: number;
  additive?: boolean;
  isMonthsUnit?: boolean;
}

function classifyEpcRow(rawLabel: string): ClassifiedEpcRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 165) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|delta\s+vs|variance|intercompany|eliminations?)\b/i.test(l)) {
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
  const isGrowthOrChange = /\b(?:growth|change|yoy|qoq)\b/i.test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR),?\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|(?:dollars?|euros?)\s+in\s+(?:trillions?|billions?|millions?|thousands?)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)(?:\s+of\s+(?:short\s+tons?|metric\s+tonnes?|tons?|tonnes?))?|trillions?|billions?|millions?|thousands?|tn|bn|'?000s?|actuals?|exact|unscaled|gaap|non[- ]gaap|%|x|years?|yrs?|months?|mos?|short\s+tons?|metric\s+tonnes?|tons?|tonnes?|mt|kt|\$\/ton|\$\/tonne|€\/ton|€\/tonne|M|MM|Mn|B|T|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();
  const isMemoOrSubItem = /\b(?:of\s+which|including|incl\.?|memo)\b/i.test(lClean);
  const isSegmentOrNonOp =
    /\b(?:segment|division|non[- ]operating|other\s+operating\s+income|noncontrolling|minority|attributable\s+to\s+noncontrolling)\b/i.test(lClean) ||
    /^(?:americas|europe|asia|emea|north\s+america|international)\s+(?:segment\s+)?(?:total\s+)?(?:revenues?|sales|operating\s+income|ebit\b|ebitda\b)/i.test(lClean);

  const hasPerTonUnit = /(?:\$|€|£|CHF|C\$|CAD|USD|EUR|GBP)?\s*\/\s*(?:ton|tonne|mt|st)\b|\bper\s+(?:ton|tonne)\b/i.test(l);
  // 1. Ratios, Margins, Book-to-Bill, Backlog Coverage, $/Ton ASP & Cash GP/Ton
  if (/\b(?:book[- ]to[- ]bill(?:\s+ratio)?)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "BOOK_TO_BILL_X", priority: prio };
  }
  // RT92-09: Reject dollar "Backlog burn" unless qualified by years/months/runway/coverage/visibility
  if (
    /\b(?:backlog\s+(?:coverage|visibility|runway|months|years)|(?:years|months)\s+of\s+backlog)\b/i.test(lClean) &&
    !hasMoneyScaleMarker &&
    !hasPctMarker &&
    !isGrowthOrChange
  ) {
    const isMonthsUnit = /\b(?:months?|mos?\.?)\b/i.test(l);
    return { key: "BACKLOG_COVERAGE_YRS", priority: prio, isMonthsUnit };
  }
  // RT92-02: Test per-ton markers on raw `l` so "Cash gross profit ($/ton)" classifies as CASH_GP_PER_TON, not CASH_GROSS_PROFIT!
  if (
    (
      /\b(?:cash\s+gross\s+profit\s+per\s+(?:ton|tonne)|unit\s+cash\s+gross\s+profit|aggregates?\s+cash\s+gp\s*\/\s*ton)\b/i.test(lClean) ||
      (hasPerTonUnit && /\bcash\s+gross\s+profit\b/i.test(lClean))
    ) &&
    !hasPctMarker &&
    !hasLargeMoneyScaleMarker &&
    !isGrowthOrChange
  ) {
    return { key: "CASH_GP_PER_TON", priority: prio };
  }
  // RT92-02: Support VMC/MLM verbatim "Aggregates freight-adjusted sales price ($/ton)"
  if (
    (
      /\b(?:(?:aggregates?|cement|crushed\s+stone|materials?)\s+(?:average\s+selling\s+price|\basp\b|price\s+per\s+(?:ton|tonne)|freight[- ]adjusted\s+(?:sales\s+)?price)|(?:average\s+selling\s+price|freight[- ]adjusted\s+(?:sales\s+)?price|asp)\s+per\s+(?:ton|tonne))\b/i.test(lClean) ||
      (hasPerTonUnit && /\b(?:aggregates?|cement|crushed\s+stone|freight[- ]adjusted\s+sales\s+price)\b/i.test(lClean))
    ) &&
    !hasPctMarker &&
    !hasLargeMoneyScaleMarker &&
    !isGrowthOrChange
  ) {
    return { key: "AGGREGATES_ASP", priority: prio };
  }
  if (
    (
      /\b(?:(?:fixed[- ]price|lump[- ]sum(?:\s+turnkey)?|lstk)\s+(?:revenue\s+|contract\s+)?(?:mix|share|%))\b/i.test(lClean) ||
      (hasPctMarker && /\b(?:fixed[- ]price|lump[- ]sum(?:\s+turnkey)?|lstk)\b/i.test(lClean))
    ) &&
    !hasMoneyScaleMarker &&
    !isGrowthOrChange
  ) {
    return { key: "FIXED_PRICE_MIX_PCT", priority: prio };
  }
  if (/\b(?:(?:consolidated\s+|total\s+)?gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "GROSS_MARGIN_PCT", priority: prio };
  }
  if (
    (
      /(?:^|[\s(])(?:sg&a\s+(?:%\s+of\s+(?:revenues?|sales)|intensity|as\s+a?\s*%\s+of\s+(?:revenues?|sales)|ratio))(?=$|[\s,;:])/i.test(lClean) ||
      (hasPctMarker && /\bsg&a\b/i.test(lClean))
    ) &&
    !hasMoneyScaleMarker &&
    !isGrowthOrChange
  ) {
    return { key: "SGA_PCT_REV", priority: prio };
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

  // 2. Backlog Rollforward & Aggregates Tonnage Shipments
  if (!hasPctMarker && !isGrowthOrChange) {
    if (/\b(?:beginning|opening|beg\.?)\s+(?:backlog|order\s+book|remaining\s+performance\s+obligations?|\brpo\b)\b/i.test(lClean)) {
      return { key: "BEG_BACKLOG", priority: prio };
    }
    if (/\b(?:new\s+(?:awards?|orders?|bookings?|contract\s+awards?)|order\s+intake|gross\s+bookings?|epc\s+bookings?)\b/i.test(lClean) && !/\b(?:ratio|book[- ]to[- ]bill|margin)\b/i.test(lClean)) {
      return { key: "NEW_AWARDS", priority: prio };
    }
    if (/\b(?:backlog\s+(?:adjustments?|fx|acquisitions?|cancellations?|revisions?|scope\s+changes?)|fx\s+(?:and|&)\s+backlog\s+adjustments?|cancellations?\s+(?:and|&)\s+fx)\b/i.test(lClean)) {
      return { key: "BACKLOG_ADJUSTMENTS", priority: prio, additive: !isTotal };
    }
    // RT92-09: Support bare "Remaining performance obligations" / "RPO" and reject "Total backlog margin" / reserves / burn
    if (
      (
        /^(?:(?:ending|end\.?|total|period[- ]end)\s+)?(?:backlog|order\s+book|remaining\s+performance\s+obligations?|rpo)$/i.test(lClean) ||
        /\b(?:ending|end\.?|total|period[- ]end)\s+(?:backlog|order\s+book|remaining\s+performance\s+obligations?|\brpo\b)\b/i.test(lClean)
      ) &&
      !/\b(?:margin|burn|coverage|visibility|runway|ratio|change|adjustments?|reserve|allowance)\b/i.test(lClean)
    ) {
      return { key: "END_BACKLOG", priority: isTotal ? 3 : prio };
    }
    if (
      /\b(?:(?:aggregates?|crushed\s+stone|cement|materials?)\s+(?:shipments?|volume|tonnage|tons?\s+shipped)|(?:tons?|tonnes?)\s+(?:shipped|sold))\b/i.test(lClean) &&
      !hasMoneyScaleMarker &&
      !/\b(?:revenues?|sales?|price|asp\b|per\s+ton|cost|profit|margin|reserves?)\b/i.test(lClean)
    ) {
      return { key: "AGGREGATES_TONS", priority: prio };
    }
  }

  // 3. ASC 606 Percentage-of-Completion Working Capital: CIE (Contract Assets / Unbilled) & BIE (Contract Liabilities / Overbilled)
  if (!hasPctMarker && !isGrowthOrChange) {
    if (/\b(?:net\s+(?:cie\s*[-/]\s*bie|unbilled\s+(?:and|&|\/)\s+overbilled|contract\s+assets?\s*(?:and|&|\/|-)\s*liabilities?|over\s*\/?\s*under[- ]?billings?))\b/i.test(lClean)) {
      return { key: "NET_CIE_BIE", priority: prio };
    }
    // RT92-09: Reject "Unbilled receivables allowance" / reserves / impairment
    if (/\b(?:costs?\s+(?:and\s+estimated\s+earnings?\s+)?in\s+excess\s+of\s+billings?|unbilled\s+(?:receivables?|revenues?|contract\s+assets?|work)|contract\s+assets?(?:\s*\(cie\))?|\bcie\b)\b/i.test(lClean) && !/\b(?:net\s+cie|change\s+in|ratio|%|allowance|reserve|impairment|provision|write[- ]?off)\b/i.test(lClean)) {
      return { key: "UNBILLED_CIE", priority: prio };
    }
    if (/\b(?:billings?\s+in\s+excess\s+of\s+costs?(?:\s+and\s+estimated\s+earnings?)?|overbilled\s+contract\s+liabilities?|contract\s+liabilities?(?:\s*\(bie\))?|\bbie\b)\b/i.test(lClean) && !/\b(?:net\s+cie|change\s+in|ratio|%|allowance|reserve)\b/i.test(lClean)) {
      return { key: "OVERBILLED_BIE", priority: prio };
    }
  }

  // 4. Cost of Construction / Materials / Revenue (BEFORE Revenue!) — RT92-01: keep "Cost of construction" additive (prio 2) so sibling Cost of services/materials sum cleanly!
  if (
    !isMemoOrSubItem &&
    /\b(?:cost\s+of\s+(?:sales|revenues?|construction|contracts?|services?|materials?|aggregates?|goods\s+sold|operations)|direct\s+(?:contract\s+|construction\s+|project\s+)?costs?|\bcogs\b)\b/i.test(lClean) &&
    !hasPctMarker &&
    !isGrowthOrChange &&
    !/\b(?:in\s+excess\s+of\s+billings|excess\s+of\s+costs)\b/i.test(lClean)
  ) {
    const isTotalCogs = isTotal || /^(?:cost\s+of\s+(?:sales|revenues?|goods\s+sold)|cogs)$/i.test(lClean);
    return { key: "COST_OF_SALES", priority: isNonGaap ? 1 : isTotalCogs ? 3 : 2, additive: !isTotalCogs };
  }

  // 5. Revenue Mix (Fixed-Price/Lump-Sum, Cost-Plus/T&M, Aggregates/Materials, Asphalt/Ready-Mix, Other) & Total Revenue
  const isNonRevGuard =
    /\b(?:cost\s+of|profit|margin|operating\s+income|net\s+income|ebit|ebitda|expense|sg&a|(?:revenue|contract|fixed[- ]price|lump[- ]sum)\s+mix|share|per\s+ton|per\s+tonne|asp\b|backlog|awards?|bookings?|order\s+book|shipments?|tonnage|tons?|deferred|unearned|contract\s+liabilit|contract\s+asset|unbilled|overbilled|cie\b|bie\b|warranty|reserve|accrual|tax\s+credit|amortization|depreciation|impairment|receivable|payable|capex|purchase\s+of|change\s+in)\b/i.test(
      lClean,
    );
  if (!isNonRevGuard && !hasPctMarker && !isGrowthOrChange) {
    if (
      !isSegmentOrNonOp &&
      !isMemoOrSubItem &&
      /\b(?:total\s+(?:consolidated\s+)?(?:net\s+|operating\s+|construction\s+|contract\s+)?(?:revenues?|sales)(?:,\s*net)?|consolidated\s+(?:net\s+|operating\s+)?(?:revenues?|sales)(?:,\s*net)?|^(?:net\s+|operating\s+|contract\s+|construction\s+)?(?:revenues?|sales)(?:,\s*net)?$)\b/i.test(lClean) &&
      !/\b(?:fixed[- ]price|lump[- ]sum|cost[- ]plus|reimbursable|aggregates?|cement|asphalt|ready[- ]mix|concrete|delivery|freight[- ]adjusted|other)\b/i.test(lClean)
    ) {
      return { key: "TOTAL_REVENUE", priority: isNonGaap ? 1 : isConsolidated ? 4 : isTotal ? 3 : prio };
    }
    if (!isMemoOrSubItem && /\b(?:(?:fixed[- ]price|lump[- ]sum(?:\s+turnkey)?|lstk|unit[- ]price)(?:\s+contract)?\s+(?:revenues?|sales)|^(?:fixed[- ]price|lump[- ]sum)\s+(?:revenues?|sales)$)\b/i.test(lClean)) {
      return { key: "FIXED_PRICE_REV", priority: prio, additive: !isTotal };
    }
    if (!isMemoOrSubItem && /\b(?:(?:cost[- ]plus|cost[- ]reimbursable|reimbursable|time\s+(?:and|&)\s+materials?|t&m|engineering\s+(?:and|&)\s+consulting)(?:\s+contract)?\s+(?:revenues?|sales))\b/i.test(lClean)) {
      return { key: "COST_PLUS_REV", priority: prio, additive: !isTotal };
    }
    // RT92-09: Support VMC/MLM verbatim "Aggregates Materials Revenue" & "Freight-adjusted revenues"
    if (!isMemoOrSubItem && /\b(?:(?:aggregates?(?:\s+materials?)?|crushed\s+stone|cement|freight[- ]adjusted(?:\s+aggregates?)?|building\s+materials?)\s+(?:revenues?|sales))\b/i.test(lClean)) {
      return { key: "AGGREGATES_MATERIALS_REV", priority: prio, additive: !isTotal };
    }
    if (!isMemoOrSubItem && /\b(?:(?:asphalt|ready[- ]mix(?:ed)?(?:\s+concrete)?|concrete|paving|calcium)(?:\s+(?:and|&)\s+(?:concrete|paving|ready[- ]mix))?\s+(?:revenues?|sales))\b/i.test(lClean)) {
      return { key: "ASPHALT_READYMIX_REV", priority: prio, additive: !isTotal };
    }
    // RT92-09: Support VMC/MLM verbatim "Delivery revenues" / "Freight and delivery revenues" as OTHER_REV
    if (!isMemoOrSubItem && /\b(?:(?:other\s+(?:operating\s+|construction\s+|materials?\s+|epc\s+|service\s+)?|(?:freight\s+(?:and|&)\s+)?delivery\s+)(?:revenues?|sales))\b/i.test(lClean)) {
      return { key: "OTHER_REV", priority: prio, additive: !isTotal };
    }
  }

  // 6. Cash Gross Profit, Gross Profit, SG&A, D&A, SBC, Other OpEx, EBIT, Adj. EBITDA, FCF, Debt & Cash
  // RT92-02: Guard against per-ton unit markers in raw `l`
  if (!isSegmentOrNonOp && !hasPerTonUnit && /\b(?:(?:aggregates?\s+|total\s+)?cash\s+gross\s+profit)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\bper\s+(?:ton|tonne)\b/i.test(lClean)) {
    return { key: "CASH_GROSS_PROFIT", priority: prio };
  }
  if (
    !isSegmentOrNonOp &&
    (
      /^(?:total\s+|consolidated\s+|adjusted\s+|adj\.?\s+)?gross\s+profit(?:\s*\(loss\))?$/i.test(lClean) ||
      (hasMoneyScaleMarker && /^(?:total\s+|consolidated\s+|adjusted\s+|adj\.?\s+)?gross\s+margin$/i.test(lClean))
    ) &&
    !hasPctMarker &&
    !isGrowthOrChange
  ) {
    const isAdjGp = /\b(?:adjusted|adj\.?|non[- ]gaap)\b/i.test(l);
    return { key: "GROSS_PROFIT", priority: isNonGaap || isAdjGp ? 1 : isTotal ? 3 : prio };
  }
  // RT92-09: Exclude restructuring/litigation/acquisition-related from SG&A so "SG&A restructuring" routes to OTHER_OPEX instead of overwriting G&A!
  if (
    !isMemoOrSubItem &&
    /\b(?:(?:adjusted\s+|adj\.?\s+)?(?:sg&a|selling,?\s+general\s+(?:and|&)\s+administrative|selling\s+(?:and|&)\s+(?:administrative|marketing)|sales\s+(?:and|&)\s+marketing|general\s+(?:and|&)\s+administrative|administrative\s+expenses?)(?:\s+(?:expenses?|costs?))?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !isGrowthOrChange &&
    !/\b(?:ratio|%|restructuring|litigation|acquisition[- ]related)\b/i.test(l)
  ) {
    const isAdj = /\b(?:adjusted|adj\.?|non[- ]gaap)\b/i.test(l);
    const isCombinedSga = /\b(?:sg&a|selling,?\s+general\s+(?:and|&)\s+administrative|selling\s+(?:and|&)\s+administrative)\b/i.test(lClean);
    return { key: "SGA_EXPENSE", priority: isNonGaap || isAdj ? 1 : isCombinedSga || isTotal ? 3 : 2, additive: !isCombinedSga && !isTotal };
  }
  // RT92-09: Include ", accretion" in VMC/MLM/CRH verbatim "Depreciation, depletion, accretion and amortization" as combined DD&A (prio 3 non-additive)!
  if (
    !isMemoOrSubItem &&
    /\b(?:depreciation(?:,?\s+depletion)?(?:,?\s+accretion)?(?:\s+(?:and|&)\s+amortization)?|\bdd&a\b|\bd&a\b|amortization\s+of\s+(?:acquired\s+)?intangible(?:\s+assets?)?s?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !isGrowthOrChange &&
    !/\b(?:accumulated|ebitda)\b/i.test(l)
  ) {
    const isCombinedDa = /\b(?:depreciation(?:,?\s+depletion)?(?:,?\s+accretion)?\s+(?:and|&)\s+amortization|\bdd&a\b|\bd&a\b)\b/i.test(lClean);
    return { key: "DA_EXPENSE", priority: isCombinedDa || isTotal ? 3 : 2, additive: !isCombinedDa && !isTotal };
  }
  if (/\b(?:(?:stock|share)[- ]based\s+compensation|\bsbc\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "SBC_EXPENSE", priority: prio };
  }
  if (
    !isMemoOrSubItem &&
    /\b(?:restructuring(?:\s+(?:costs?|charges?|expenses?))?|litigation(?:\s+(?:charges?|settlements?))?|acquisition[- ]related\s+(?:costs?|expenses?|items?)|other\s+operating\s+(?:expenses?|costs?|charges?))\b/i.test(lClean) &&
    !hasPctMarker &&
    !isGrowthOrChange &&
    !/\b(?:accrual|reserve|liabilit|payable|receivable|cash\s+payments?|balance)\b/i.test(l)
  ) {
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
  // RT92-09: Bare "Capital expenditures" / "Purchases of PP&E" / "CapEx" is total CapEx (prio 3 non-additive), superseding sub-line quarry/maintenance CapEx (prio 2 additive)
  if (!isMemoOrSubItem && /\b(?:capital\s+(?:expenditures?|spending)|purchases\s+of\s+property,?\s+(?:plant\s+)?and\s+equipment|\bcapex\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:intensity|%)\b/i.test(l)) {
    const isTotalCapex = isTotal || /^(?:capital\s+(?:expenditures?|spending)|purchases\s+of\s+property,?\s+(?:plant\s+)?and\s+equipment|capex)$/i.test(lClean);
    return { key: "CAPEX", priority: isNonGaap ? 1 : isTotalCapex ? 3 : 2, additive: !isTotalCapex };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|conversion|yield)\b/i.test(l)) {
    const isAdjFcf = /\b(?:adjusted|adj\.?|non[- ]gaap)\b/i.test(l);
    return { key: "FCF", priority: isNonGaap || isAdjFcf ? 1 : prio };
  }
  if (/\b(?:net\s+debt)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:ebitda|leverage|ratio)\b/i.test(l)) {
    return { key: "NET_DEBT", priority: prio };
  }
  if (
    !isMemoOrSubItem &&
    /\b(?:(?:total|gross)\s+(?:debt|borrowings)|short[- ]term\s+(?:debt|borrowings)|current\s+(?:portion|maturities)\s+of\s+long[- ]term\s+debt|long[- ]term\s+(?:debt|borrowings))\b/i.test(lClean) &&
    !hasPctMarker &&
    !isGrowthOrChange &&
    !/\b(?:ebitda|leverage|service|issuance\s+of|repayment|net\s+debt)\b/i.test(l) &&
    (!/\bnet\b/i.test(l) || /\bnet\s+of\s+(?:unamortized|debt\s+issuance|deferred|discount)/i.test(l))
  ) {
    const isTotalDebt = /\b(?:total|gross)\s+(?:debt|borrowings)\b/i.test(lClean);
    return { key: "TOTAL_DEBT", priority: isNonGaap ? 1 : isTotalDebt ? 3 : 2, additive: !isTotalDebt };
  }
  if (
    /\b(?:cash\s+and\s+cash\s+equivalents?|unrestricted\s+cash|\bcash\b)\b/i.test(lClean) &&
    !hasPctMarker &&
    !isGrowthOrChange &&
    !/\b(?:flow|operating|free|provided|used|paid|restricted|beginning|ending|opening|closing|start\s+of|end\s+of|change\s+in|balance\s+at|taxes?|interest|bonus|dividends?|financing|acquisition|settlement|gross\s+profit)\b/i.test(l)
  ) {
    return { key: "CASH_EQUIV", priority: prio };
  }

  return null;
}

const PCT_KEYS = new Set<EpcKey>([
  "FIXED_PRICE_MIX_PCT",
  "GROSS_MARGIN_PCT",
  "SGA_PCT_REV",
  "EBIT_MARGIN_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "FCF_MARGIN_PCT",
  "FCF_CONVERSION_PCT",
]);
const MONEY_KEYS = new Set<EpcKey>([
  "BEG_BACKLOG",
  "NEW_AWARDS",
  "BACKLOG_ADJUSTMENTS",
  "END_BACKLOG",
  "AGGREGATES_MATERIALS_REV",
  "ASPHALT_READYMIX_REV",
  "CASH_GROSS_PROFIT",
  "FIXED_PRICE_REV",
  "COST_PLUS_REV",
  "OTHER_REV",
  "TOTAL_REVENUE",
  "COST_OF_SALES",
  "GROSS_PROFIT",
  "SGA_EXPENSE",
  "DA_EXPENSE",
  "SBC_EXPENSE",
  "OTHER_OPEX",
  "EBIT",
  "ADJ_EBITDA",
  "ADJ_NET_INCOME",
  "OCF",
  "CAPEX",
  "FCF",
  "UNBILLED_CIE",
  "OVERBILLED_BIE",
  "NET_CIE_BIE",
  "TOTAL_DEBT",
  "CASH_EQUIV",
  "NET_DEBT",
]);
const UNIT_PRICE_KEYS = new Set<EpcKey>(["AGGREGATES_ASP", "CASH_GP_PER_TON"]);
const TON_KEYS = new Set<EpcKey>(["AGGREGATES_TONS"]);
const SIGNATURE_EPC_KEYS = new Set<EpcKey>([
  "BEG_BACKLOG",
  "NEW_AWARDS",
  "END_BACKLOG",
  "BOOK_TO_BILL_X",
  "BACKLOG_COVERAGE_YRS",
  "AGGREGATES_TONS",
  "AGGREGATES_ASP",
  "AGGREGATES_MATERIALS_REV",
  "ASPHALT_READYMIX_REV",
  "CASH_GROSS_PROFIT",
  "CASH_GP_PER_TON",
  "FIXED_PRICE_REV",
  "COST_PLUS_REV",
  "FIXED_PRICE_MIX_PCT",
  "UNBILLED_CIE",
  "OVERBILLED_BIE",
  "NET_CIE_BIE",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedEpcRow;
  sectionMoneyScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonEpcSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  // RT92-10: Expand explicit EPC/Aggregates peers (ACS, Vinci, WSP, Heidelberg, Granite Construction, Tutor Perini, Primoris)
  const hasExplicitBanner =
    /\b(?:jacobs\s+(?:solutions|engineering)|aecom|acm\b|quanta\s+services|pwr\b|emcor\b|fluor\b|flr\b|wsp\s+global|\bwsp\b|atkinsr[eé]alis|vinci\s+(?:sa|construction|energies)|vinci\b|\bacs\b|actividades\s+de\s+construcci[oó]n|ferrovial|balfour\s+beatty|skanska|bouygues|strabag|kbr\b|mastec|comfort\s+systems|granite\s+construction|tutor\s+perini|primoris|vulcan\s+materials|vmc\b|martin\s+marietta|mlm\b|crh\s+plc|\bcrh\b|eagle\s+materials|summit\s+materials|knife\s+river|cemex|holcim|heidelberg(?:\s+materials)?|buzzi\b|epc\s+(?:infrastructure|contract|model|audit)|heavy\s+civil|specialty\s+construction|construction\s+materials|aggregates?\s+(?:model|audit|quarry))\b/i.test(
      combined,
    );
  const sigKeys = new Set(rows.map((r) => r.classified.key).filter((k) => SIGNATURE_EPC_KEYS.has(k)));
  const hasStrongSignature =
    sigKeys.size >= 2 ||
    sigKeys.has("AGGREGATES_TONS") ||
    sigKeys.has("AGGREGATES_ASP") ||
    sigKeys.has("CASH_GP_PER_TON") ||
    sigKeys.has("UNBILLED_CIE") ||
    sigKeys.has("OVERBILLED_BIE") ||
    sigKeys.has("FIXED_PRICE_REV");
  // RT92-10: Remove "performance bonds" false positive (EPC surety bonds!), gate "capacity factor" on !hasExplicitBanner, and exclude Mining/Oilfield/Machinery/Homebuilders/SaaS/Consulting/Aerospace
  const isStrictOtherSector =
    /\b(?:lockheed\s+martin|raytheon|\brtx\b|northrop\s+grumman|general\s+dynamics|l3harris|huntington\s+ingalls|boeing\b|airbus\b|bae\s+systems|thales\b|leonardo\b|funded\s+backlog|unfunded\s+backlog|munitions|fighter\s+jet|f-35|defense\s+contract|aerospace\s+and\s+defense|commercial\s+aerospace|intuitive\s+surgical|da\s+vinci|stryker|medtronic|boston\s+scientific|edwards\s+lifesciences|dexcom|installed\s+base|procedures?\s+performed|revpar\b|hotel\s+adr\b|available\s+room|\bffo\b|\baffo\b|same[- ]store\s+noi|homes?\s+delivered|home\s+closings?|optioned\s+lots?|d\.?\s*r\.?\s*horton|lennar|pultegroup|toll\s+brothers|nvr\b|containerboard|mill\s+operating\s+rate|occ\s+fiber|basic\s+lease\s+rents?|flight\s+equipment|prasm\b|rasm\b|casm\b|carloads?\b|time\s+charter\s+equivalent|\btce\b|cet1\b|basel\s*iii|1940\s+act|pik\s+interest|\bcafd\b|\bbess\b|bioreactor|gross[- ]to[- ]net|\bgtn\b|rnpv\b|patent\s+cliff|clinical\s+trial\s+backlog|pue\b|critical\s+it\s+load|crack\s+spread|proved\s+reserves|(?:wireless|mobile|postpaid|prepaid|telecom|broadband)\s+arpu\b|lvmh|herm[eè]s|richemont|kering|lululemon|nike\b|mcdonald'?s|starbucks|chipotle|domino'?s|systemwide\s+sales|average\s+unit\s+volume|\bauv\b|walmart|costco|kroger|cvs\s+health|walgreens|couche[- ]tard|prescriptions?\s+filled|fuel\s+gallons?\s+sold|autonation|lithia|penske|carmax|carvana|autozone|floor\s*plan\s+interest|new\s+vehicle\s+gpu|magic\s+number|cac\s+payback|annual\s+subscription\s+value|\basv\b|rated\s+debt\s+issuance|index[- ]linked\s+etf\s+aum|rate\s+per\s+contract|\brpc\b|clearing\s+(?:and|&)\s+transaction|average\s+daily\s+volume|guaranty\s+fund|hospital\s+admissions|licensed\s+beds|medical\s+loss\s+ratio|\bmlr\b|lithography|semiconductor|wafer\s+fab|wafer|freeport|newmont|barrick|rio\s+tinto|bhp\b|glencore|mining\s+corp|copper\s+mining|gold\s+mining|\baisc\b|oilfield\s+services?|schlumberger|\bslb\b|halliburton|baker\s+hughes|rig\s+count|drilling\s+rigs?|ge\s+vernova|siemens\s+energy|gas\s+turbines?|caterpillar|john\s+deere|accenture|cognizant|infosys|capgemini|it\s+consulting|cloud\s*soft|saas\s+platform)\b/i.test(
      allDataText,
    );
  const isAdjacentOtherSector =
    !hasExplicitBanner &&
    /\b(?:capacity\s+factor|tvpi\b|moic\b|\barr\b|\bmrr\b|\bnrr\b|\bgrr\b|saas\b|cloud\s+software|homebuilder|community\s+count|cancellation\s+rate|landfill|tipping\s+fee|billable\s+hours|consultant\s+utilization|consulting\b|turbines?\b|mining\b|oilfield\b)\b/i.test(
      allDataText,
    );
  // RT92-10: Reject pure RPO + Bookings sheets with no explicit EPC/Aggregates banner or construction/materials keys (prevents SaaS RPO false positives)
  const onlyRpoAndBookings =
    !hasExplicitBanner &&
    !sigKeys.has("AGGREGATES_TONS") &&
    !sigKeys.has("AGGREGATES_ASP") &&
    !sigKeys.has("AGGREGATES_MATERIALS_REV") &&
    !sigKeys.has("ASPHALT_READYMIX_REV") &&
    !sigKeys.has("CASH_GP_PER_TON") &&
    !sigKeys.has("FIXED_PRICE_REV") &&
    !sigKeys.has("COST_PLUS_REV") &&
    !sigKeys.has("UNBILLED_CIE") &&
    !sigKeys.has("OVERBILLED_BIE") &&
    /\b(?:remaining\s+performance\s+obligations?|\brpo\b)\b/i.test(allDataText) &&
    !/\b(?:backlog|construction|engineering|infrastructure|epc\b|aggregates?)\b/i.test(allDataText);
  if (isStrictOtherSector || isAdjacentOtherSector || onlyRpoAndBookings) return true;
  if (!hasExplicitBanner && !hasStrongSignature) return true;
  return false;
}

export function runEpcConstructionAggregatesAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: EpcAuditOptions,
): EpcAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: EpcAuditCheck[] = [];
  const schedule: EpcPeriodSchedule[] = [];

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
      warnings: ["Upload an Excel workbook (.xlsx) with an Engineering/EPC Infrastructure, Specialty Construction or Materials Aggregates schedule."],
    };
  }

  let checkCounter = 0;

  for (const sheet of input.xlsxModel.sheets) {
    if (sheet.hidden || sheet.name.startsWith("_Crossfoot")) continue;
    const maxRow = Math.min(sheet.rowCount, 400);
    const maxCol = Math.min(sheet.colCount, 40);

    let bannerText = "";
    for (let r = 1; r <= Math.min(maxRow, 10); r++) {
      for (let c = 1; c <= Math.min(maxCol, 10); c++) {
        const s = getRowString(sheet, r, c);
        if (s) bannerText += " " + s;
      }
    }
    const bannerMoneyScale = inferMoneyScaleFromText(bannerText) ?? 1;
    const bannerCcy = userCcy ?? inferCurrencyFromText(bannerText);

    // Detect period header row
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

    // Detect label column
    let labelCol = 1;
    let bestLabelHits = -1;
    const firstPeriodCol = Math.min(...bestPeriodCols.map((p) => p.col));
    for (let c = 1; c < firstPeriodCol && c <= 5; c++) {
      let hits = 0;
      for (let r = headerRow + 1; r <= maxRow; r++) {
        const s = getRowString(sheet, r, c);
        if (s && classifyEpcRow(s)) hits++;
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
      const classified = classifyEpcRow(rawLbl);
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
    if (isNonEpcSheet(sheet.name, bannerText, extractedRows, numericDataLabels)) continue;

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
    const sheetHeaderText = `${sheet.name} ${bannerText} ${numericDataLabels}`;
    const isHeavyMaterialsPeer =
      /\b(?:vulcan\s+materials|vmc\b|martin\s+marietta|mlm\b|crh\s+plc|\bcrh\b|eagle\s+materials|summit\s+materials|knife\s+river|cemex|holcim|heidelberg\s+materials|buzzi\b|aggregates?\s+shipments?|crushed\s+stone|cash\s+gross\s+profit\s+per\s+ton)\b/i.test(
        sheetHeaderText,
      );

    const keyUsesWholePct = new Map<EpcKey, boolean>();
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
    const prevSeriesEndBacklog = new Map<string, { value: number; ccy: string; period: string; pInfo: PeriodKindInfo; ref: EpcCellRef }>();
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
        ref: EpcCellRef;
        extraRefs?: EpcCellRef[];
        priority: number;
        scale: number;
        ccy: string;
        additive?: boolean;
        isMonthsUnit?: boolean;
      }

      const vals = new Map<EpcKey, ValEntry>();
      const errKeys = new Map<EpcKey, { code: string; ref: EpcCellRef; priority: number }>();
      const additiveCcyMismatches: Array<{ key: EpcKey; refs: EpcCellRef[]; ccys: Set<string> }> = [];
      const additiveSignConflicts = new Map<EpcKey, EpcCellRef[]>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: EpcCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const ec = cellErrorCode(cell);
        if (ec) {
          const prevErr = errKeys.get(er.classified.key);
          if (!prevErr || er.classified.priority > prevErr.priority) {
            errKeys.set(er.classified.key, { code: ec, ref, priority: er.classified.priority });
          }
          continue;
        }
        const key = er.classified.key;
        // RT92-11: Preserve EU locale formatting (1.250 tons, 21,450 ASP, 1,150 BtB) on TON_KEYS, UNIT_PRICE_KEYS & multiples
        const useEuForKey = isEuLocale && !PCT_KEYS.has(key);
        const parsed = parseNumericWithCurrency(cell, useEuForKey);
        if (parsed.value === undefined) continue;

        let v = parsed.value;
        let usedScale = 1;

        if (PCT_KEYS.has(key)) {
          if (parsed.hadBps || /\bbps\b/i.test(er.label)) v = v / 10000;
          else if (parsed.hadPercentSign) v = v / 100;
          else if (!parsed.hadMultipleX && !cellHasRealPercentFmt(cell) && keyUsesWholePct.get(key)) v = v / 100;
        } else if (UNIT_PRICE_KEYS.has(key)) {
          if (parsed.inlineScale !== undefined) {
            usedScale = parsed.inlineScale;
            v = v * usedScale;
          } else {
            const rowScale = inferMoneyScaleFromText(er.label);
            if (rowScale !== undefined && rowScale <= 1e3) {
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
        } else if (TON_KEYS.has(key)) {
          usedScale = parsed.inlineScale !== undefined ? parsed.inlineScale : inferTonScaleFromText(er.label);
          v = v * usedScale;
        }

        const isMonthsUnit = er.classified.isMonthsUnit || parsed.hadMonths;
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
            isMonthsUnit,
          });
        } else if (er.classified.additive && existing.additive && er.classified.priority === existing.priority) {
          if (existing.ccy === resolvedCcy) {
            // RT92-07: Guard mixed sign conventions across additive CAPEX, COST_OF_SALES, SGA_EXPENSE, DA_EXPENSE & TOTAL_DEBT
            if (
              (key === "CAPEX" || key === "COST_OF_SALES" || key === "SGA_EXPENSE" || key === "DA_EXPENSE" || key === "TOTAL_DEBT") &&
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
          .filter(([k]) => MONEY_KEYS.has(k) || UNIT_PRICE_KEYS.has(k))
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
        unit: EpcCheckUnit,
        status: EpcCheckStatus,
        detail: string,
        refs: EpcCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        if (status === "FAIL") periodFailedKeys.add(accountKey);
        checkCounter++;
        checks.push({
          id: `EPC-${checkCounter}`,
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

      const entryRefs = (e: ValEntry | undefined): EpcCellRef[] => (e ? [e.ref, ...(e.extraRefs ?? [])] : []);
      const additiveMismatchKeys = new Set(additiveCcyMismatches.map((m) => m.key));
      for (const mm of additiveCcyMismatches) {
        pushCheck(
          "EPC_CURRENCY_MISMATCH",
          `Mixed Currency Across Additive ${mm.key.replace(/_/g, " ")} Rows (${pc.label})`,
          "Single currency",
          [...mm.ccys].join(" vs "),
          "CURRENCY",
          "FAIL",
          `Additive rows for ${mm.key} mix currencies (${[...mm.ccys].join(", ")}) — cannot sum across currencies without FX conversion.`,
          mm.refs,
        );
      }

      for (const [k, err] of errKeys) {
        const existing = vals.get(k);
        if (!existing || err.priority >= existing.priority) {
          pushCheck(
            `EPC_FORMULA_ERR_${k}`,
            `Formula Error in ${err.ref.label} (${pc.label})`,
            "Valid numeric value",
            err.code,
            PCT_KEYS.has(k) ? "PERCENT" : TON_KEYS.has(k) ? "TONS" : "CURRENCY",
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
      const hasCurrencyMismatch = (label: string, unit: EpcCheckUnit, entries: Array<ValEntry | undefined>): boolean => {
        const valid = entries.filter((e): e is ValEntry => Boolean(e));
        const ccys = new Set(valid.map((e) => e.ccy));
        if (ccys.size > 1) {
          pushCheck(
            "EPC_CURRENCY_MISMATCH",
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

      const begBlE = vals.get("BEG_BACKLOG");
      const awardsE = vals.get("NEW_AWARDS");
      const blAdjE = vals.get("BACKLOG_ADJUSTMENTS");
      const endBlE = vals.get("END_BACKLOG");
      const btbE = vals.get("BOOK_TO_BILL_X");
      const blCovE = vals.get("BACKLOG_COVERAGE_YRS");
      const tonsE = vals.get("AGGREGATES_TONS");
      const aspE = vals.get("AGGREGATES_ASP");
      const matRevE = vals.get("AGGREGATES_MATERIALS_REV");
      const asphRevE = vals.get("ASPHALT_READYMIX_REV");
      const cashGpE = vals.get("CASH_GROSS_PROFIT");
      const cashGpTonE = vals.get("CASH_GP_PER_TON");
      const fpRevE = vals.get("FIXED_PRICE_REV");
      const cpRevE = vals.get("COST_PLUS_REV");
      const othRevE = vals.get("OTHER_REV");
      const totRevE = vals.get("TOTAL_REVENUE");
      const fpMixE = vals.get("FIXED_PRICE_MIX_PCT");
      const cosE = vals.get("COST_OF_SALES");
      const gpE = vals.get("GROSS_PROFIT");
      const gmE = vals.get("GROSS_MARGIN_PCT");
      const sgaE = vals.get("SGA_EXPENSE");
      const sgaPctE = vals.get("SGA_PCT_REV");
      const daE = vals.get("DA_EXPENSE");
      const sbcE = vals.get("SBC_EXPENSE");
      const otherOpexE = vals.get("OTHER_OPEX");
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
      const cieE = vals.get("UNBILLED_CIE");
      const bieE = vals.get("OVERBILLED_BIE");
      const netCieBieE = vals.get("NET_CIE_BIE");
      const debtE = vals.get("TOTAL_DEBT");
      const cashE = vals.get("CASH_EQUIV");
      const netDebtE = vals.get("NET_DEBT");
      const netLevE = vals.get("NET_LEVERAGE_X");

      // Domain Guards
      let blInv = false;
      if (endBlE && endBlE.value < 0) {
        blInv = true;
        pushCheck("EPC_BACKLOG_DOMAIN_ERR", `Negative Ending Backlog (${pc.label})`, ">= 0", endBlE.value, "CURRENCY", "FAIL", `Ending Backlog (${formatEpcMoney(endBlE.value, endBlE.ccy)}) cannot be negative.`, [endBlE.ref], undefined, endBlE.ccy);
      }
      if (begBlE && begBlE.value < 0) {
        blInv = true;
        pushCheck("EPC_BACKLOG_DOMAIN_ERR", `Negative Beginning Backlog (${pc.label})`, ">= 0", begBlE.value, "CURRENCY", "FAIL", `Beginning Backlog (${formatEpcMoney(begBlE.value, begBlE.ccy)}) cannot be negative.`, [begBlE.ref], undefined, begBlE.ccy);
      }
      let tonsInv = false;
      if (tonsE && tonsE.value <= 0) {
        tonsInv = true;
        pushCheck("EPC_TONS_DOMAIN_ERR", `Non-Positive Aggregates Shipments (${pc.label})`, "> 0 tons", tonsE.value, "TONS", "FAIL", `Aggregates Shipments (${formatEpcTons(tonsE.value)}) must be strictly positive.`, [tonsE.ref]);
      }
      let aspInv = false;
      if (aspE && aspE.value <= 0) {
        aspInv = true;
        pushCheck("EPC_ASP_DOMAIN_ERR", `Non-Positive Aggregates ASP (${pc.label})`, "> 0", aspE.value, "CURRENCY", "FAIL", `Aggregates ASP (${formatEpcMoney(aspE.value, aspE.ccy)}/ton) must be positive.`, [aspE.ref], undefined, aspE.ccy);
      }
      let totRevInv = false;
      if (totRevE && totRevE.value <= 0) {
        totRevInv = true;
        pushCheck("EPC_REV_DOMAIN_ERR", `Non-Positive Total Revenue (${pc.label})`, "> 0", totRevE.value, "CURRENCY", "FAIL", `Total Revenue (${formatEpcMoney(totRevE.value, totRevE.ccy)}) must be strictly positive.`, [totRevE.ref], undefined, totRevE.ccy);
      }
      let gmInv = false;
      if (gmE && (gmE.value > 1 || gmE.value < -1)) {
        gmInv = true;
        pushCheck("EPC_GM_DOMAIN_ERR", `Gross Margin Out of Domain (${pc.label})`, "[-100%, 100%]", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(2)}%) is outside [-100%, 100%].`, [gmE.ref]);
      }
      let debtInv = false;
      if (debtE && debtE.value < 0) {
        debtInv = true;
        pushCheck("EPC_DEBT_DOMAIN_ERR", `Negative Total Debt (${pc.label})`, ">= 0", debtE.value, "CURRENCY", "FAIL", `Total Debt (${formatEpcMoney(debtE.value, debtE.ccy)}) cannot be negative.`, entryRefs(debtE), undefined, debtE.ccy);
      }
      let cashInv = false;
      if (cashE && cashE.value < 0) {
        cashInv = true;
        pushCheck("EPC_CASH_DOMAIN_ERR", `Negative Cash & Equivalents (${pc.label})`, ">= 0", cashE.value, "CURRENCY", "FAIL", `Cash (${formatEpcMoney(cashE.value, cashE.ccy)}) cannot be negative.`, [cashE.ref], undefined, cashE.ccy);
      }

      const isAmbiguousYtd = pInfo.kind === "YTD" && pInfo.months === 0;
      const annFactors: number[] =
        pInfo.months > 0 && pInfo.months < 12
          ? [12 / pInfo.months]
          : pInfo.weeks === 53
            ? [1, 52 / 53]
            : [1];

      // 1. Backlog Rollforward & Carryforward
      const seriesKey = pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H" ? `${pInfo.kind}` : "";
      const prevEndBl = seriesKey ? prevSeriesEndBacklog.get(seriesKey) : undefined;
      if (!blInv && begBlE && prevEndBl && isConsecutivePeriod(prevEndBl.pInfo, pInfo)) {
        // RT92-12: Emit EPC_CURRENCY_MISMATCH if prior Ending Backlog & current Beginning Backlog have different currencies
        if (begBlE.ccy !== prevEndBl.ccy) {
          pushCheck(
            "EPC_CURRENCY_MISMATCH",
            `Currency Mismatch in Backlog Carryforward (${prevEndBl.period} → ${pc.label})`,
            "Single currency",
            `${prevEndBl.ccy} vs ${begBlE.ccy}`,
            "CURRENCY",
            "FAIL",
            `Prior Ending Backlog (${prevEndBl.ccy}) and Current Beginning Backlog (${begBlE.ccy}) mix currencies — cannot reconcile carryforward without FX conversion.`,
            [prevEndBl.ref, begBlE.ref],
          );
        } else {
          const diff = begBlE.value - prevEndBl.value;
          const tol = localMoneyTol(begBlE);
          pushCheck(
            "EPC_BACKLOG_CARRYFORWARD",
            `Backlog Carryforward (${prevEndBl.period} Ending → ${pc.label} Beginning)`,
            prevEndBl.value,
            begBlE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Prior Ending Backlog (${formatEpcMoney(prevEndBl.value, begBlE.ccy)}) vs Current Beginning Backlog (${formatEpcMoney(begBlE.value, begBlE.ccy)}).`,
            [prevEndBl.ref, begBlE.ref],
            diff,
            begBlE.ccy,
          );
        }
      }
      if (!blInv && begBlE && awardsE && totRevE && !totRevInv && endBlE && !additiveMismatchKeys.has("BACKLOG_ADJUSTMENTS")) {
        const blEntries = [begBlE, awardsE, ...(blAdjE ? [blAdjE] : []), totRevE, endBlE];
        if (!hasCurrencyMismatch("Backlog Rollforward", "CURRENCY", blEntries)) {
          const adjVal = blAdjE ? blAdjE.value : 0;
          const expEnd = begBlE.value + awardsE.value - totRevE.value + adjVal;
          const diff = endBlE.value - expEnd;
          const tol = localMoneyTol(...blEntries);
          pushCheck(
            "EPC_BACKLOG_ROLLFORWARD",
            `Backlog Rollforward Proof (Beg + New Awards − Revenue${blAdjE ? " ± Adj/FX" : ""}) (${pc.label})`,
            expEnd,
            endBlE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Beg (${formatEpcMoney(begBlE.value, endBlE.ccy)}) + Awards (${formatEpcMoney(awardsE.value, endBlE.ccy)}) − Rev (${formatEpcMoney(totRevE.value, endBlE.ccy)})${blAdjE ? ` + Adj (${formatEpcMoney(adjVal, endBlE.ccy)})` : ""} = ${formatEpcMoney(expEnd, endBlE.ccy)} vs Ending Backlog ${formatEpcMoney(endBlE.value, endBlE.ccy)}.`,
            blEntries.flatMap((e) => entryRefs(e)),
            diff,
            endBlE.ccy,
          );
        }
      }
      if (!blInv && seriesKey && endBlE) {
        prevSeriesEndBacklog.set(seriesKey, { value: endBlE.value, ccy: endBlE.ccy, period: pc.label, pInfo, ref: endBlE.ref });
      }

      // 2. Book-to-Bill & Backlog Coverage
      if (awardsE && totRevE && !totRevInv && btbE) {
        if (!hasCurrencyMismatch("Book-to-Bill Ratio", "MULTIPLE", [awardsE, totRevE])) {
          const expBtb = awardsE.value / totRevE.value;
          const diff = btbE.value - expBtb;
          pushCheck(
            "EPC_BOOK_TO_BILL_PROOF",
            `Book-to-Bill Ratio Proof (New Awards ÷ Revenue) (${pc.label})`,
            expBtb,
            btbE.value,
            "MULTIPLE",
            Math.abs(diff) <= Math.max(0.015, 0.01 * Math.abs(expBtb)) ? "PASS" : "FAIL",
            `New Awards (${formatEpcMoney(awardsE.value, totRevE.ccy)}) / Revenue (${formatEpcMoney(totRevE.value, totRevE.ccy)}) = ${expBtb.toFixed(2)}x vs reported ${btbE.value.toFixed(2)}x.`,
            [awardsE.ref, totRevE.ref, btbE.ref],
            diff,
          );
        }
      }
      if (!isAmbiguousYtd && !blInv && endBlE && totRevE && !totRevInv && blCovE) {
        if (!hasCurrencyMismatch("Backlog Coverage", blCovE.isMonthsUnit ? "MONTHS" : "YEARS", [endBlE, totRevE])) {
          const isMonths = Boolean(blCovE.isMonthsUnit);
          const cands = annFactors.map((af) => ({
            exp: (endBlE.value / (totRevE.value * af)) * (isMonths ? 12 : 1),
          }));
          let best = cands[0]!;
          for (const c of cands) if (Math.abs(blCovE.value - c.exp) < Math.abs(blCovE.value - best.exp)) best = c;
          const diff = blCovE.value - best.exp;
          const tol = isMonths ? Math.max(0.25, 0.015 * Math.abs(best.exp)) : Math.max(0.03, 0.015 * Math.abs(best.exp));
          pushCheck(
            "EPC_BACKLOG_COVERAGE_PROOF",
            `Backlog Coverage Proof (Ending Backlog ÷ Annualized Revenue) (${pc.label})`,
            best.exp,
            blCovE.value,
            isMonths ? "MONTHS" : "YEARS",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Ending Backlog / Annualized Revenue = ${best.exp.toFixed(2)} ${isMonths ? "months" : "years"} vs reported ${blCovE.value.toFixed(2)} ${isMonths ? "months" : "years"}.`,
            [endBlE.ref, totRevE.ref, blCovE.ref],
            diff,
          );
        }
      }

      // 3. Heavy Materials Aggregates Volume × $/Ton ASP & Cash GP/Ton Proofs
      if (!tonsInv && !aspInv && tonsE && aspE && matRevE && !additiveMismatchKeys.has("AGGREGATES_MATERIALS_REV")) {
        if (!hasCurrencyMismatch("Aggregates Revenue", "CURRENCY", [aspE, matRevE])) {
          const expMatRev = tonsE.value * aspE.value;
          const diff = matRevE.value - expMatRev;
          const tol = Math.max(localMoneyTol(matRevE), 0.005 * Math.abs(expMatRev));
          pushCheck(
            "EPC_MATERIALS_REV_PROOF",
            `Aggregates Revenue Proof (Tons Shipped × $/Ton ASP) (${pc.label})`,
            expMatRev,
            matRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${formatEpcTons(tonsE.value)} × ${formatEpcMoney(aspE.value, matRevE.ccy)}/ton = ${formatEpcMoney(expMatRev, matRevE.ccy)} vs Materials Revenue ${formatEpcMoney(matRevE.value, matRevE.ccy)}.`,
            [tonsE.ref, aspE.ref, ...entryRefs(matRevE)],
            diff,
            matRevE.ccy,
          );
        }
      }
      if (!tonsInv && tonsE && cashGpTonE && (cashGpE || (gpE && daE && !additiveMismatchKeys.has("DA_EXPENSE")))) {
        const cashGpBaseEntries = cashGpE ? [cashGpE, cashGpTonE] : [gpE!, daE!, cashGpTonE];
        if (!hasCurrencyMismatch("Cash Gross Profit per Ton", "CURRENCY", cashGpBaseEntries)) {
          const cands: Array<{ exp: number; refs: EpcCellRef[] }> = [];
          if (cashGpE) cands.push({ exp: cashGpE.value / tonsE.value, refs: [cashGpE.ref, tonsE.ref] });
          if (gpE && daE && !additiveMismatchKeys.has("DA_EXPENSE") && gpE.ccy === daE.ccy) {
            cands.push({ exp: (gpE.value + expenseOutflow(daE)) / tonsE.value, refs: [gpE.ref, ...entryRefs(daE), tonsE.ref] });
          }
          let best = cands[0]!;
          for (const c of cands) if (Math.abs(cashGpTonE.value - c.exp) < Math.abs(cashGpTonE.value - best.exp)) best = c;
          const diff = cashGpTonE.value - best.exp;
          const tol = Math.max(0.1, 0.01 * Math.abs(best.exp));
          pushCheck(
            "EPC_CASH_GP_PER_TON_PROOF",
            `Cash Gross Profit per Ton Proof (Cash GP ÷ Tons Shipped) (${pc.label})`,
            best.exp,
            cashGpTonE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Cash GP / ${formatEpcTons(tonsE.value)} = ${formatEpcMoney(best.exp, cashGpTonE.ccy)}/ton vs reported ${formatEpcMoney(cashGpTonE.value, cashGpTonE.ccy)}/ton.`,
            [...best.refs, cashGpTonE.ref],
            diff,
            cashGpTonE.ccy,
          );
        }
      }

      // 4. Revenue Mix Bridge & Fixed-Price (Lump-Sum) Exposure %
      const hasAdditiveRevMismatch =
        additiveMismatchKeys.has("FIXED_PRICE_REV") ||
        additiveMismatchKeys.has("COST_PLUS_REV") ||
        additiveMismatchKeys.has("AGGREGATES_MATERIALS_REV") ||
        additiveMismatchKeys.has("ASPHALT_READYMIX_REV") ||
        additiveMismatchKeys.has("OTHER_REV");
      const revParts = [fpRevE, cpRevE, matRevE, asphRevE, othRevE].filter((x): x is ValEntry => Boolean(x));
      if (totRevE && !totRevInv && revParts.length >= 2 && !hasAdditiveRevMismatch) {
        if (!hasCurrencyMismatch("EPC / Materials Revenue Mix", "CURRENCY", [...revParts, totRevE])) {
          const expRev = revParts.reduce((s, e) => s + e.value, 0);
          const diff = totRevE.value - expRev;
          const tol = localMoneyTol(...revParts, totRevE);
          pushCheck(
            "EPC_REV_MIX_PROOF",
            `Revenue Mix Bridge Proof (${revParts.length} Streams = Total Revenue) (${pc.label})`,
            expRev,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of revenue streams = ${formatEpcMoney(expRev, totRevE.ccy)} vs Total Revenue ${formatEpcMoney(totRevE.value, totRevE.ccy)}.`,
            [...revParts.flatMap((e) => entryRefs(e)), totRevE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (fpRevE && !additiveMismatchKeys.has("FIXED_PRICE_REV") && totRevE && !totRevInv && fpMixE) {
        if (!hasCurrencyMismatch("Fixed-Price Mix %", "PERCENT", [fpRevE, totRevE])) {
          const expFpMix = fpRevE.value / totRevE.value;
          const diff = fpMixE.value - expFpMix;
          pushCheck(
            "EPC_FIXED_PRICE_MIX_PROOF",
            `Fixed-Price / Lump-Sum Mix Proof (Fixed-Price ÷ Total Revenue) (${pc.label})`,
            expFpMix,
            fpMixE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Fixed-Price Revenue / Total Revenue = ${(expFpMix * 100).toFixed(2)}% vs reported ${(fpMixE.value * 100).toFixed(2)}%.`,
            [...entryRefs(fpRevE), totRevE.ref, fpMixE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 5. Gross Profit, Gross Margin, SG&A %, EBIT, Adj. EBITDA Bridges
      // RT92-07: Emit explicit sign-conflict FAIL checks and guard proofs for additive COGS, SG&A, DD&A & Total Debt
      const cosSignConflictRefs = additiveSignConflicts.get("COST_OF_SALES");
      const sgaSignConflictRefs = additiveSignConflicts.get("SGA_EXPENSE");
      const daSignConflictRefs = additiveSignConflicts.get("DA_EXPENSE");
      const debtSignConflictRefs = additiveSignConflicts.get("TOTAL_DEBT");
      if (cosSignConflictRefs) {
        pushCheck("EPC_COGS_SIGN_ERR", `Mixed Sign Convention Across Additive Cost of Sales Rows (${pc.label})`, "Consistent COGS signs", cosE!.value, "CURRENCY", "FAIL", "Additive Cost of Sales rows contain both positive and negative values — standardize signs.", cosSignConflictRefs, undefined, cosE!.ccy);
      }
      if (sgaSignConflictRefs) {
        pushCheck("EPC_SGA_SIGN_ERR", `Mixed Sign Convention Across Additive SG&A Rows (${pc.label})`, "Consistent SG&A signs", sgaE!.value, "CURRENCY", "FAIL", "Additive SG&A rows contain both positive and negative values — standardize signs.", sgaSignConflictRefs, undefined, sgaE!.ccy);
      }
      if (daSignConflictRefs) {
        pushCheck("EPC_DA_SIGN_ERR", `Mixed Sign Convention Across Additive DD&A Rows (${pc.label})`, "Consistent DD&A signs", daE!.value, "CURRENCY", "FAIL", "Additive DD&A rows contain both positive and negative values — standardize signs.", daSignConflictRefs, undefined, daE!.ccy);
      }
      if (debtSignConflictRefs) {
        pushCheck("EPC_DEBT_SIGN_ERR", `Mixed Sign Convention Across Additive Debt Rows (${pc.label})`, "Consistent Debt signs", debtE!.value, "CURRENCY", "FAIL", "Additive Debt rows contain both positive and negative values — standardize signs.", debtSignConflictRefs, undefined, debtE!.ccy);
      }
      const hasCosMismatch = additiveMismatchKeys.has("COST_OF_SALES") || Boolean(cosSignConflictRefs);
      const hasSgaMismatch = additiveMismatchKeys.has("SGA_EXPENSE") || Boolean(sgaSignConflictRefs);
      const hasDaMismatch = additiveMismatchKeys.has("DA_EXPENSE") || Boolean(daSignConflictRefs);
      const hasDebtMismatch = additiveMismatchKeys.has("TOTAL_DEBT") || Boolean(debtSignConflictRefs);
      if (totRevE && !totRevInv && cosE && !hasCosMismatch && gpE) {
        if (!hasCurrencyMismatch("Gross Profit Bridge", "CURRENCY", [totRevE, cosE, gpE])) {
          const effCos = expenseOutflow(cosE);
          const expGp = totRevE.value - effCos;
          const diff = gpE.value - expGp;
          const tol = localMoneyTol(totRevE, cosE, gpE);
          pushCheck(
            "EPC_GROSS_PROFIT_PROOF",
            `Gross Profit Bridge Proof (Total Revenue − Cost of Sales) (${pc.label})`,
            expGp,
            gpE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Revenue (${formatEpcMoney(totRevE.value, gpE.ccy)}) − Cost of Sales (${formatEpcMoney(effCos, gpE.ccy)}) = ${formatEpcMoney(expGp, gpE.ccy)} vs Gross Profit ${formatEpcMoney(gpE.value, gpE.ccy)}.`,
            [totRevE.ref, ...entryRefs(cosE), gpE.ref],
            diff,
            gpE.ccy,
          );
        }
      }
      const effGpVal = gpE ? gpE.value : totRevE && cosE && !hasCosMismatch && totRevE.ccy === cosE.ccy ? totRevE.value - expenseOutflow(cosE) : undefined;
      if (totRevE && !totRevInv && gmE && !gmInv && (gpE || (cosE && !hasCosMismatch))) {
        const gmEntries = [totRevE, ...(gpE ? [gpE] : [cosE!])];
        if (!hasCurrencyMismatch("Gross Margin", "PERCENT", gmEntries)) {
          const expGm = effGpVal! / totRevE.value;
          const diff = gmE.value - expGm;
          pushCheck(
            "EPC_GROSS_MARGIN_PROOF",
            `Gross Margin Proof (Gross Profit ÷ Total Revenue) (${pc.label})`,
            expGm,
            gmE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Gross Profit (${formatEpcMoney(effGpVal!, totRevE.ccy)}) / Total Revenue = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
            [...gmEntries.flatMap((e) => entryRefs(e)), gmE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (sgaE && !hasSgaMismatch && totRevE && !totRevInv && sgaPctE) {
        if (!hasCurrencyMismatch("SG&A Intensity %", "PERCENT", [sgaE, totRevE])) {
          const expSgaPct = expenseOutflow(sgaE) / totRevE.value;
          const diff = sgaPctE.value - expSgaPct;
          pushCheck(
            "EPC_SGA_INTENSITY_PROOF",
            `SG&A Intensity Proof (SG&A ÷ Total Revenue) (${pc.label})`,
            expSgaPct,
            sgaPctE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `SG&A (${formatEpcMoney(expenseOutflow(sgaE), totRevE.ccy)}) / Total Revenue = ${(expSgaPct * 100).toFixed(2)}% vs reported ${(sgaPctE.value * 100).toFixed(2)}%.`,
            [...entryRefs(sgaE), totRevE.ref, sgaPctE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      const isNegOpexConv = Boolean(sgaE && sgaE.value < 0);
      const otherOpexSignedOut = otherOpexE ? (isNegOpexConv ? -otherOpexE.value : otherOpexE.value) : undefined;
      const daOutVal = daE ? expenseOutflow(daE) : undefined;
      const sbcOutVal = sbcE ? expenseOutflow(sbcE) : undefined;

      if ((gpE || (totRevE && cosE && !hasCosMismatch)) && sgaE && !hasSgaMismatch && ebitE) {
        const ebEntries = [
          ...(gpE ? [gpE] : [totRevE!, cosE!]),
          sgaE,
          ...(daE ? [daE] : []),
          ...(otherOpexE ? [otherOpexE] : []),
          ebitE,
        ];
        if (!hasCurrencyMismatch("Operating Income Bridge", "CURRENCY", ebEntries)) {
          const gpBase = gpE ? gpE.value : totRevE!.value - expenseOutflow(cosE!);
          const sgaDed = expenseOutflow(sgaE);
          const othDed = otherOpexSignedOut ?? 0;
          const cands: Array<{ exp: number; suffix: string }> = [{ exp: gpBase - sgaDed - othDed, suffix: "" }];
          if (daOutVal !== undefined) cands.push({ exp: gpBase - sgaDed - othDed - daOutVal, suffix: " − D&A" });
          let best = cands[0]!;
          for (const c of cands) if (Math.abs(ebitE.value - c.exp) < Math.abs(ebitE.value - best.exp)) best = c;
          const diff = ebitE.value - best.exp;
          const tol = localMoneyTol(...ebEntries);
          pushCheck(
            "EPC_EBIT_BRIDGE_PROOF",
            `Operating Income (EBIT) Bridge Proof (GP − SG&A${otherOpexE ? " − Other OpEx" : ""}${best.suffix}) (${pc.label})`,
            best.exp,
            ebitE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Expected EBIT (${formatEpcMoney(best.exp, ebitE.ccy)}) vs reported EBIT ${formatEpcMoney(ebitE.value, ebitE.ccy)}.`,
            ebEntries.flatMap((e) => entryRefs(e)),
            diff,
            ebitE.ccy,
          );
        }
      }

      if (ebitE && totRevE && !totRevInv && ebitMgnE) {
        if (!hasCurrencyMismatch("Operating Margin", "PERCENT", [ebitE, totRevE])) {
          const expEbitMgn = ebitE.value / totRevE.value;
          const diff = ebitMgnE.value - expEbitMgn;
          pushCheck(
            "EPC_EBIT_MARGIN_PROOF",
            `Operating (EBIT) Margin Proof (${pc.label})`,
            expEbitMgn,
            ebitMgnE.value,
            "PERCENT",
            Math.abs(diff) <= tightMarginPctTol ? "PASS" : "FAIL",
            `EBIT / Total Revenue = ${(expEbitMgn * 100).toFixed(2)}% vs reported ${(ebitMgnE.value * 100).toFixed(2)}%.`,
            [ebitE.ref, totRevE.ref, ebitMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      if (ebitE && daE && ebitdaE && !hasDaMismatch) {
        const ebdaEntries = [ebitE, daE, ...(sbcE ? [sbcE] : []), ebitdaE];
        if (!hasCurrencyMismatch("Adjusted EBITDA Bridge", "CURRENCY", ebdaEntries)) {
          const expNoSbc = ebitE.value + daOutVal!;
          const expWithSbc = sbcOutVal !== undefined ? ebitE.value + daOutVal! + sbcOutVal : undefined;
          const useSbc = expWithSbc !== undefined && Math.abs(ebitdaE.value - expWithSbc) < Math.abs(ebitdaE.value - expNoSbc);
          const expEbda = useSbc ? expWithSbc! : expNoSbc;
          const diff = ebitdaE.value - expEbda;
          const tol = localMoneyTol(...ebdaEntries);
          pushCheck(
            "EPC_EBITDA_BRIDGE_PROOF",
            `Adjusted EBITDA Bridge Proof (EBIT + DD&A${useSbc ? " + SBC" : ""}) (${pc.label})`,
            expEbda,
            ebitdaE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `EBIT + DD&A${useSbc ? " + SBC" : ""} = ${formatEpcMoney(expEbda, ebitdaE.ccy)} vs Adj. EBITDA ${formatEpcMoney(ebitdaE.value, ebitdaE.ccy)}.`,
            ebdaEntries.flatMap((e) => entryRefs(e)),
            diff,
            ebitdaE.ccy,
          );
        }
      }

      if (ebitdaE && totRevE && !totRevInv && ebitdaMgnE) {
        if (!hasCurrencyMismatch("Adjusted EBITDA Margin", "PERCENT", [ebitdaE, totRevE])) {
          const expEm = ebitdaE.value / totRevE.value;
          const diff = ebitdaMgnE.value - expEm;
          pushCheck(
            "EPC_EBITDA_MARGIN_PROOF",
            `Adjusted EBITDA Margin Proof (${pc.label})`,
            expEm,
            ebitdaMgnE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Adj. EBITDA / Total Revenue = ${(expEm * 100).toFixed(2)}% vs reported ${(ebitdaMgnE.value * 100).toFixed(2)}%.`,
            [ebitdaE.ref, totRevE.ref, ebitdaMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 6. FCF Bridge, FCF Margin, FCF Conversion, ASC 606 CIE/BIE Net Position, Net Debt & Net Leverage
      const capexSignConflictRefs = additiveSignConflicts.get("CAPEX");
      if (capexSignConflictRefs) {
        pushCheck(
          "EPC_CAPEX_SIGN_ERR",
          `Mixed Sign Convention Across Additive CapEx Rows (${pc.label})`,
          "Consistent CapEx signs",
          capexE!.value,
          "CURRENCY",
          "FAIL",
          `Additive CapEx rows contain both positive and negative values — standardize signs before reconciling FCF.`,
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
            "EPC_FCF_BRIDGE_PROOF",
            `Free Cash Flow Bridge Proof (OCF − CapEx) (${pc.label})`,
            expFcf,
            fcfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `OCF (${formatEpcMoney(ocfE.value, fcfE.ccy)}) − CapEx (${formatEpcMoney(Math.abs(capexE.value), fcfE.ccy)}) = ${formatEpcMoney(expFcf, fcfE.ccy)} vs FCF ${formatEpcMoney(fcfE.value, fcfE.ccy)}.`,
            [ocfE.ref, ...entryRefs(capexE), fcfE.ref],
            diff,
            fcfE.ccy,
          );
        }
      }
      const effFcfE =
        fcfE ??
        (ocfE && capexE && !additiveMismatchKeys.has("CAPEX") && !capexSignConflictRefs && ocfE.ccy === capexE.ccy
          ? { value: ocfE.value - Math.abs(capexE.value), ref: ocfE.ref, priority: ocfE.priority, scale: ocfE.scale, ccy: ocfE.ccy }
          : undefined);
      if (effFcfE && totRevE && !totRevInv && fcfMgnE) {
        const fmEntries = [...(fcfE ? [fcfE] : [ocfE!, capexE!]), totRevE];
        if (!hasCurrencyMismatch("FCF Margin", "PERCENT", fmEntries)) {
          const expFm = effFcfE.value / totRevE.value;
          const diff = fcfMgnE.value - expFm;
          pushCheck(
            "EPC_FCF_MARGIN_PROOF",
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
      if (effFcfE && fcfConvE && ((ebitdaE && ebitdaE.value > 0) || (adjNiE && adjNiE.value > 0))) {
        const convCands: Array<{ exp: number; lbl: string; ref: EpcCellRef }> = [];
        if (ebitdaE && ebitdaE.value > 0 && ebitdaE.ccy === effFcfE.ccy) convCands.push({ exp: effFcfE.value / ebitdaE.value, lbl: "Adj. EBITDA", ref: ebitdaE.ref });
        if (adjNiE && adjNiE.value > 0 && adjNiE.ccy === effFcfE.ccy) convCands.push({ exp: effFcfE.value / adjNiE.value, lbl: "Adj. Net Income", ref: adjNiE.ref });
        if (convCands.length === 0) {
          // RT92-12: Emit EPC_CURRENCY_MISMATCH when FCF and EBITDA / Adj. Net Income currencies differ!
          const denomE = ebitdaE && ebitdaE.value > 0 ? ebitdaE : adjNiE!;
          hasCurrencyMismatch("FCF Conversion", "PERCENT", [effFcfE, denomE]);
        } else {
          let best = convCands[0]!;
          for (const c of convCands) if (Math.abs(fcfConvE.value - c.exp) < Math.abs(fcfConvE.value - best.exp)) best = c;
          const diff = fcfConvE.value - best.exp;
          pushCheck(
            "EPC_FCF_CONVERSION_PROOF",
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

      if (cieE && bieE && netCieBieE) {
        if (!hasCurrencyMismatch("Net CIE / BIE Contract Position", "CURRENCY", [cieE, bieE, netCieBieE])) {
          const expNet = cieE.value - Math.abs(bieE.value);
          const diff = netCieBieE.value - expNet;
          const tol = localMoneyTol(cieE, bieE, netCieBieE);
          pushCheck(
            "EPC_NET_WC_BILLINGS_PROOF",
            `ASC 606 Net Contract Position Proof (CIE Unbilled − BIE Overbilled) (${pc.label})`,
            expNet,
            netCieBieE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Unbilled CIE (${formatEpcMoney(cieE.value, netCieBieE.ccy)}) − Overbilled BIE (${formatEpcMoney(Math.abs(bieE.value), netCieBieE.ccy)}) = ${formatEpcMoney(expNet, netCieBieE.ccy)} vs Net ${formatEpcMoney(netCieBieE.value, netCieBieE.ccy)}.`,
            [cieE.ref, bieE.ref, netCieBieE.ref],
            diff,
            netCieBieE.ccy,
          );
        }
      }

      if (debtE && !debtInv && !hasDebtMismatch && cashE && !cashInv && netDebtE) {
        if (!hasCurrencyMismatch("Net Debt Bridge", "CURRENCY", [debtE, cashE, netDebtE])) {
          const expNd = debtE.value - cashE.value;
          const diff = netDebtE.value - expNd;
          const tol = localMoneyTol(debtE, cashE, netDebtE);
          pushCheck(
            "EPC_NET_DEBT_PROOF",
            `Net Debt Bridge Proof (Total Debt − Cash) (${pc.label})`,
            expNd,
            netDebtE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Debt (${formatEpcMoney(debtE.value, netDebtE.ccy)}) − Cash (${formatEpcMoney(cashE.value, netDebtE.ccy)}) = ${formatEpcMoney(expNd, netDebtE.ccy)} vs Net Debt ${formatEpcMoney(netDebtE.value, netDebtE.ccy)}.`,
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
      if (!isAmbiguousYtd && effNdE && ebitdaE && ebitdaE.value > 0 && netLevE) {
        if (!hasCurrencyMismatch("Net Leverage Ratio", "MULTIPLE", [effNdE, ebitdaE])) {
          const levCands = annFactors.map((af) => effNdE.value / (ebitdaE.value * af));
          let bestLev = levCands[0]!;
          for (const lv of levCands) if (Math.abs(netLevE.value - lv) < Math.abs(netLevE.value - bestLev)) bestLev = lv;
          const diff = netLevE.value - bestLev;
          pushCheck(
            "EPC_NET_LEVERAGE_PROOF",
            `Net Leverage Proof (Net Debt ÷ Annualized Adj. EBITDA) (${pc.label})`,
            bestLev,
            netLevE.value,
            "MULTIPLE",
            Math.abs(diff) <= Math.max(0.05, 0.015 * Math.abs(bestLev)) ? "PASS" : "FAIL",
            `Net Debt / Annualized Adj. EBITDA = ${bestLev.toFixed(2)}x vs reported ${netLevE.value.toFixed(2)}x.`,
            [...entryRefs(effNdE), ebitdaE.ref, netLevE.ref],
            diff,
          );
        }
      }

      // 7. 5 Peer-Tiered Institutional AMBER Watches
      const effBtb = btbE?.value ?? (awardsE && totRevE && !totRevInv && awardsE.ccy === totRevE.ccy ? awardsE.value / totRevE.value : undefined);
      if (effBtb !== undefined && effBtb < 0.95 && !periodFailedKeys.has("EPC_BOOK_TO_BILL_PROOF")) {
        pushCheck(
          "EPC_BTB_WATCH",
          `Book-to-Bill Below 0.95x Watch (${pc.label})`,
          ">= 0.95x",
          effBtb,
          "MULTIPLE",
          "WARNING",
          `Book-to-Bill of ${effBtb.toFixed(2)}x is below 0.95x — backlog burn is outpacing new awards.`,
          [...(btbE ? [btbE.ref] : []), ...(awardsE ? [awardsE.ref] : []), ...(totRevE ? [totRevE.ref] : [])],
        );
      }

      const effFpMix = fpMixE?.value ?? (fpRevE && !additiveMismatchKeys.has("FIXED_PRICE_REV") && totRevE && !totRevInv && fpRevE.ccy === totRevE.ccy ? fpRevE.value / totRevE.value : undefined);
      if (effFpMix !== undefined && effFpMix > 0.6 && !periodFailedKeys.has("EPC_FIXED_PRICE_MIX_PROOF")) {
        pushCheck(
          "EPC_FIXED_PRICE_RISK_WATCH",
          `High Fixed-Price / Lump-Sum Turnkey Exposure Watch (> 60%) (${pc.label})`,
          "<= 60.0%",
          effFpMix,
          "PERCENT",
          "WARNING",
          `Fixed-Price / Lump-Sum revenue mix of ${(effFpMix * 100).toFixed(1)}% exceeds 60% — elevated cost-overrun and fixed-price margin-fade risk.`,
          [...(fpMixE ? [fpMixE.ref] : []), ...entryRefs(fpRevE), ...(totRevE ? [totRevE.ref] : [])],
        );
      }

      const effEbitdaMgn =
        ebitdaMgnE?.value ??
        (ebitdaE && totRevE && !totRevInv && ebitdaE.ccy === totRevE.ccy ? ebitdaE.value / totRevE.value : undefined);
      const ebitdaFloor = isHeavyMaterialsPeer ? 0.2 : 0.07;
      if (effEbitdaMgn !== undefined && effEbitdaMgn < ebitdaFloor && !periodFailedKeys.has("EPC_EBITDA_MARGIN_PROOF")) {
        pushCheck(
          "EPC_EBITDA_MARGIN_WATCH",
          `Adjusted EBITDA Margin Below Peer Floor (${pc.label})`,
          `>= ${(ebitdaFloor * 100).toFixed(0)}%`,
          effEbitdaMgn,
          "PERCENT",
          "WARNING",
          `Adjusted EBITDA Margin (${(effEbitdaMgn * 100).toFixed(1)}%) is below the ${(ebitdaFloor * 100).toFixed(0)}% ${isHeavyMaterialsPeer ? "Heavy Materials / Aggregates" : "EPC / Specialty Contracting"} peer floor.`,
          [...(ebitdaMgnE ? [ebitdaMgnE.ref] : []), ...(ebitdaE ? [ebitdaE.ref] : []), ...(totRevE ? [totRevE.ref] : [])],
        );
      }

      if (!isAmbiguousYtd && cieE && totRevE && !totRevInv && cieE.ccy === totRevE.ccy) {
        const annRev = totRevE.value * annFactors[0]!;
        const ciePctRev = cieE.value / annRev;
        if (ciePctRev > 0.25) {
          pushCheck(
            "EPC_CIE_OVERBUILD_WATCH",
            `Unbilled Contract Assets (CIE) > 25% of Revenue Watch (${pc.label})`,
            "<= 25.0%",
            ciePctRev,
            "PERCENT",
            "WARNING",
            `Unbilled CIE (${formatEpcMoney(cieE.value, cieE.ccy)}) represents ${(ciePctRev * 100).toFixed(1)}% of annualized revenue (> 25%) — audit ASC 606 percentage-of-completion estimates and disputed change orders.`,
            [cieE.ref, totRevE.ref],
          );
        }
      }

      const effNetLev =
        netLevE?.value ??
        (!isAmbiguousYtd && effNdE && ebitdaE && ebitdaE.value > 0 && effNdE.ccy === ebitdaE.ccy
          ? effNdE.value / (ebitdaE.value * annFactors[0]!)
          : undefined);
      const levCeiling = isHeavyMaterialsPeer ? 3.5 : 3.0;
      if (effNetLev !== undefined && effNetLev > levCeiling && !periodFailedKeys.has("EPC_NET_LEVERAGE_PROOF")) {
        pushCheck(
          "EPC_NET_LEVERAGE_WATCH",
          `Net Leverage Above ${levCeiling.toFixed(1)}x Watch (${pc.label})`,
          `<= ${levCeiling.toFixed(1)}x`,
          effNetLev,
          "MULTIPLE",
          "WARNING",
          `Net Debt / Adj. EBITDA (${effNetLev.toFixed(2)}x) exceeds ${levCeiling.toFixed(1)}x ${isHeavyMaterialsPeer ? "Materials" : "EPC"} credit watch threshold.`,
          [...(netLevE ? [netLevE.ref] : []), ...entryRefs(effNdE), ...(ebitdaE ? [ebitdaE.ref] : [])],
        );
      }

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        moneyTol: baseMoneyTol,
        begBacklog: begBlE?.value,
        newAwards: awardsE?.value,
        backlogAdjustments: blAdjE?.value,
        endBacklog: endBlE?.value,
        bookToBillX: effBtb,
        backlogCoverageYears: blCovE ? (blCovE.isMonthsUnit ? blCovE.value / 12 : blCovE.value) : undefined,
        aggregatesShipmentsTons: tonsE?.value,
        aggregatesAspPerTon: aspE?.value,
        aggregatesMaterialsRev: matRevE?.value,
        asphaltReadyMixRev: asphRevE?.value,
        cashGrossProfit: cashGpE?.value,
        cashGpPerTon: cashGpTonE?.value,
        fixedPriceRev: fpRevE?.value,
        costPlusRev: cpRevE?.value,
        otherRev: othRevE?.value,
        totalRevenue: totRevE?.value,
        fixedPriceMixPct: effFpMix,
        costOfSales: cosE?.value,
        grossProfit: effGpVal,
        grossMarginPct: gmE?.value ?? (effGpVal !== undefined && totRevE && totRevE.value > 0 ? effGpVal / totRevE.value : undefined),
        sgaExpense: sgaE?.value,
        sgaPctRev: sgaPctE?.value,
        daExpense: daE?.value,
        sbcExpense: sbcE?.value,
        otherOpex: otherOpexE?.value,
        ebit: ebitE?.value,
        ebitMarginPct: ebitMgnE?.value ?? (ebitE && totRevE && totRevE.value > 0 ? ebitE.value / totRevE.value : undefined),
        adjEbitda: ebitdaE?.value,
        adjEbitdaMarginPct: effEbitdaMgn,
        adjNetIncome: adjNiE?.value,
        ocf: ocfE?.value,
        capex: capexE?.value,
        fcf: effFcfE?.value,
        fcfMarginPct: fcfMgnE?.value,
        fcfConversionPct: fcfConvE?.value,
        unbilledCie: cieE?.value,
        overbilledBie: bieE?.value,
        netCieBie: netCieBieE?.value ?? (cieE && bieE && cieE.ccy === bieE.ccy ? cieE.value - Math.abs(bieE.value) : undefined),
        totalDebt: debtE?.value,
        cashEquiv: cashE?.value,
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
      warnings: ["No Engineering, EPC Infrastructure, Specialty Construction or Materials Aggregates schedule detected in this workbook."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const latest = schedule[schedule.length - 1];
  const findLast = <K extends keyof EpcPeriodSchedule>(k: K): EpcPeriodSchedule[K] | undefined => {
    for (let i = schedule.length - 1; i >= 0; i--) {
      if (schedule[i]![k] !== undefined) return schedule[i]![k];
    }
    return undefined;
  };
  const findLastWithCcy = (k: keyof EpcPeriodSchedule): { val?: number; ccy?: string } => {
    for (let i = schedule.length - 1; i >= 0; i--) {
      const v = schedule[i]![k];
      if (typeof v === "number") return { val: v, ccy: schedule[i]!.currency };
    }
    return {};
  };

  const revLast = findLastWithCcy("totalRevenue");
  const blLast = findLastWithCcy("endBacklog");
  const aspLast = findLastWithCcy("aggregatesAspPerTon");
  const cashGpLast = findLastWithCcy("cashGpPerTon");
  const ebitdaLast = findLastWithCcy("adjEbitda");
  const fcfLast = findLastWithCcy("fcf");
  const cieBieLast = findLastWithCcy("netCieBie");
  const ndLast = findLastWithCcy("netDebt");

  const metrics: EpcAuditMetrics = {
    periodCount: schedule.length,
    latestPeriod: latest?.period,
    latestCurrency: latest?.currency,
    latestTotalRevenue: revLast.val,
    latestTotalRevenueCurrency: revLast.ccy,
    latestEndBacklog: blLast.val,
    latestEndBacklogCurrency: blLast.ccy,
    latestNewAwards: findLast("newAwards"),
    latestBookToBillX: findLast("bookToBillX"),
    latestBacklogCoverageYears: findLast("backlogCoverageYears"),
    latestAggregatesTons: findLast("aggregatesShipmentsTons"),
    latestAggregatesAsp: aspLast.val,
    latestAggregatesAspCurrency: aspLast.ccy,
    latestCashGpPerTon: cashGpLast.val,
    latestCashGpPerTonCurrency: cashGpLast.ccy,
    latestFixedPriceMixPct: findLast("fixedPriceMixPct"),
    latestGrossMarginPct: findLast("grossMarginPct"),
    latestEbitMarginPct: findLast("ebitMarginPct"),
    latestAdjEbitda: ebitdaLast.val,
    latestAdjEbitdaCurrency: ebitdaLast.ccy,
    latestAdjEbitdaMarginPct: findLast("adjEbitdaMarginPct"),
    latestFcf: fcfLast.val,
    latestFcfCurrency: fcfLast.ccy,
    latestFcfConversionPct: findLast("fcfConversionPct"),
    latestUnbilledCie: findLast("unbilledCie"),
    latestNetCieBie: cieBieLast.val,
    latestNetCieBieCurrency: cieBieLast.ccy,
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

export function buildEpcConstructionAggregatesAuditMemoMarkdown(
  report: EpcAuditReport,
  meta?: { clientName?: string; engagementPeriod?: string; preparedBy?: string; reviewer?: string },
): string {
  const m = report.metrics;
  const ccy = m.latestCurrency ?? "USD";
  const lines: string[] = [
    `# Institutional Engineering, EPC Infrastructure & Materials Aggregates Audit Memo`,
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
  if (m.latestTotalRevenue !== undefined) lines.push(`- **Total Revenue:** ${formatEpcMoney(m.latestTotalRevenue, m.latestTotalRevenueCurrency ?? ccy)}`);
  if (m.latestEndBacklog !== undefined) lines.push(`- **Ending Backlog:** ${formatEpcMoney(m.latestEndBacklog, m.latestEndBacklogCurrency ?? ccy)}`);
  if (m.latestBookToBillX !== undefined) lines.push(`- **Book-to-Bill Ratio:** ${m.latestBookToBillX.toFixed(2)}x`);
  if (m.latestAggregatesTons !== undefined) lines.push(`- **Aggregates Shipments:** ${formatEpcTons(m.latestAggregatesTons)}${m.latestAggregatesAsp !== undefined ? ` @ ${formatEpcMoney(m.latestAggregatesAsp, m.latestAggregatesAspCurrency ?? ccy)}/ton` : ""}`);
  if (m.latestCashGpPerTon !== undefined) lines.push(`- **Cash Gross Profit / Ton:** ${formatEpcMoney(m.latestCashGpPerTon, m.latestCashGpPerTonCurrency ?? ccy)}/ton`);
  if (m.latestFixedPriceMixPct !== undefined) lines.push(`- **Fixed-Price / Lump-Sum Mix:** ${(m.latestFixedPriceMixPct * 100).toFixed(1)}%`);
  if (m.latestGrossMarginPct !== undefined) lines.push(`- **Gross Margin:** ${(m.latestGrossMarginPct * 100).toFixed(1)}%`);
  if (m.latestAdjEbitdaMarginPct !== undefined) lines.push(`- **Adj. EBITDA Margin:** ${(m.latestAdjEbitdaMarginPct * 100).toFixed(1)}%`);
  if (m.latestFcf !== undefined) lines.push(`- **Free Cash Flow:** ${formatEpcMoney(m.latestFcf, m.latestFcfCurrency ?? ccy)}`);
  if (m.latestNetLeverageX !== undefined) lines.push(`- **Net Leverage:** ${m.latestNetLeverageX.toFixed(2)}x`);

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
