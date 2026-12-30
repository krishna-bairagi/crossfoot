import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";

export type InfoSvcCheckStatus = "PASS" | "WARNING" | "FAIL";
export type InfoSvcCheckUnit = "CURRENCY" | "PERCENT" | "CLIENTS" | "BPS" | "MULTIPLE" | "PER_CLIENT";

export interface InfoSvcCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface InfoSvcAuditCheck {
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
  unit: InfoSvcCheckUnit;
  status: InfoSvcCheckStatus;
  detail: string;
  refs: InfoSvcCellRef[];
}

export interface InfoSvcPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  weeksInPeriod?: number;
  begAsv?: number;
  begAsvCcy?: string;
  newAsv?: number;
  churnAsv?: number;
  otherAsv?: number;
  endAsv?: number;
  endAsvCcy?: string;
  begClients?: number;
  clientAdds?: number;
  clientChurn?: number;
  endClients?: number;
  recurringRev?: number;
  recurringRevCcy?: string;
  transactionalRev?: number;
  transactionalRevCcy?: string;
  assetBasedRev?: number;
  assetBasedRevCcy?: string;
  otherRev?: number;
  otherRevCcy?: string;
  totalRevenue?: number;
  totalRevenueCcy?: string;
  recurringMixPct?: number;
  retentionRatePct?: number;
  issuanceVolume?: number;
  issuanceVolumeCcy?: string;
  issuanceYieldBps?: number;
  indexLinkedAum?: number;
  indexLinkedAumCcy?: string;
  indexFeeBps?: number;
  arpc?: number;
  arpcCcy?: string;
  costOfServices?: number;
  costOfServicesCcy?: string;
  grossProfit?: number;
  grossProfitCcy?: string;
  grossProfitWasDerived?: boolean;
  grossMarginPct?: number;
  sgaExpense?: number;
  sgaExpenseCcy?: string;
  sgaOutflow?: number;
  techRdExpense?: number;
  daExpense?: number;
  sbcExpense?: number;
  otherOpex?: number;
  ebit?: number;
  ebitCcy?: string;
  ebitMarginPct?: number;
  adjEbitda?: number;
  adjEbitdaCcy?: string;
  adjEbitdaMarginPct?: number;
  adjNetIncome?: number;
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
  moneyTol: number;
}

export interface InfoSvcAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestEndAsv?: number;
  latestEndAsvCurrency?: string;
  latestEndClients?: number;
  latestTotalRevenue?: number;
  latestTotalRevenueCurrency?: string;
  latestRecurringMixPct?: number;
  latestRetentionRatePct?: number;
  latestGrossMarginPct?: number;
  latestEbitMarginPct?: number;
  latestAdjEbitdaMarginPct?: number;
  latestFcf?: number;
  latestFcfCurrency?: string;
  latestFcfConversionPct?: number;
  latestNetDebt?: number;
  latestNetDebtCurrency?: string;
  latestNetLeverageX?: number;
  latestCurrency: string;
}

export interface InfoSvcAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: InfoSvcAuditMetrics;
  schedule: InfoSvcPeriodSchedule[];
  checks: InfoSvcAuditCheck[];
  warnings: string[];
}

export interface InfoSvcAuditOptions {
  materiality?: number;
  currency?: string;
}

function colToLetter(col: number): string {
  let s = "";
  let n = col;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function cellEffectiveValue(cell: XlsxCellModel | undefined): string | number | boolean | null | undefined {
  if (!cell) return undefined;
  if (cell.formula && cell.staleCheckStatus === "OK" && cell.evaluatedValue !== undefined) {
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
  if (typeof cell.cachedValue === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|ERROR!)$/.test(cell.cachedValue.trim())) {
    return cell.cachedValue.trim();
  }
  return undefined;
}

function cellHasRealPercentFmt(cell: XlsxCellModel | undefined): boolean {
  const nf = cell?.numFmt;
  if (!nf) return false;
  const cleaned = nf.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return cleaned.includes("%");
}

function inferCurrencyFromNumFmt(nf: string | undefined): string | undefined {
  if (!nf) return undefined;
  const s = nf.replace(/\\./g, "");
  if (/\[\$(?:EUR|€)/i.test(s) || s.includes("€")) return "EUR";
  if (/\[\$(?:GBP|£)/i.test(s) || s.includes("£")) return "GBP";
  if (/\[\$(?:JPY|¥)/i.test(s) || s.includes("¥")) return "JPY";
  if (/\[\$(?:CHF)/i.test(s)) return "CHF";
  if (/\[\$(?:CAD|C\$)/i.test(s)) return "CAD";
  if (/\[\$(?:AUD|A\$)/i.test(s)) return "AUD";
  if (/\[\$(?:USD|\$)/i.test(s) || s.includes("$")) return "USD";
  return undefined;
}

const CCY_TOK = "(?:(?:US|HK|NZ|MX|C|A|R|S)\\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)";

function inferCurrencyFromText(text: string): string | undefined {
  const t = text;
  if (/(?:(?<![A-Za-z])C\$|\bCAD\b|\bCanadian\s+dollars?\b)/i.test(t)) return "CAD";
  if (/(?:(?<![A-Za-z])A\$|\bAUD\b|\bAustralian\s+dollars?\b)/i.test(t)) return "AUD";
  if (/(?:(?<![A-Za-z])HK\$|\bHKD\b)/i.test(t)) return "HKD";
  if (/(?:(?<![A-Za-z])NZ\$|\bNZD\b)/i.test(t)) return "NZD";
  if (/(?:(?<![A-Za-z])S\$|\bSGD\b)/i.test(t)) return "SGD";
  if (/(?:(?<![A-Za-z])MX\$|\bMXN\b)/i.test(t)) return "MXN";
  if (/(?:(?<![A-Za-z])R\$|\bBRL\b)/i.test(t)) return "BRL";
  if (/(?:€|\bEUR\b|\bEuros?\b)/i.test(t)) return "EUR";
  if (/(?:£|\bGBP\b|\bBritish\s+pounds?\b|\bsterling\b)/i.test(t)) return "GBP";
  if (/(?:\bCHF\b|\bSwiss\s+francs?\b)/i.test(t)) return "CHF";
  if (/(?:\bSEK\b)/i.test(t)) return "SEK";
  if (/(?:\bDKK\b)/i.test(t)) return "DKK";
  if (/(?:\bNOK\b)/i.test(t)) return "NOK";
  if (/(?:CN¥|\bCNY\b|\bRMB\b)/i.test(t)) return "CNY";
  if (/(?:¥|\bJPY\b|\byen\b)/i.test(t)) return "JPY";
  if (/(?:₩|\bKRW\b)/i.test(t)) return "KRW";
  if (/(?:₹|\bINR\b)/i.test(t)) return "INR";
  if (/(?:US\$|\$|\bUSD\b|\bU\.S\.\s+dollars?\b|\bdollars?\b)/i.test(t)) return "USD";
  return undefined;
}

function currencySymbolFor(ccy: string): string {
  switch (ccy.toUpperCase()) {
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY": return "¥";
    case "CNY": return "CN¥";
    case "CHF": return "CHF ";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "HKD": return "HK$";
    case "NZD": return "NZ$";
    case "SGD": return "S$";
    case "MXN": return "MX$";
    case "BRL": return "R$";
    case "KRW": return "₩";
    case "INR": return "₹";
    case "USD": return "$";
    default: return `${ccy} `;
  }
}

export function formatInfoSvcMoney(v: number, currency = "USD"): string {
  const sym = currencySymbolFor(currency);
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e4) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function resolveCellCurrency(cellCcy: string | undefined, rowLabelCcy: string | undefined, sectionCcy: string): string {
  if (cellCcy && cellCcy !== "USD") return cellCcy;
  if (rowLabelCcy && rowLabelCcy !== "USD") return rowLabelCcy;
  if (cellCcy === "USD") return "USD";
  if (rowLabelCcy === "USD") return "USD";
  return sectionCcy;
}

interface ParsedNum {
  value?: number;
  hadPercentSign?: boolean;
  hadBps?: boolean;
  hadMultipleX?: boolean;
  inlineScale?: number;
  currency?: string;
  isZeroDash?: boolean;
}

function parseNumericWithCurrency(cell: XlsxCellModel | undefined, isEuLocale: boolean): ParsedNum {
  const raw = cellEffectiveValue(cell);
  const fmtCcy = inferCurrencyFromNumFmt(cell?.numFmt);
  if (typeof raw === "number" && Number.isFinite(raw)) {
    return { value: raw, currency: fmtCcy };
  }
  if (typeof raw === "string") {
    let s = raw.trim();
    if (!s) return {};
    if (/^(?:[-–—]+|n\/a|na|nm|n\.m\.|nil)$/i.test(s)) {
      return /^[-–—]+$/.test(s) ? { value: 0, isZeroDash: true, currency: fmtCcy } : {};
    }
    const strCcy = inferCurrencyFromText(s) ?? fmtCcy;
    let neg = false;
    if (/^\(.*\)$/.test(s)) {
      neg = true;
      s = s.slice(1, -1).trim();
    }
    let hadPercentSign = false;
    let hadBps = false;
    let hadMultipleX = false;
    let inlineScale: number | undefined;
    if (/%$/.test(s)) {
      hadPercentSign = true;
      s = s.slice(0, -1).trim();
    } else if (/bps$/i.test(s)) {
      hadBps = true;
      s = s.replace(/bps$/i, "").trim();
    } else if (/x$/i.test(s)) {
      hadMultipleX = true;
      s = s.slice(0, -1).trim();
    }
    const suf = s.match(/(?:\s*)(tn|bn|mm|mn|T|B|M|K)$/i);
    if (suf && !hadPercentSign && !hadBps && !hadMultipleX) {
      const code = suf[1]!.toUpperCase();
      if (code === "T" || code === "TN") inlineScale = 1e12;
      else if (code === "B" || code === "BN") inlineScale = 1e9;
      else if (code === "M" || code === "MM" || code === "MN") inlineScale = 1e6;
      else if (code === "K") inlineScale = 1e3;
      s = s.slice(0, s.length - suf[0].length).trim();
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
        return { value: neg ? -n : n, hadPercentSign, hadBps, hadMultipleX, inlineScale, currency: strCcy };
      }
    }
  }
  return {};
}

function inferMoneyScaleFromText(text: string): number | undefined {
  const t = text;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)?(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:trillions?|tn|T)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?trillions?\\b|\\(\\s*(?:in\\s+)?(?:trillions?|tn)\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD)\\s*(?:trillions?|tn|T)\\b`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:billions?|bn|B)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?billions?\\b|\\(\\s*(?:in\\s+)?(?:billions?|bn)\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD)\\s*(?:billions?|bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:millions?|mm|mn|M)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?millions?\\b|\\(\\s*(?:in\\s+)?(?:millions?|mm|mn)\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD)\\s*(?:millions?|mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:thousands?|'?000s?|K)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:thousands?|'?000s?)\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD)\\s*(?:thousands?|K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferCountScaleFromText(label: string): number {
  if (/\(\s*(?:in\s+)?(?:billions?(?:\s+of)?(?:\s*(?:clients?|users?|seats?|subscribers?|accounts?))?|B(?:\s*(?:clients?|users?|seats?))?|bn)\s*\)|\bin\s+billions?\b/i.test(label)) return 1e9;
  if (/\(\s*(?:in\s+)?(?:millions?(?:\s+of)?(?:\s*(?:clients?|users?|seats?|subscribers?|accounts?))?|M(?:\s*(?:clients?|users?|seats?))?|MM|Mn)\s*\)|\bin\s+millions?\b/i.test(label)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?(?:\s+of)?(?:\s*(?:clients?|users?|seats?|subscribers?|accounts?))?|K(?:\s*(?:clients?|users?|seats?))?|'?000s?(?:\s*(?:clients?|users?|seats?))?)\s*\)|\bin\s+thousands?\b/i.test(label)) return 1e3;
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

type InfoSvcKey =
  | "BEG_ASV"
  | "NEW_ASV"
  | "CHURN_ASV"
  | "OTHER_ASV"
  | "END_ASV"
  | "BEG_CLIENTS"
  | "CLIENT_ADDS"
  | "CLIENT_CHURN"
  | "END_CLIENTS"
  | "RECURRING_REV"
  | "TRANSACTIONAL_REV"
  | "ASSET_BASED_REV"
  | "OTHER_REV"
  | "TOTAL_REVENUE"
  | "RECURRING_MIX_PCT"
  | "RETENTION_RATE_PCT"
  | "ISSUANCE_VOLUME"
  | "ISSUANCE_YIELD_BPS"
  | "INDEX_LINKED_AUM"
  | "INDEX_FEE_BPS"
  | "ARPC"
  | "COST_OF_SERVICES"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "SGA_EXPENSE"
  | "TECH_RD_EXPENSE"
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
  | "TOTAL_DEBT"
  | "CASH_EQUIV"
  | "NET_DEBT"
  | "NET_LEVERAGE_X";

interface ClassifiedInfoSvcRow {
  key: InfoSvcKey;
  priority: number;
  additive?: boolean;
}

function classifyInfoSvcRow(rawLabel: string): ClassifiedInfoSvcRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 160) return null;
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
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR),?\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|(?:dollars?|euros?)\s+in\s+(?:trillions?|billions?|millions?|thousands?)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)(?:\s+of\s+(?:clients?|users?|seats?|subscribers?))?|trillions?|billions?|millions?|thousands?|tn|bn|'?000s?|actuals?|exact|unscaled|gaap|non[- ]gaap|%|bps|basis\s+points?|x|clients?|users?|seats?|subscribers?|\$\/client|\$\/seat|M|MM|Mn|B|T|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();
  const isMemoOrSubItem = /\b(?:of\s+which|including|incl\.?|memo)\b/i.test(lClean);
  const isSegmentOrNonOp =
    /\b(?:segment|division|unit|non[- ]operating|other\s+operating\s+income|noncontrolling|minority|attributable\s+to\s+noncontrolling)\b/i.test(lClean) ||
    /^(?:ratings?|index|market\s+intelligence|commodity\s+insights|mobility|analytics|investors?\s+service)\s+(?:segment\s+)?(?:total\s+)?(?:revenues?|operating\s+income|ebit\b|ebitda\b)/i.test(lClean);

  // 1. Ratios, Retention, Recurring Mix, Yields (bps), ARPC & Margins
  if (
    !/\bnon[- ]?recurring\b/i.test(lClean) &&
    (
      /(?:^|[\s(])(?:(?:annual\s+)?(?:recurring|subscription)\s+revenue\s+(?:mix|share|%)|recurring\s+(?:mix|share))(?=$|[\s,;:])/i.test(lClean) ||
      (hasPctMarker && /\b(?:recurring|subscription)\s+revenues?\b/i.test(lClean))
    ) &&
    !hasMoneyScaleMarker &&
    !isGrowthOrChange
  ) {
    return { key: "RECURRING_MIX_PCT", priority: prio };
  }
  if (/\b(?:(?:client|customer|subscription|annual|asv|acv|run[- ]rate)?\s*(?:retention|renewal)\s+rate)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "RETENTION_RATE_PCT", priority: prio };
  }
  if (/\b(?:(?:effective\s+|rated\s+)?(?:debt\s+)?issuance\s+(?:fee\s+)?(?:yield|rate)|ratings?\s+transaction\s+yield)\b/i.test(lClean) && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "ISSUANCE_YIELD_BPS", priority: prio };
  }
  if (/\b(?:(?:effective\s+|average\s+)?(?:asset[- ]based\s+|index\s+)(?:fee\s+)?(?:rate|yield)|basis\s+points?\s+on\s+(?:index\s+)?aum)\b/i.test(lClean) && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "INDEX_FEE_BPS", priority: prio };
  }
  if (/\b(?:(?:average\s+)?(?:asv|acv|revenue)\s+per\s+(?:client|user|seat|subscriber)|\barpc\b)\b/i.test(lClean) && !hasPctMarker && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "ARPC", priority: prio };
  }
  if (/\b(?:(?:consolidated\s+|total\s+)?gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "GROSS_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:(?:adjusted\s+|adj\.?\s+)?(?:operating|ebit)\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    const isAdj = /\b(?:adjusted|adj\.?)\b/i.test(lClean);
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

  // 2. ASV / ACV / Run-Rate Rollforward & Client/User Count Rollforward
  const asvTok = "(?:asv|acv|annual\\s+subscription\\s+value|annual\\s+contract\\s+value|subscription\\s+run[- ]rate|contract\\s+value)";
  if (new RegExp(`\\b(?:beginning|opening|beg\\.?)\\s+${asvTok}\\b`, "i").test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "BEG_ASV", priority: prio };
  }
  if (new RegExp(`\\b(?:new\\s+(?:business|sales|subscription)?\\s*${asvTok}|${asvTok}\\s+(?:additions?|new\\s+sales?|expansion)|net\\s+new\\s+${asvTok})\\b`, "i").test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "NEW_ASV", priority: prio };
  }
  if (new RegExp(`\\b(?:(?:cancelled|canceled|churned|lost)\\s+${asvTok}|${asvTok}\\s+(?:cancellations?|churn|attrition))\\b`, "i").test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "CHURN_ASV", priority: prio };
  }
  if (new RegExp(`\\b(?:${asvTok}\\s+(?:fx|m&a|acquisitions?|other\\s+adjustments?|net\\s+other)|(?:fx|m&a)\\s+(?:impact\\s+on\\s+)?${asvTok})\\b`, "i").test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "OTHER_ASV", priority: prio };
  }
  if (new RegExp(`\\b(?:(?:ending|end\\.?|total)\\s+${asvTok}|^${asvTok}$)\\b`, "i").test(lClean) && !/\b(?:beginning|opening|beg\.?|new|churn|cancel|per\s+client|retention)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "END_ASV", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
  }

  const isClientCostGuard = /\b(?:costs?|expenses?|revenues?|sales|fees?|asv\b|acv\b|arpc\b|per\s+client|retention|renewal)\b/i.test(lClean);
  if (!isClientCostGuard && !hasMoneyScaleMarker && !hasPctMarker && !hasBpsMarker && !isGrowthOrChange) {
    if (/\b(?:beginning|opening|beg\.?)\s+(?:total\s+)?(?:clients?|subscribers?|users?|seats?|institutional\s+clients?)\b/i.test(lClean)) {
      return { key: "BEG_CLIENTS", priority: prio };
    }
    if (/\b(?:new\s+(?:clients?|subscribers?|users?|seats?)(?:\s+added)?|(?:client|subscriber|user)\s+additions?)\b/i.test(lClean)) {
      return { key: "CLIENT_ADDS", priority: prio };
    }
    if (/\b(?:(?:churned|cancelled|lost)\s+(?:clients?|subscribers?|users?|seats?)|(?:client|subscriber|user)\s+(?:churn|cancellations?|attrition))\b/i.test(lClean)) {
      return { key: "CLIENT_CHURN", priority: prio };
    }
    if (/\b(?:(?:ending|end\.?|total)\s+(?:active\s+|institutional\s+)?(?:clients?|subscribers?|users?|seats?)|(?:client|user)\s+count)\b/i.test(lClean) && !/\b(?:beginning|opening|beg\.?|new|churn|additions?)\b/i.test(lClean)) {
      return { key: "END_CLIENTS", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
    }
  }

  // 3. Ratings Rated Debt Issuance Volume & Index-Linked ETF/Benchmark AUM
  const isNotVolumeOrAum = /\b(?:revenues?|sales?|fees?|income|costs?|expenses?|yield|bps|rate)\b/i.test(lClean);
  if (!isNotVolumeOrAum && /\b(?:(?:rated\s+|total\s+)?(?:corporate\s+|global\s+)?debt\s+issuance(?:\s+volume)?|rated\s+issuance\s+volume)\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !isGrowthOrChange) {
    return { key: "ISSUANCE_VOLUME", priority: prio };
  }
  if (!isNotVolumeOrAum && /\b(?:(?:etf\s+|equity\s+)?(?:aum|assets?\s+under\s+management)\s+(?:linked\s+to|benchmarked\s+to|tracking)\s+(?:(?:msci|s&p)\s+)?(?:equity\s+)?(?:index(?:es)?|indices)|index[- ]linked\s+(?:etf\s+)?aum|average\s+aum\s+in\s+etfs?\s+linked\s+to\s+(?:(?:msci|s&p)\s+)?(?:equity\s+)?(?:index(?:es)?|indices))\b/i.test(lClean) && !hasPctMarker && !hasBpsMarker && !isGrowthOrChange) {
    return { key: "INDEX_LINKED_AUM", priority: prio };
  }

  // 4. Cost of Services / Data (before Revenue!)
  if (/\b(?:cost\s+of\s+(?:services?|revenues?|sales?|data|information|operations?)|\bcogs\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "COST_OF_SERVICES", priority: isNonGaap ? 1 : isTotal ? 3 : 2 };
  }

  // 5. Revenue Mix Streams & Total Revenue
  const isNonRevGuard = /\b(?:cost\s+of|profit|margin|income|ebit|ebitda|expense|sg&a|mix|share|per\s+client|per\s+seat|arpc|retention|renewal|yield|volume|aum|asv\b|acv\b)\b/i.test(lClean);
  if (!isNonRevGuard && !hasPctMarker && !hasBpsMarker && !isGrowthOrChange) {
    if (
      !isSegmentOrNonOp &&
      !isMemoOrSubItem &&
      /\b(?:total\s+(?:consolidated\s+)?(?:net\s+|operating\s+)?(?:revenues?|sales)|consolidated\s+(?:net\s+|operating\s+)?(?:revenues?|sales)|^(?:total\s+)?(?:net\s+|operating\s+)?revenues?$)\b/i.test(lClean) &&
      !/\b(?:recurring|subscription|transactional|transaction|non[- ]?recurring|issuance|asset[- ]based|index|other)\b/i.test(l)
    ) {
      return { key: "TOTAL_REVENUE", priority: isNonGaap ? 1 : isConsolidated ? 4 : isTotal ? 3 : prio };
    }
    if (!isMemoOrSubItem && !/\bnon[- ]?recurring\b/i.test(lClean) && /\b(?:(?:recurring|subscription|non[- ]?transaction(?:al)?|surveillance|data\s+and\s+analytics\s+subscription)\s+(?:revenues?|sales|fees?))\b/i.test(lClean)) {
      return { key: "RECURRING_REV", priority: prio, additive: !isTotal };
    }
    if (!isMemoOrSubItem && /\b(?:(?:transactional|transaction|non[- ]?recurring|ratings?\s+issuance|debt\s+issuance)\s+(?:revenues?|sales|fees?))\b/i.test(lClean)) {
      return { key: "TRANSACTIONAL_REV", priority: prio, additive: !isTotal };
    }
    if (!isMemoOrSubItem && /\b(?:asset[- ]based\s+(?:fee\s+)?(?:revenues?|fees?)|index\s+asset[- ]based\s+(?:revenues?|fees?)|aum[- ]linked\s+(?:index\s+)?(?:revenues?|fees?))\b/i.test(lClean)) {
      return { key: "ASSET_BASED_REV", priority: prio, additive: !isTotal };
    }
    if (!isMemoOrSubItem && /\b(?:other\s+(?:operating\s+|service\s+|data\s+)?(?:revenues?|fees?)|licensing\s+and\s+other\s+revenues?)\b/i.test(lClean)) {
      return { key: "OTHER_REV", priority: prio, additive: !isTotal };
    }
  }

  // 6. Gross Profit, OpEx (SG&A, Tech/R&D, D&A, SBC, Other OpEx), EBIT, Adj. EBITDA, Adj. Net Income, Cash Flow & Net Debt
  if (!isSegmentOrNonOp && /\b(?:^(?:total\s+|consolidated\s+)?gross\s+profit$)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "GROSS_PROFIT", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
  }
  if (/\b(?:(?:adjusted\s+|adj\.?\s+)?(?:sg&a|selling,?\s+general\s+(?:and|&)\s+administrative|general\s+(?:and|&)\s+administrative|selling\s+(?:and|&)\s+general\s+expenses?|operating\s+(?:and|&)\s+administrative)(?:\s+(?:expenses?|costs?))?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:ratio|%)\b/i.test(l)) {
    const isAdj = /\b(?:adjusted|adj\.?|non[- ]gaap)\b/i.test(lClean);
    return { key: "SGA_EXPENSE", priority: isNonGaap || isAdj ? 1 : prio };
  }
  if (/\b(?:(?:research\s+(?:and|&)\s+development|\br&d\b|technology\s+(?:and|&)\s+(?:product\s+)?development|product\s+development)(?:\s+(?:expenses?|costs?))?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "TECH_RD_EXPENSE", priority: prio };
  }
  if (!isMemoOrSubItem && /\b(?:depreciation(?:\s+(?:and|&)\s+amortization)?|\bd&a\b|amortization\s+of\s+(?:acquired\s+)?intangible(?:\s+assets?)?s?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:accumulated|ebitda)\b/i.test(l)) {
    return { key: "DA_EXPENSE", priority: prio, additive: !isTotal };
  }
  if (/\b(?:(?:stock|share)[- ]based\s+compensation|\bsbc\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "SBC_EXPENSE", priority: prio };
  }
  if (!isMemoOrSubItem && /\b(?:restructuring(?:\s+(?:costs?|charges?|expenses?))?|acquisition[- ]related\s+(?:costs?|expenses?)|other\s+operating\s+(?:expenses?|costs?|charges?))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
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
    /\b(?:(?:total|gross)\s+(?:debt|borrowings))\b/i.test(lClean) &&
    !hasPctMarker &&
    !isGrowthOrChange &&
    !/\b(?:ebitda|leverage|service|issuance\s+of|repayment|net\s+debt)\b/i.test(l) &&
    (!/\bnet\b/i.test(l) || /\bnet\s+of\s+(?:unamortized|debt\s+issuance|deferred|discount)/i.test(l))
  ) {
    return { key: "TOTAL_DEBT", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
  }
  if (/\b(?:cash\s+and\s+cash\s+equivalents?|unrestricted\s+cash|\bcash\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:flow|operating|free|provided|used|paid|restricted|beginning|ending|opening|closing|start\s+of|end\s+of|change\s+in|balance\s+at|taxes?|interest|bonus|dividends?|financing|acquisition|settlement)\b/i.test(l)) {
    return { key: "CASH_EQUIV", priority: prio };
  }

  return null;
}

const PCT_KEYS = new Set<InfoSvcKey>([
  "RECURRING_MIX_PCT",
  "RETENTION_RATE_PCT",
  "GROSS_MARGIN_PCT",
  "EBIT_MARGIN_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "FCF_MARGIN_PCT",
  "FCF_CONVERSION_PCT",
]);
const BPS_KEYS = new Set<InfoSvcKey>([
  "ISSUANCE_YIELD_BPS",
  "INDEX_FEE_BPS",
]);
const MONEY_KEYS = new Set<InfoSvcKey>([
  "BEG_ASV",
  "NEW_ASV",
  "CHURN_ASV",
  "OTHER_ASV",
  "END_ASV",
  "RECURRING_REV",
  "TRANSACTIONAL_REV",
  "ASSET_BASED_REV",
  "OTHER_REV",
  "TOTAL_REVENUE",
  "ISSUANCE_VOLUME",
  "INDEX_LINKED_AUM",
  "COST_OF_SERVICES",
  "GROSS_PROFIT",
  "SGA_EXPENSE",
  "TECH_RD_EXPENSE",
  "DA_EXPENSE",
  "SBC_EXPENSE",
  "OTHER_OPEX",
  "EBIT",
  "ADJ_EBITDA",
  "ADJ_NET_INCOME",
  "OCF",
  "CAPEX",
  "FCF",
  "TOTAL_DEBT",
  "CASH_EQUIV",
  "NET_DEBT",
]);
const COUNT_KEYS = new Set<InfoSvcKey>([
  "BEG_CLIENTS",
  "CLIENT_ADDS",
  "CLIENT_CHURN",
  "END_CLIENTS",
]);
const CORE_INFOSVC_KEYS = new Set<InfoSvcKey>([
  "BEG_ASV",
  "END_ASV",
  "RECURRING_REV",
  "TRANSACTIONAL_REV",
  "ASSET_BASED_REV",
  "RECURRING_MIX_PCT",
  "RETENTION_RATE_PCT",
  "ISSUANCE_VOLUME",
  "ISSUANCE_YIELD_BPS",
  "INDEX_LINKED_AUM",
  "INDEX_FEE_BPS",
  "ARPC",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedInfoSvcRow;
  sectionMoneyScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonInfoServicesSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitBanner =
    /\b(?:s&p\s+global|spgi\b|moody'?s|msci\b|verisk|factset|relx\b|wolters\s+kluwer|thomson\s+reuters|fair\s+isaac|fico\b|equifax|transunion|experian|morningstar|costar\s+group|gartner|dun\s+(?:&|and)\s+bradstreet|d&b\b|lseg\b|credit\s+rating\s+agenc|credit\s+bureau|information\s+services|financial\s+index|market\s+intelligence)\b/i.test(
      combined,
    );
  const distinctCoreKeys = new Set(rows.filter((r) => CORE_INFOSVC_KEYS.has(r.classified.key)).map((r) => r.classified.key));
  const hasSignatureInfoKey =
    distinctCoreKeys.has("BEG_ASV") ||
    distinctCoreKeys.has("END_ASV") ||
    distinctCoreKeys.has("ISSUANCE_VOLUME") ||
    distinctCoreKeys.has("ISSUANCE_YIELD_BPS") ||
    distinctCoreKeys.has("INDEX_LINKED_AUM") ||
    distinctCoreKeys.has("INDEX_FEE_BPS");
  const hasTrueKey = hasSignatureInfoKey || (hasExplicitBanner && distinctCoreKeys.size >= 1) || distinctCoreKeys.size >= 2;
  const isHardOtherSector =
    /\b(?:revpar\b|hotel\s+adr\b|\badr\s*(?:\(|\/|per\s+room)|average\s+daily\s+rate\b|available\s+room|\bffo\b|\baffo\b|same[- ]store\s+noi|homes?\s+delivered|optioned\s+lots?|active\s+selling\s+communities|containerboard|mill\s+operating\s+rate|occ\s+fiber|basic\s+lease\s+rents?|flight\s+equipment|prasm\b|rasm\b|casm\b|carloads?\b|time\s+charter\s+equivalent|\btce\b|cet1\b|basel\s*iii|1940\s+act|pik\s+interest|capacity\s+factor|\bcafd\b|\bbess\b|bioreactor|pull[- ]through|gross[- ]to[- ]net|\bgtn\b|rnpv\b|pue\b|critical\s+it\s+load|crack\s+spread|proved\s+reserves|tvpi\b|moic\b|(?:wireless|mobile|postpaid|prepaid|telecom|broadband|subscriber)\s+arpu\b|lvmh|herm[eè]s|richemont|kering|lululemon|nike\b|dtc\s+penetration|mcdonald'?s|starbucks|chipotle|domino'?s|yum!\s+brands|systemwide\s+sales|average\s+unit\s+volume|\bauv\b|franchise\s+royalt|restaurant[- ]level|walmart|costco|kroger|cvs\s+health|walgreens|couche[- ]tard|casey'?s|prescriptions?\s+filled|fuel\s+gallons?\s+sold|autonation|lithia|penske|carmax|carvana|autozone|floor\s*plan\s+interest|new\s+vehicle\s+gpu|magic\s+number|cac\s+payback)\b/i.test(
      allDataText,
    );
  const isSoftOtherSector =
    !hasExplicitBanner &&
    !hasSignatureInfoKey &&
    /\b(?:combined\s+ratio|\bndr\b|\bgrr\b|net\s+inflows?|net\s+flows?|redemptions?|management\s+fees?|blackrock|t\.\s*rowe|cme\s+group|nasdaq|intercontinental\s+exchange|average\s+daily\s+volume|avg\.?\s+daily\s+volume|open\s+interest|clearing\s+(?:and|&)\s+transaction|annual\s+recurring\s+revenue|\barr\b|net\s+dollar\s+retention|billable\s+hours|consultant\s+utilization)\b/i.test(
      allDataText,
    );
  if (isHardOtherSector || isSoftOtherSector) return true;
  if (!hasExplicitBanner && !hasTrueKey) return true;
  if (!hasTrueKey && !(hasExplicitBanner && rows.length >= 2)) return true;
  return false;
}

export function runInfoServicesRatingsAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: InfoSvcAuditOptions,
): InfoSvcAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: InfoSvcAuditCheck[] = [];
  const schedule: InfoSvcPeriodSchedule[] = [];

  const userMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const userCcy = opts?.currency ? opts.currency.trim().toUpperCase() : undefined;
  let workbookCurrency = userCcy ?? "USD";
  let currencyDetected = Boolean(userCcy);

  const sheets = input.xlsxModel?.sheets ?? [];
  if (sheets.length === 0) {
    return {
      sourceName,
      currency: workbookCurrency,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        standardLabel: "Institutional B2B Information Services, Credit Rating Agencies, Credit Bureaus & Financial Index Providers",
        periodCount: 0,
        latestCurrency: workbookCurrency,
      },
      schedule: [],
      checks: [],
      warnings: ["No spreadsheet workbook provided for B2B Information Services & Credit Ratings audit."],
    };
  }

  let checkCounter = 0;

  for (const sheet of sheets) {
    const maxRow = Math.min(sheet.rowCount, 400);
    const maxCol = Math.min(sheet.colCount, 40);

    let headerRow = -1;
    let labelCol = 1;
    let periodCols: Array<{ col: number; label: string }> = [];

    for (let r = 1; r <= Math.min(maxRow, 25); r++) {
      const found: Array<{ col: number; label: string }> = [];
      for (let c = 1; c <= maxCol; c++) {
        const txt = getRowString(sheet, r, c);
        if (isPeriodHeader(txt)) found.push({ col: c, label: txt });
      }
      if (found.length >= 1) {
        headerRow = r;
        periodCols = found;
        const firstPeriodCol = found[0]!.col;
        let bestLc = 1;
        let bestCnt = -1;
        for (let lc = 1; lc < firstPeriodCol; lc++) {
          let cnt = 0;
          for (let dr = r + 1; dr <= Math.min(maxRow, r + 40); dr++) {
            const s = getRowString(sheet, dr, lc);
            if (s && /[A-Za-z]/.test(s)) cnt++;
          }
          if (cnt > bestCnt) {
            bestCnt = cnt;
            bestLc = lc;
          }
        }
        labelCol = bestLc;
        break;
      }
    }
    if (headerRow === -1 || periodCols.length === 0) continue;

    const bannerParts: string[] = [];
    for (let r = 1; r <= headerRow; r++) {
      for (let c = 1; c <= Math.min(maxCol, 8); c++) {
        const s = getRowString(sheet, r, c);
        if (s) bannerParts.push(s);
      }
    }
    const bannerText = bannerParts.join(" ");
    const baseMoneyScale = inferMoneyScaleFromText(bannerText) ?? 1;
    const bannerCcy = inferCurrencyFromText(bannerText) ?? inferCurrencyFromText(sheet.name);

    const extractedRows: ExtractedRow[] = [];
    const numericDataLabelParts: string[] = [];
    let curSectionMoneyScale = baseMoneyScale;
    let curSectionCcy = userCcy ?? bannerCcy ?? "USD";

    for (let r = headerRow + 1; r <= maxRow; r++) {
      const label = getRowString(sheet, r, labelCol);
      if (!label) continue;
      let hasDataCell = false;
      for (const pc of periodCols) {
        const cell = sheet.cells.get(`${colToLetter(pc.col)}${r}`);
        const ev = cellEffectiveValue(cell);
        if (ev !== undefined && ev !== null && String(ev).trim() !== "") {
          hasDataCell = true;
          break;
        }
      }
      if (!hasDataCell) {
        const secScale = inferMoneyScaleFromText(label);
        if (secScale !== undefined) curSectionMoneyScale = secScale;
        const secCcy = inferCurrencyFromText(label);
        if (secCcy && !userCcy) curSectionCcy = secCcy;
        continue;
      }
      numericDataLabelParts.push(label);
      const classified = classifyInfoSvcRow(label);
      if (!classified) continue;
      extractedRows.push({
        row: r,
        label,
        classified,
        sectionMoneyScale: curSectionMoneyScale,
        sectionCcy: curSectionCcy,
      });
    }

    if (extractedRows.length === 0) continue;
    if (isNonInfoServicesSheet(sheet.name, bannerText, extractedRows, numericDataLabelParts.join(" "))) continue;

    const rowLabelCcyVotes = new Map<string, number>();
    for (const er of extractedRows) {
      if (!MONEY_KEYS.has(er.classified.key) && er.classified.key !== "ARPC") continue;
      const rc = inferCurrencyFromText(er.label);
      if (rc) rowLabelCcyVotes.set(rc, (rowLabelCcyVotes.get(rc) ?? 0) + 1);
    }
    let consensusCcy = bannerCcy;
    if (!consensusCcy && rowLabelCcyVotes.size === 1) {
      consensusCcy = [...rowLabelCcyVotes.keys()][0];
    }
    const finalSheetCcy = userCcy ?? consensusCcy ?? "USD";
    if (!currencyDetected && finalSheetCcy !== "USD") {
      workbookCurrency = finalSheetCcy;
      currencyDetected = true;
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
    const isCreditBureauPeer = /\b(?:equifax|efx\b|transunion|tru\b|experian|expn\b|dun\s+(?:&|and)\s+bradstreet|d&b\b|credit\s+bureau)\b/i.test(sheetHeaderText);

    const keyUsesWholePct = new Map<InfoSvcKey, boolean>();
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
    const prevSeriesEndAsv = new Map<string, { value: number; ccy: string; period: string; pInfo: PeriodKindInfo; ref: InfoSvcCellRef }>();
    const prevSeriesEndClients = new Map<string, { value: number; period: string; pInfo: PeriodKindInfo; ref: InfoSvcCellRef }>();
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
        ref: InfoSvcCellRef;
        extraRefs?: InfoSvcCellRef[];
        priority: number;
        scale: number;
        ccy: string;
        additive?: boolean;
      }

      const vals = new Map<InfoSvcKey, ValEntry>();
      const errKeys = new Map<InfoSvcKey, { code: string; ref: InfoSvcCellRef; priority: number }>();
      const additiveCcyMismatches: Array<{ key: InfoSvcKey; refs: InfoSvcCellRef[]; ccys: Set<string> }> = [];

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: InfoSvcCellRef = { sheet: sheet.name, address: addr, label: er.label };
        const ec = cellErrorCode(cell);
        if (ec) {
          const prevErr = errKeys.get(er.classified.key);
          if (!prevErr || er.classified.priority > prevErr.priority) {
            errKeys.set(er.classified.key, { code: ec, ref, priority: er.classified.priority });
          }
          continue;
        }
        const key = er.classified.key;
        const useEuForKey =
          isEuLocale &&
          !PCT_KEYS.has(key) &&
          !BPS_KEYS.has(key) &&
          !COUNT_KEYS.has(key) &&
          key !== "ARPC" &&
          key !== "NET_LEVERAGE_X";
        const parsed = parseNumericWithCurrency(cell, useEuForKey);
        if (parsed.value === undefined) continue;

        let v = parsed.value;
        let usedScale = 1;

        if (PCT_KEYS.has(key)) {
          if (parsed.hadBps || /\bbps\b/i.test(er.label)) v = v / 10000;
          else if (parsed.hadPercentSign) v = v / 100;
          else if (!parsed.hadMultipleX && !cellHasRealPercentFmt(cell) && keyUsesWholePct.get(key)) v = v / 100;
        } else if (BPS_KEYS.has(key)) {
          // Canonical unit for BPS_KEYS is basis points (e.g. 2.5 bps = 0.00025)!
          if (!parsed.hadBps) {
            if (cellHasRealPercentFmt(cell) && !parsed.hadPercentSign) {
              v = parsed.value * 10000;
            } else if (parsed.hadPercentSign || /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b/i.test(er.label)) {
              v = v * 100;
            }
          }
        } else if (key === "ARPC") {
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
          .filter(([k]) => MONEY_KEYS.has(k) || k === "ARPC")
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
        unit: InfoSvcCheckUnit,
        status: InfoSvcCheckStatus,
        detail: string,
        refs: InfoSvcCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        if (status === "FAIL") periodFailedKeys.add(accountKey);
        checkCounter++;
        checks.push({
          id: `INFO-${checkCounter}`,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: InfoSvcCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "INFO_CURRENCY_MISMATCH",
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
          `INFO_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const entryRefs = (e: ValEntry): InfoSvcCellRef[] => [e.ref, ...(e.extraRefs ?? [])];
      const additiveMismatchKeys = new Set<InfoSvcKey>();
      for (const mm of additiveCcyMismatches) {
        additiveMismatchKeys.add(mm.key);
        const ccyList = [...mm.ccys].join(" vs ");
        pushCheck(
          "INFO_CURRENCY_MISMATCH",
          `Currency Mismatch in ${mm.key.replace(/_/g, " ")} (${pc.label})`,
          "Single currency",
          ccyList,
          "CURRENCY",
          "FAIL",
          `Cannot sum additive ${mm.key.replace(/_/g, " ")} rows across mismatched currencies (${ccyList}) without explicit FX conversion.`,
          mm.refs,
        );
      }

      const begAsvE = vals.get("BEG_ASV");
      const newAsvE = vals.get("NEW_ASV");
      const churnAsvE = vals.get("CHURN_ASV");
      const otherAsvE = vals.get("OTHER_ASV");
      const endAsvE = vals.get("END_ASV");
      const begCliE = vals.get("BEG_CLIENTS");
      const addCliE = vals.get("CLIENT_ADDS");
      const churnCliE = vals.get("CLIENT_CHURN");
      const endCliE = vals.get("END_CLIENTS");
      const recRevE = vals.get("RECURRING_REV");
      const txnRevE = vals.get("TRANSACTIONAL_REV");
      const abRevE = vals.get("ASSET_BASED_REV");
      const othRevE = vals.get("OTHER_REV");
      const totRevE = vals.get("TOTAL_REVENUE");
      const recMixE = vals.get("RECURRING_MIX_PCT");
      const retRateE = vals.get("RETENTION_RATE_PCT");
      const issVolE = vals.get("ISSUANCE_VOLUME");
      const issYieldE = vals.get("ISSUANCE_YIELD_BPS");
      const idxAumE = vals.get("INDEX_LINKED_AUM");
      const idxFeeE = vals.get("INDEX_FEE_BPS");
      const arpcE = vals.get("ARPC");
      const cosE = vals.get("COST_OF_SERVICES");
      const gpE = vals.get("GROSS_PROFIT");
      const gmE = vals.get("GROSS_MARGIN_PCT");
      const sgaE = vals.get("SGA_EXPENSE");
      const techRdE = vals.get("TECH_RD_EXPENSE");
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
      const debtE = vals.get("TOTAL_DEBT");
      const cashE = vals.get("CASH_EQUIV");
      const netDebtE = vals.get("NET_DEBT");
      const netLevE = vals.get("NET_LEVERAGE_X");

      const expenseOutflow = (e: ValEntry) => (e.value < 0 ? -e.value : e.value);

      const periodMaxMoneyScale = Math.max(
        baseMoneyScale,
        ...[...vals.entries()].filter(([k]) => MONEY_KEYS.has(k)).map(([, ve]) => ve.scale),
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
      let begCliInv = false;
      let endCliInv = false;
      let totRevInv = false;
      let gmInv = false;
      let retInv = false;
      let debtInv = false;
      let cashInv = false;

      if (begCliE && begCliE.value < 0) {
        begCliInv = true;
        pushCheck("INFO_BEG_CLIENTS_DOMAIN_ERR", `Negative Beginning Client Count (${pc.label})`, ">= 0 clients", begCliE.value, "CLIENTS", "FAIL", `Beginning client count cannot be negative.`, [begCliE.ref]);
      }
      if (endCliE && endCliE.value < 0) {
        endCliInv = true;
        pushCheck("INFO_CLIENTS_DOMAIN_ERR", `Negative Ending Client Count (${pc.label})`, ">= 0 clients", endCliE.value, "CLIENTS", "FAIL", `Ending client count cannot be negative.`, [endCliE.ref]);
      }
      if (totRevE && totRevE.value <= 0) {
        totRevInv = true;
        pushCheck("INFO_REV_DOMAIN_ERR", `Non-Positive Total Revenue (${pc.label})`, "> 0", totRevE.value, "CURRENCY", "FAIL", `Total Information Services Revenue must be positive.`, [totRevE.ref], undefined, totRevE.ccy);
      }
      if (gmE && gmE.value > 1.0) {
        gmInv = true;
        pushCheck("INFO_GM_DOMAIN_ERR", `Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(1)}%) cannot exceed 100.0%.`, [gmE.ref]);
      }
      const isNetRetentionRow = Boolean(retRateE && /\b(?:net\s+(?:dollar\s+|revenue\s+|asv\s+|acv\s+)?retention|nrr\b|ndr\b)\b/i.test(retRateE.ref.label ?? ""));
      const maxRetBound = isNetRetentionRow ? 2.0 : 1.0;
      if (retRateE && (retRateE.value < 0 || retRateE.value > maxRetBound)) {
        retInv = true;
        pushCheck(
          "INFO_RETENTION_DOMAIN_ERR",
          `Retention Rate Out of Bounds (${pc.label})`,
          `0.00% .. ${(maxRetBound * 100).toFixed(2)}%`,
          retRateE.value,
          "PERCENT",
          "FAIL",
          `Client / Subscription Retention Rate (${(retRateE.value * 100).toFixed(1)}%) is outside [0%, ${(maxRetBound * 100).toFixed(0)}%].`,
          [retRateE.ref],
        );
      }
      if (debtE && debtE.value < 0) {
        debtInv = true;
        pushCheck("INFO_DEBT_DOMAIN_ERR", `Negative Total Debt (${pc.label})`, ">= 0", debtE.value, "CURRENCY", "FAIL", `Total Debt cannot be negative.`, [debtE.ref], undefined, debtE.ccy);
      }
      if (cashE && cashE.value < 0) {
        cashInv = true;
        pushCheck("INFO_CASH_DOMAIN_ERR", `Negative Cash / Bank Overdraft (${pc.label})`, ">= 0", cashE.value, "CURRENCY", "FAIL", `Cash (${formatInfoSvcMoney(cashE.value, cashE.ccy)}) is negative (bank overdraft).`, [cashE.ref], undefined, cashE.ccy);
      }
      if (ebitdaE && ebitdaE.value <= 0 && netLevE && netLevE.value !== 0) {
        pushCheck("INFO_NET_LEVERAGE_DOMAIN_ERR", `Net Leverage Reported on Non-Positive EBITDA (${pc.label})`, "N/M (EBITDA <= 0)", netLevE.value, "MULTIPLE", "FAIL", `Reported Net Leverage (${netLevE.value.toFixed(2)}x) is economically meaningless (N/M) when Adjusted EBITDA is non-positive.`, [ebitdaE.ref, netLevE.ref]);
      }

      const seriesKey = pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H" ? pInfo.kind : undefined;

      // 1. ASV / ACV / Run-Rate Rollforward & Carryforward
      if (begAsvE && newAsvE && churnAsvE && endAsvE) {
        const asvEntries = [begAsvE, newAsvE, churnAsvE, ...(otherAsvE ? [otherAsvE] : []), endAsvE];
        if (!hasCurrencyMismatch("ASV / Run-Rate Rollforward", "CURRENCY", asvEntries)) {
          const othVal = otherAsvE ? otherAsvE.value : 0;
          const expEnd = begAsvE.value + newAsvE.value - Math.abs(churnAsvE.value) + othVal;
          const diff = endAsvE.value - expEnd;
          const tol = localMoneyTol(...asvEntries);
          pushCheck(
            "INFO_ASV_ROLLFORWARD",
            `ASV / ACV Subscription Run-Rate Rollforward (Beg + New − Churn${otherAsvE ? " + FX/M&A" : ""}) (${pc.label})`,
            expEnd,
            endAsvE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Beg ASV (${formatInfoSvcMoney(begAsvE.value, endAsvE.ccy)}) + New (${formatInfoSvcMoney(newAsvE.value, endAsvE.ccy)}) − Churn (${formatInfoSvcMoney(Math.abs(churnAsvE.value), endAsvE.ccy)})${otherAsvE ? ` + Other (${formatInfoSvcMoney(othVal, endAsvE.ccy)})` : ""} = ${formatInfoSvcMoney(expEnd, endAsvE.ccy)} vs Ending ASV ${formatInfoSvcMoney(endAsvE.value, endAsvE.ccy)}.`,
            asvEntries.map((e) => e.ref),
            diff,
            endAsvE.ccy,
          );
        }
      }
      const prevAsv = seriesKey ? prevSeriesEndAsv.get(seriesKey) : undefined;
      if (prevAsv && begAsvE && prevAsv.ccy === begAsvE.ccy && isConsecutivePeriod(prevAsv.pInfo, pInfo)) {
        const diff = begAsvE.value - prevAsv.value;
        const tol = localMoneyTol(begAsvE);
        pushCheck(
          "INFO_ASV_CARRYFORWARD",
          `ASV / ACV Run-Rate Carryforward (${prevAsv.period} End → ${pc.label} Beg)`,
          prevAsv.value,
          begAsvE.value,
          "CURRENCY",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `${prevAsv.period} Ending ASV (${formatInfoSvcMoney(prevAsv.value, begAsvE.ccy)}) vs ${pc.label} Beginning ASV (${formatInfoSvcMoney(begAsvE.value, begAsvE.ccy)}).`,
          [prevAsv.ref, begAsvE.ref],
          diff,
          begAsvE.ccy,
        );
      }
      if (seriesKey && endAsvE) {
        prevSeriesEndAsv.set(seriesKey, { value: endAsvE.value, ccy: endAsvE.ccy, period: pc.label, pInfo, ref: endAsvE.ref });
      }

      // 2. Client / Subscriber Count Rollforward & Carryforward
      if (begCliE && !begCliInv && addCliE && churnCliE && endCliE && !endCliInv) {
        const expEndCli = begCliE.value + addCliE.value - Math.abs(churnCliE.value);
        const diff = endCliE.value - expEndCli;
        pushCheck(
          "INFO_CLIENT_ROLLFORWARD",
          `Client / Subscriber Count Rollforward (Beg + Adds − Churn) (${pc.label})`,
          expEndCli,
          endCliE.value,
          "CLIENTS",
          Math.abs(diff) <= 0.01 ? "PASS" : "FAIL",
          `Beg Clients (${begCliE.value.toLocaleString("en-US")}) + Adds (${addCliE.value.toLocaleString("en-US")}) − Churn (${Math.abs(churnCliE.value).toLocaleString("en-US")}) = ${expEndCli.toLocaleString("en-US")} vs Ending Clients ${endCliE.value.toLocaleString("en-US")}.`,
          [begCliE.ref, addCliE.ref, churnCliE.ref, endCliE.ref],
          diff,
        );
      }
      const prevCli = seriesKey ? prevSeriesEndClients.get(seriesKey) : undefined;
      if (prevCli && begCliE && !begCliInv && isConsecutivePeriod(prevCli.pInfo, pInfo)) {
        const diff = begCliE.value - prevCli.value;
        pushCheck(
          "INFO_CLIENT_CARRYFORWARD",
          `Client Count Carryforward (${prevCli.period} End → ${pc.label} Beg)`,
          prevCli.value,
          begCliE.value,
          "CLIENTS",
          Math.abs(diff) <= 0.01 ? "PASS" : "FAIL",
          `${prevCli.period} Ending Clients (${prevCli.value.toLocaleString("en-US")}) vs ${pc.label} Beginning Clients (${begCliE.value.toLocaleString("en-US")}).`,
          [prevCli.ref, begCliE.ref],
          diff,
        );
      }
      if (seriesKey && endCliE && !endCliInv) {
        prevSeriesEndClients.set(seriesKey, { value: endCliE.value, period: pc.label, pInfo, ref: endCliE.ref });
      }

      // 3. Revenue Mix Bridge & Recurring Mix % Proof
      const hasAdditiveRevCcyMismatch =
        additiveMismatchKeys.has("RECURRING_REV") ||
        additiveMismatchKeys.has("TRANSACTIONAL_REV") ||
        additiveMismatchKeys.has("ASSET_BASED_REV") ||
        additiveMismatchKeys.has("OTHER_REV");
      const revParts = [recRevE, txnRevE, abRevE, othRevE].filter((x): x is ValEntry => Boolean(x));
      if (totRevE && !totRevInv && revParts.length >= 2 && !hasAdditiveRevCcyMismatch) {
        if (!hasCurrencyMismatch("Information Services Revenue Mix", "CURRENCY", [...revParts, totRevE])) {
          const expRev = revParts.reduce((s, e) => s + e.value, 0);
          const diff = totRevE.value - expRev;
          const tol = localMoneyTol(...revParts, totRevE);
          pushCheck(
            "INFO_REV_MIX_PROOF",
            `Revenue Mix Bridge (Recurring + Transactional${abRevE ? " + Asset-Based" : ""}${othRevE ? " + Other" : ""}) (${pc.label})`,
            expRev,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of revenue streams = ${formatInfoSvcMoney(expRev, totRevE.ccy)} vs Total Revenue ${formatInfoSvcMoney(totRevE.value, totRevE.ccy)}.`,
            [...revParts.flatMap((e) => entryRefs(e)), totRevE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (recRevE && totRevE && !totRevInv && recMixE && !additiveMismatchKeys.has("RECURRING_REV") && !additiveMismatchKeys.has("ASSET_BASED_REV")) {
        if (!hasCurrencyMismatch("Recurring Revenue Mix %", "PERCENT", [recRevE, totRevE])) {
          const expRecOnly = recRevE.value / totRevE.value;
          const expRecPlusAb = abRevE && abRevE.ccy === totRevE.ccy ? (recRevE.value + abRevE.value) / totRevE.value : undefined;
          const useWithAb = expRecPlusAb !== undefined && Math.abs(recMixE.value - expRecPlusAb) < Math.abs(recMixE.value - expRecOnly);
          const expMix = useWithAb ? expRecPlusAb! : expRecOnly;
          const diff = recMixE.value - expMix;
          pushCheck(
            "INFO_RECURRING_MIX_PROOF",
            `Recurring Revenue Mix Proof (${useWithAb ? "(Recurring + Asset-Based)" : "Recurring"} ÷ Total Revenue) (${pc.label})`,
            expMix,
            recMixE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `${useWithAb ? "Recurring + Asset-Based" : "Recurring"} / Total Revenue = ${(expMix * 100).toFixed(2)}% vs reported ${(recMixE.value * 100).toFixed(2)}%.`,
            [...entryRefs(recRevE), ...(useWithAb && abRevE ? entryRefs(abRevE) : []), totRevE.ref, recMixE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 4. Ratings Issuance Yield Proof (Volume × bps), Index Asset-Based Fee Proof (AUM × bps), ARPC & Retention Proof
      if (issVolE && issVolE.value > 0 && issYieldE && txnRevE && !additiveMismatchKeys.has("TRANSACTIONAL_REV")) {
        if (!hasCurrencyMismatch("Ratings Issuance Revenue", "CURRENCY", [issVolE, txnRevE])) {
          const expTxn = issVolE.value * (issYieldE.value / 10000);
          const diff = txnRevE.value - expTxn;
          const tol = Math.max(localMoneyTol(txnRevE), 0.015 * Math.abs(expTxn));
          pushCheck(
            "INFO_ISSUANCE_YIELD_PROOF",
            `Ratings Issuance Revenue Proof (Rated Debt Volume × Yield bps) (${pc.label})`,
            expTxn,
            txnRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Rated Issuance (${formatInfoSvcMoney(issVolE.value, txnRevE.ccy)}) × Yield (${issYieldE.value.toFixed(2)} bps) = ${formatInfoSvcMoney(expTxn, txnRevE.ccy)} vs Transaction Revenue ${formatInfoSvcMoney(txnRevE.value, txnRevE.ccy)}.`,
            [issVolE.ref, issYieldE.ref, ...entryRefs(txnRevE)],
            diff,
            txnRevE.ccy,
          );
        }
      }
      if (!isAmbiguousYtd && idxAumE && idxAumE.value > 0 && idxFeeE && abRevE && !additiveMismatchKeys.has("ASSET_BASED_REV")) {
        if (!hasCurrencyMismatch("Index Asset-Based Fee Revenue", "CURRENCY", [idxAumE, abRevE])) {
          let bestAb = { exp: (idxAumE.value * (idxFeeE.value / 10000)) / annFactors[0]!, af: annFactors[0]! };
          for (const af of annFactors) {
            const exp = (idxAumE.value * (idxFeeE.value / 10000)) / af;
            if (Math.abs(abRevE.value - exp) < Math.abs(abRevE.value - bestAb.exp)) bestAb = { exp, af };
          }
          const diff = abRevE.value - bestAb.exp;
          const tol = Math.max(localMoneyTol(abRevE), 0.015 * Math.abs(bestAb.exp));
          pushCheck(
            "INFO_INDEX_FEE_PROOF",
            `Index Asset-Based Fee Proof (Index-Linked AUM × Fee bps) (${pc.label})`,
            bestAb.exp,
            abRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Index-Linked AUM (${formatInfoSvcMoney(idxAumE.value, abRevE.ccy)}) × Fee (${idxFeeE.value.toFixed(2)} bps) = ${formatInfoSvcMoney(bestAb.exp, abRevE.ccy)} vs Asset-Based Fees ${formatInfoSvcMoney(abRevE.value, abRevE.ccy)}.`,
            [idxAumE.ref, idxFeeE.ref, ...entryRefs(abRevE)],
            diff,
            abRevE.ccy,
          );
        }
      }
      if (!isAmbiguousYtd && (endAsvE || (recRevE && !additiveMismatchKeys.has("RECURRING_REV"))) && endCliE && !endCliInv && endCliE.value > 0 && arpcE) {
        const arpcBases: Array<{ entry: ValEntry; isFlow: boolean; label: string }> = [];
        if (endAsvE) arpcBases.push({ entry: endAsvE, isFlow: false, label: "Ending ASV" });
        if (recRevE && !additiveMismatchKeys.has("RECURRING_REV")) arpcBases.push({ entry: recRevE, isFlow: true, label: "Recurring Rev" });
        if (!hasCurrencyMismatch("ARPC", "PER_CLIENT", [arpcBases[0]!.entry, arpcE])) {
          const avgCli = begCliE && !begCliInv && begCliE.value > 0 ? (begCliE.value + endCliE.value) / 2 : undefined;
          let bestArpc: { exp: number; useAvg: boolean; base: ValEntry; baseLabel: string } | undefined;
          for (const b of arpcBases) {
            if (b.entry.ccy !== arpcE.ccy) continue;
            const factors = b.isFlow ? annFactors : [1];
            for (const af of factors) {
              const cEnd = { exp: (b.entry.value * af) / endCliE.value, useAvg: false, base: b.entry, baseLabel: b.label };
              if (!bestArpc || Math.abs(arpcE.value - cEnd.exp) < Math.abs(arpcE.value - bestArpc.exp)) bestArpc = cEnd;
              if (avgCli) {
                const cAvg = { exp: (b.entry.value * af) / avgCli, useAvg: true, base: b.entry, baseLabel: b.label };
                if (Math.abs(arpcE.value - cAvg.exp) < Math.abs(arpcE.value - bestArpc.exp)) bestArpc = cAvg;
              }
            }
          }
          if (bestArpc) {
            const diff = arpcE.value - bestArpc.exp;
            const tol = Math.max(50, 0.015 * Math.abs(bestArpc.exp));
            pushCheck(
              "INFO_ARPC_PROOF",
              `Average Revenue / ASV per Client Proof (${bestArpc.baseLabel} ÷ ${bestArpc.useAvg ? "Avg " : ""}Clients) (${pc.label})`,
              bestArpc.exp,
              arpcE.value,
              "PER_CLIENT",
              Math.abs(diff) <= tol ? "PASS" : "FAIL",
              `${bestArpc.baseLabel} / ${bestArpc.useAvg ? `Avg Clients (${avgCli!.toFixed(0)})` : `Clients (${endCliE.value.toLocaleString("en-US")})`} = ${formatInfoSvcMoney(bestArpc.exp, arpcE.ccy)} vs reported ${formatInfoSvcMoney(arpcE.value, arpcE.ccy)}.`,
              [...entryRefs(bestArpc.base), ...(bestArpc.useAvg && begCliE ? [begCliE.ref] : []), endCliE.ref, arpcE.ref],
              diff,
              arpcE.ccy,
            );
          }
        }
      }
      if (retRateE && !retInv && !isNetRetentionRow && ((begAsvE && begAsvE.value > 0 && churnAsvE) || (begCliE && !begCliInv && begCliE.value > 0 && churnCliE))) {
        const retCands: Array<{ exp: number; desc: string; refs: InfoSvcCellRef[] }> = [];
        if (begAsvE && begAsvE.value > 0 && churnAsvE && begAsvE.ccy === churnAsvE.ccy) {
          retCands.push({
            exp: 1 - Math.abs(churnAsvE.value) / begAsvE.value,
            desc: `1 − Churn ASV / Beg ASV`,
            refs: [begAsvE.ref, churnAsvE.ref],
          });
        }
        if (begCliE && !begCliInv && begCliE.value > 0 && churnCliE) {
          retCands.push({
            exp: 1 - Math.abs(churnCliE.value) / begCliE.value,
            desc: `1 − Client Churn / Beg Clients`,
            refs: [begCliE.ref, churnCliE.ref],
          });
        }
        if (retCands.length > 0) {
          let best = retCands[0]!;
          for (const c of retCands) if (Math.abs(retRateE.value - c.exp) < Math.abs(retRateE.value - best.exp)) best = c;
          const diff = retRateE.value - best.exp;
          pushCheck(
            "INFO_RETENTION_PROOF",
            `Subscription / Client Retention Rate Proof (${best.desc}) (${pc.label})`,
            best.exp,
            retRateE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `${best.desc} = ${(best.exp * 100).toFixed(2)}% vs reported Retention ${(retRateE.value * 100).toFixed(2)}%.`,
            [...best.refs, retRateE.ref],
            diff,
          );
        }
      }

      // 5. Gross Profit Bridge, Gross Margin %, Operating Income (EBIT) Bridge & Margin %, Adj. EBITDA Bridge & Margin %
      if (totRevE && !totRevInv && cosE && gpE) {
        if (!hasCurrencyMismatch("Gross Profit Bridge", "CURRENCY", [totRevE, cosE, gpE])) {
          const effCos = expenseOutflow(cosE);
          const expGp = totRevE.value - effCos;
          const diff = gpE.value - expGp;
          const tol = localMoneyTol(totRevE, cosE, gpE);
          pushCheck(
            "INFO_GROSS_PROFIT_PROOF",
            `Gross Profit Bridge Proof (Total Revenue − Cost of Services) (${pc.label})`,
            expGp,
            gpE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Revenue (${formatInfoSvcMoney(totRevE.value, gpE.ccy)}) − Cost of Services (${formatInfoSvcMoney(effCos, gpE.ccy)}) = ${formatInfoSvcMoney(expGp, gpE.ccy)} vs Gross Profit ${formatInfoSvcMoney(gpE.value, gpE.ccy)}.`,
            [totRevE.ref, cosE.ref, gpE.ref],
            diff,
            gpE.ccy,
          );
        }
      }
      const effGpVal = gpE ? gpE.value : totRevE && cosE && totRevE.ccy === cosE.ccy ? totRevE.value - expenseOutflow(cosE) : undefined;
      if (totRevE && !totRevInv && gmE && !gmInv && (gpE || cosE)) {
        const gmEntries = [totRevE, ...(gpE ? [gpE] : [cosE!])];
        if (!hasCurrencyMismatch("Gross Margin", "PERCENT", gmEntries)) {
          const expGm = effGpVal! / totRevE.value;
          const diff = gmE.value - expGm;
          pushCheck(
            "INFO_GROSS_MARGIN_PROOF",
            `Gross Margin Proof (Gross Profit ÷ Total Revenue) (${pc.label})`,
            expGm,
            gmE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Gross Profit (${formatInfoSvcMoney(effGpVal!, totRevE.ccy)}) / Total Revenue (${formatInfoSvcMoney(totRevE.value, totRevE.ccy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
            [...gmEntries.map((e) => e.ref), gmE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      const sgaOutVal = sgaE ? expenseOutflow(sgaE) : undefined;
      const techRdOutVal = techRdE ? expenseOutflow(techRdE) : undefined;
      const daOutVal = daE ? expenseOutflow(daE) : undefined;
      const sbcOutVal = sbcE ? expenseOutflow(sbcE) : undefined;
      const hasSgaSignConflict = Boolean(cosE && cosE.value > 0 && sgaE && sgaE.value < 0);
      if (hasSgaSignConflict) {
        pushCheck(
          "INFO_SGA_SIGN_ERR",
          `Expense Sign-Convention Conflict on SG&A (${pc.label})`,
          ">= 0 (matching positive Cost of Services)",
          sgaE!.value,
          "CURRENCY",
          "FAIL",
          `SG&A (${formatInfoSvcMoney(sgaE!.value, sgaE!.ccy)}) is negative while Cost of Services (${formatInfoSvcMoney(cosE!.value, cosE!.ccy)}) is positive.`,
          [cosE!.ref, sgaE!.ref],
          undefined,
          sgaE!.ccy,
        );
      }
      const otherOpexSignedOutVal = otherOpexE
        ? sgaE && sgaE.value < 0 && !hasSgaSignConflict
          ? -otherOpexE.value
          : otherOpexE.value
        : undefined;

      if ((gpE || (totRevE && cosE)) && sgaE && ebitE) {
        const ebEntries = [
          ...(gpE ? [gpE] : [totRevE!, cosE!]),
          sgaE,
          ...(techRdE ? [techRdE] : []),
          ...(daE ? [daE] : []),
          ...(otherOpexE ? [otherOpexE] : []),
          ebitE,
        ];
        if (!hasCurrencyMismatch("Operating Income Bridge", "CURRENCY", ebEntries)) {
          const gpBase = gpE ? gpE.value : totRevE!.value - expenseOutflow(cosE!);
          const techDed = techRdOutVal ?? 0;
          const othDed = otherOpexSignedOutVal ?? 0;
          const techDesc = techRdOutVal !== undefined ? ` − Tech/R&D (${formatInfoSvcMoney(techRdOutVal, ebitE.ccy)})` : "";
          const othDesc = otherOpexSignedOutVal !== undefined
            ? otherOpexSignedOutVal < 0
              ? ` + Other Op Gain (${formatInfoSvcMoney(-otherOpexSignedOutVal, ebitE.ccy)})`
              : ` − Other OpEx (${formatInfoSvcMoney(otherOpexSignedOutVal, ebitE.ccy)})`
            : "";
          const candidates: Array<{ exp: number; desc: string; suffix: string }> = [
            {
              exp: gpBase - sgaOutVal! - techDed - othDed,
              desc: `Gross Profit (${formatInfoSvcMoney(gpBase, ebitE.ccy)}) − SG&A (${formatInfoSvcMoney(sgaOutVal!, ebitE.ccy)})${techDesc}${othDesc}`,
              suffix: `${techRdOutVal !== undefined ? " − Tech/R&D" : ""}${otherOpexSignedOutVal !== undefined ? " − Other OpEx" : ""}`,
            },
          ];
          if (daOutVal !== undefined) {
            candidates.push({
              exp: gpBase - sgaOutVal! - techDed - othDed - daOutVal,
              desc: `Gross Profit (${formatInfoSvcMoney(gpBase, ebitE.ccy)}) − SG&A (${formatInfoSvcMoney(sgaOutVal!, ebitE.ccy)})${techDesc}${othDesc} − D&A (${formatInfoSvcMoney(daOutVal, ebitE.ccy)})`,
              suffix: `${techRdOutVal !== undefined ? " − Tech/R&D" : ""}${otherOpexSignedOutVal !== undefined ? " − Other OpEx" : ""} − D&A`,
            });
          }
          let best = candidates[0]!;
          for (const c of candidates) if (Math.abs(ebitE.value - c.exp) < Math.abs(ebitE.value - best.exp)) best = c;
          const diff = ebitE.value - best.exp;
          const tol = localMoneyTol(...ebEntries);
          pushCheck(
            "INFO_EBIT_BRIDGE_PROOF",
            `Operating Income (EBIT) Bridge Proof (GP − SG&A${best.suffix}) (${pc.label})`,
            best.exp,
            ebitE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${best.desc} = ${formatInfoSvcMoney(best.exp, ebitE.ccy)} vs reported EBIT ${formatInfoSvcMoney(ebitE.value, ebitE.ccy)}.`,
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
            "INFO_EBIT_MARGIN_PROOF",
            `Operating (EBIT) Margin Proof (${pc.label})`,
            expEbitMgn,
            ebitMgnE.value,
            "PERCENT",
            Math.abs(diff) <= tightMarginPctTol ? "PASS" : "FAIL",
            `Operating Income (${formatInfoSvcMoney(ebitE.value, totRevE.ccy)}) / Total Revenue (${formatInfoSvcMoney(totRevE.value, totRevE.ccy)}) = ${(expEbitMgn * 100).toFixed(2)}% vs reported ${(ebitMgnE.value * 100).toFixed(2)}%.`,
            [ebitE.ref, totRevE.ref, ebitMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (ebitE && daE && ebitdaE) {
        const ebdaEntries = [ebitE, daE, ...(sbcE ? [sbcE] : []), ebitdaE];
        if (!hasCurrencyMismatch("Adjusted EBITDA Bridge", "CURRENCY", ebdaEntries)) {
          const expNoSbc = ebitE.value + daOutVal!;
          const expWithSbc = sbcOutVal !== undefined ? ebitE.value + daOutVal! + sbcOutVal : undefined;
          const useSbc = expWithSbc !== undefined && Math.abs(ebitdaE.value - expWithSbc) < Math.abs(ebitdaE.value - expNoSbc);
          const expEbda = useSbc ? expWithSbc! : expNoSbc;
          const diff = ebitdaE.value - expEbda;
          const tol = localMoneyTol(...ebdaEntries);
          pushCheck(
            "INFO_EBITDA_BRIDGE_PROOF",
            `Adjusted EBITDA Bridge Proof (EBIT + D&A${useSbc ? " + SBC" : ""}) (${pc.label})`,
            expEbda,
            ebitdaE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `EBIT (${formatInfoSvcMoney(ebitE.value, ebitdaE.ccy)}) + D&A (${formatInfoSvcMoney(daOutVal!, ebitdaE.ccy)})${useSbc ? ` + SBC (${formatInfoSvcMoney(sbcOutVal!, ebitdaE.ccy)})` : ""} = ${formatInfoSvcMoney(expEbda, ebitdaE.ccy)} vs Adj. EBITDA ${formatInfoSvcMoney(ebitdaE.value, ebitdaE.ccy)}.`,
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
            "INFO_EBITDA_MARGIN_PROOF",
            `Adjusted EBITDA Margin Proof (${pc.label})`,
            expEm,
            ebitdaMgnE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Adj. EBITDA (${formatInfoSvcMoney(ebitdaE.value, totRevE.ccy)}) / Total Revenue (${formatInfoSvcMoney(totRevE.value, totRevE.ccy)}) = ${(expEm * 100).toFixed(2)}% vs reported ${(ebitdaMgnE.value * 100).toFixed(2)}%.`,
            [ebitdaE.ref, totRevE.ref, ebitdaMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 6. FCF Bridge, FCF Margin %, FCF Conversion %, Net Debt & Net Leverage
      if (ocfE && capexE && fcfE) {
        if (!hasCurrencyMismatch("Free Cash Flow Bridge", "CURRENCY", [ocfE, capexE, fcfE])) {
          const expFcf = ocfE.value - Math.abs(capexE.value);
          const diff = fcfE.value - expFcf;
          const tol = localMoneyTol(ocfE, capexE, fcfE);
          pushCheck(
            "INFO_FCF_BRIDGE_PROOF",
            `Free Cash Flow Bridge Proof (OCF − CapEx) (${pc.label})`,
            expFcf,
            fcfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `OCF (${formatInfoSvcMoney(ocfE.value, fcfE.ccy)}) − CapEx (${formatInfoSvcMoney(Math.abs(capexE.value), fcfE.ccy)}) = ${formatInfoSvcMoney(expFcf, fcfE.ccy)} vs FCF ${formatInfoSvcMoney(fcfE.value, fcfE.ccy)}.`,
            [ocfE.ref, ...entryRefs(capexE), fcfE.ref],
            diff,
            fcfE.ccy,
          );
        }
      }
      const effFcfE =
        fcfE ??
        (ocfE && capexE && ocfE.ccy === capexE.ccy
          ? { value: ocfE.value - Math.abs(capexE.value), ref: ocfE.ref, priority: ocfE.priority, scale: ocfE.scale, ccy: ocfE.ccy }
          : undefined);
      if (effFcfE && totRevE && !totRevInv && fcfMgnE) {
        const fmEntries = [...(fcfE ? [fcfE] : [ocfE!, capexE!]), totRevE];
        if (!hasCurrencyMismatch("FCF Margin", "PERCENT", fmEntries)) {
          const expFm = effFcfE.value / totRevE.value;
          const diff = fcfMgnE.value - expFm;
          pushCheck(
            "INFO_FCF_MARGIN_PROOF",
            `Free Cash Flow Margin Proof (FCF ÷ Total Revenue) (${pc.label})`,
            expFm,
            fcfMgnE.value,
            "PERCENT",
            Math.abs(diff) <= tightMarginPctTol ? "PASS" : "FAIL",
            `FCF (${formatInfoSvcMoney(effFcfE.value, totRevE.ccy)}) / Total Revenue (${formatInfoSvcMoney(totRevE.value, totRevE.ccy)}) = ${(expFm * 100).toFixed(2)}% vs reported ${(fcfMgnE.value * 100).toFixed(2)}%.`,
            [...fmEntries.flatMap((e) => entryRefs(e)), fcfMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (effFcfE && fcfConvE && ((ebitdaE && ebitdaE.value > 0) || (adjNiE && adjNiE.value > 0))) {
        const convCands: Array<{ exp: number; lbl: string; ref: InfoSvcCellRef }> = [];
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
            "INFO_FCF_CONVERSION_PROOF",
            `FCF Conversion Proof (FCF ÷ ${best.lbl}) (${pc.label})`,
            best.exp,
            fcfConvE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `FCF (${formatInfoSvcMoney(effFcfE.value, effFcfE.ccy)}) / ${best.lbl} = ${(best.exp * 100).toFixed(2)}% vs reported ${(fcfConvE.value * 100).toFixed(2)}%.`,
            [effFcfE.ref, best.ref, fcfConvE.ref],
            diff,
          );
        }
      }
      if (debtE && !debtInv && cashE && !cashInv && netDebtE) {
        if (!hasCurrencyMismatch("Net Debt Bridge", "CURRENCY", [debtE, cashE, netDebtE])) {
          const expNd = debtE.value - cashE.value;
          const diff = netDebtE.value - expNd;
          const tol = localMoneyTol(debtE, cashE, netDebtE);
          pushCheck(
            "INFO_NET_DEBT_PROOF",
            `Net Debt Bridge Proof (Total Debt − Cash) (${pc.label})`,
            expNd,
            netDebtE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Debt (${formatInfoSvcMoney(debtE.value, netDebtE.ccy)}) − Cash (${formatInfoSvcMoney(cashE.value, netDebtE.ccy)}) = ${formatInfoSvcMoney(expNd, netDebtE.ccy)} vs Net Debt ${formatInfoSvcMoney(netDebtE.value, netDebtE.ccy)}.`,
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
            "INFO_NET_LEVERAGE_PROOF",
            `Net Leverage Proof (Net Debt ÷ Annualized Adj. EBITDA) (${pc.label})`,
            bestNl.exp,
            netLevE.value,
            "MULTIPLE",
            Math.abs(diff) <= levTol ? "PASS" : "FAIL",
            `Net Debt (${formatInfoSvcMoney(effNetDebtE.value, ebitdaE.ccy)}) / Annualized Adj. EBITDA (${formatInfoSvcMoney(ebitdaE.value * bestNl.af, ebitdaE.ccy)}) = ${bestNl.exp.toFixed(2)}x vs reported ${netLevE.value.toFixed(2)}x.`,
            [...nlEntries.map((e) => e.ref), netLevE.ref],
            diff,
          );
        }
      }

      // ── 5 Peer-Tiered AMBER Institutional Risk Watches ──
      // RT89-05: Avoid firing cascading AMBER watches on top of a broken proof when the clean reconciliation side is healthy!
      if (retRateE && !retInv && retRateE.value < 0.90 && !periodFailedKeys.has("INFO_RETENTION_PROOF")) {
        pushCheck(
          "INFO_WATCH_LOW_RETENTION",
          `Sub-90% Subscription / Client Retention Watch (< 90.0%) (${pc.label})`,
          ">= 90.00%",
          retRateE.value,
          "PERCENT",
          "WARNING",
          `Retention rate (${(retRateE.value * 100).toFixed(1)}%) fell below 90.0% — watch mission-critical data moat erosion and seat consolidation.`,
          [retRateE.ref],
        );
      }

      const repRecMix = recMixE?.value;
      const compRecMix = recRevE && totRevE && !totRevInv && !additiveMismatchKeys.has("RECURRING_REV") && !additiveMismatchKeys.has("ASSET_BASED_REV") && recRevE.ccy === totRevE.ccy
        ? ((abRevE && abRevE.ccy === totRevE.ccy ? recRevE.value + abRevE.value : recRevE.value) / totRevE.value)
        : undefined;
      const effRecMix = repRecMix ?? compRecMix;
      const watchRecMix =
        repRecMix !== undefined && compRecMix !== undefined
          ? periodFailedKeys.has("INFO_RECURRING_MIX_PROOF") || periodFailedKeys.has("INFO_REV_MIX_PROOF")
            ? Math.max(repRecMix, compRecMix)
            : Math.min(repRecMix, compRecMix)
          : effRecMix;
      if (watchRecMix !== undefined && watchRecMix < 0.65) {
        const refs = compRecMix !== undefined && (repRecMix === undefined || compRecMix < repRecMix)
          ? [...(recMixE ? [recMixE.ref] : []), ...entryRefs(recRevE!), totRevE!.ref]
          : [recMixE!.ref];
        pushCheck(
          "INFO_WATCH_LOW_RECURRING_MIX",
          `Elevated Cyclical / Transactional Revenue Exposure Watch (Recurring < 65.0%) (${pc.label})`,
          ">= 65.00%",
          watchRecMix,
          "PERCENT",
          "WARNING",
          `Recurring revenue mix (${(watchRecMix * 100).toFixed(1)}%) is below 65.0% — high exposure to cyclical debt issuance or mortgage inquiry volume.`,
          refs,
        );
      }

      const repGm = gmE && !gmInv ? gmE.value : undefined;
      const compGm = effGpVal !== undefined && totRevE && !totRevInv && (!gpE || gpE.ccy === totRevE.ccy) ? effGpVal / totRevE.value : undefined;
      const effGm = repGm ?? compGm;
      const watchGm =
        repGm !== undefined && compGm !== undefined
          ? periodFailedKeys.has("INFO_GROSS_MARGIN_PROOF") || periodFailedKeys.has("INFO_GROSS_PROFIT_PROOF") || periodFailedKeys.has("INFO_REV_MIX_PROOF")
            ? Math.max(repGm, compGm)
            : Math.min(repGm, compGm)
          : effGm;
      if (watchGm !== undefined && watchGm < 0.60) {
        const refs = compGm !== undefined && (repGm === undefined || compGm < repGm)
          ? [...(gmE ? [gmE.ref] : []), ...(gpE ? [gpE.ref] : [totRevE!.ref, cosE!.ref]), totRevE!.ref]
          : [gmE!.ref];
        pushCheck(
          "INFO_WATCH_LOW_GROSS_MARGIN",
          `Compressed Data & Info Services Gross Margin Watch (< 60.0%) (${pc.label})`,
          ">= 60.00%",
          watchGm,
          "PERCENT",
          "WARNING",
          `Gross Margin (${(watchGm * 100).toFixed(1)}%) is below 60.0% — watch third-party data acquisition royalties and cloud delivery costs.`,
          refs,
        );
      }

      const repEbitMgn = ebitMgnE?.value;
      const compEbitMgn = ebitE && totRevE && !totRevInv && ebitE.ccy === totRevE.ccy ? ebitE.value / totRevE.value : undefined;
      const effEbitMgn = repEbitMgn ?? compEbitMgn;
      const watchEbitMgn =
        repEbitMgn !== undefined && compEbitMgn !== undefined
          ? periodFailedKeys.has("INFO_EBIT_MARGIN_PROOF") || periodFailedKeys.has("INFO_EBIT_BRIDGE_PROOF") || periodFailedKeys.has("INFO_REV_MIX_PROOF")
            ? Math.max(repEbitMgn, compEbitMgn)
            : Math.min(repEbitMgn, compEbitMgn)
          : effEbitMgn;
      const ebitThreshold = isCreditBureauPeer ? 0.20 : 0.25;
      if (watchEbitMgn !== undefined && watchEbitMgn < ebitThreshold) {
        const refs = compEbitMgn !== undefined && (repEbitMgn === undefined || compEbitMgn < repEbitMgn)
          ? [...(ebitMgnE ? [ebitMgnE.ref] : []), ebitE!.ref, totRevE!.ref]
          : [ebitMgnE!.ref];
        const thStr = `${(ebitThreshold * 100).toFixed(1)}%`;
        pushCheck(
          "INFO_WATCH_LOW_EBIT_MARGIN",
          `Compressed Operating (EBIT) Margin Watch (< ${thStr}) (${pc.label})`,
          `>= ${(ebitThreshold * 100).toFixed(2)}%`,
          watchEbitMgn,
          "PERCENT",
          "WARNING",
          `Operating Margin (${(watchEbitMgn * 100).toFixed(2)}%) is below ${thStr} institutional information-services peer floor.`,
          refs,
        );
      }

      const repLev = netLevE?.value;
      const compLev = !isAmbiguousYtd && effNetDebtE && ebitdaE && ebitdaE.value > 0 && effNetDebtE.ccy === ebitdaE.ccy ? effNetDebtE.value / (ebitdaE.value * annFactor) : undefined;
      const effLev = repLev ?? compLev;
      const watchLev =
        repLev !== undefined && compLev !== undefined
          ? periodFailedKeys.has("INFO_NET_LEVERAGE_PROOF") || periodFailedKeys.has("INFO_NET_DEBT_PROOF") || periodFailedKeys.has("INFO_EBITDA_BRIDGE_PROOF")
            ? Math.min(repLev, compLev)
            : Math.max(repLev, compLev)
          : effLev;
      if (watchLev !== undefined && watchLev > 3.5) {
        const refs = compLev !== undefined && (repLev === undefined || compLev > repLev)
          ? [...(netLevE ? [netLevE.ref] : []), ...(netDebtE ? [netDebtE.ref] : [debtE!.ref, cashE!.ref]), ebitdaE!.ref]
          : [netLevE!.ref];
        pushCheck(
          "INFO_WATCH_HIGH_NET_LEVERAGE",
          `Elevated Net Leverage Watch (> 3.5x) (${pc.label})`,
          "<= 3.50x",
          watchLev,
          "MULTIPLE",
          "WARNING",
          `Net Leverage (${watchLev.toFixed(2)}x) exceeds 3.5x institutional information-services credit threshold.`,
          refs,
        );
      }

      const effEbitdaMgn = ebitdaMgnE?.value ?? (ebitdaE && totRevE && !totRevInv && ebitdaE.ccy === totRevE.ccy ? ebitdaE.value / totRevE.value : undefined);
      const effFcfMgn = fcfMgnE?.value ?? (effFcfE && totRevE && !totRevInv && effFcfE.ccy === totRevE.ccy ? effFcfE.value / totRevE.value : undefined);
      const effFcfConv = fcfConvE?.value ?? (effFcfE && ebitdaE && ebitdaE.value > 0 && effFcfE.ccy === ebitdaE.ccy ? effFcfE.value / ebitdaE.value : undefined);

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        weeksInPeriod: pInfo.weeks,
        begAsv: begAsvE?.value,
        begAsvCcy: begAsvE?.ccy,
        newAsv: newAsvE?.value,
        churnAsv: churnAsvE?.value,
        otherAsv: otherAsvE?.value,
        endAsv: endAsvE?.value,
        endAsvCcy: endAsvE?.ccy,
        begClients: begCliE?.value,
        clientAdds: addCliE?.value,
        clientChurn: churnCliE?.value,
        endClients: endCliE?.value,
        recurringRev: recRevE?.value,
        recurringRevCcy: recRevE?.ccy,
        transactionalRev: txnRevE?.value,
        transactionalRevCcy: txnRevE?.ccy,
        assetBasedRev: abRevE?.value,
        assetBasedRevCcy: abRevE?.ccy,
        otherRev: othRevE?.value,
        otherRevCcy: othRevE?.ccy,
        totalRevenue: totRevE?.value,
        totalRevenueCcy: totRevE?.ccy,
        recurringMixPct: effRecMix,
        retentionRatePct: retRateE?.value,
        issuanceVolume: issVolE?.value,
        issuanceVolumeCcy: issVolE?.ccy,
        issuanceYieldBps: issYieldE?.value,
        indexLinkedAum: idxAumE?.value,
        indexLinkedAumCcy: idxAumE?.ccy,
        indexFeeBps: idxFeeE?.value,
        arpc: arpcE?.value,
        arpcCcy: arpcE?.ccy,
        costOfServices: cosE?.value,
        costOfServicesCcy: cosE?.ccy,
        grossProfit: effGpVal,
        grossProfitCcy: gpE?.ccy ?? totRevE?.ccy,
        grossProfitWasDerived: !gpE,
        grossMarginPct: effGm,
        sgaExpense: sgaE?.value,
        sgaExpenseCcy: sgaE?.ccy,
        sgaOutflow: sgaOutVal,
        techRdExpense: techRdE?.value,
        daExpense: daE?.value,
        sbcExpense: sbcE?.value,
        otherOpex: otherOpexE?.value,
        ebit: ebitE?.value,
        ebitCcy: ebitE?.ccy,
        ebitMarginPct: effEbitMgn,
        adjEbitda: ebitdaE?.value,
        adjEbitdaCcy: ebitdaE?.ccy,
        adjEbitdaMarginPct: effEbitdaMgn,
        adjNetIncome: adjNiE?.value,
        ocf: ocfE?.value,
        ocfCcy: ocfE?.ccy,
        capex: capexE?.value,
        capexCcy: capexE?.ccy,
        fcf: effFcfE?.value,
        fcfCcy: effFcfE?.ccy,
        fcfMarginPct: effFcfMgn,
        fcfConversionPct: effFcfConv,
        totalDebt: debtE?.value,
        totalDebtCcy: debtE?.ccy,
        cashEquiv: cashE?.value,
        cashEquivCcy: cashE?.ccy,
        netDebt: effNetDebtE?.value,
        netDebtCcy: effNetDebtE?.ccy,
        netLeverageX: effLev,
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

  const overallStatus: InfoSvcAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatest = <K extends keyof InfoSvcPeriodSchedule>(k: K): InfoSvcPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };

  const latestAsvRow = pickLatest("endAsv");
  const latestCliRow = pickLatest("endClients");
  const latestRevRow = pickLatest("totalRevenue");
  const latestRecRow = pickLatest("recurringMixPct");
  const latestRetRow = pickLatest("retentionRatePct");
  const latestGmRow = pickLatest("grossMarginPct");
  const latestEbitRow = pickLatest("ebitMarginPct");
  const latestEbitdaRow = pickLatest("adjEbitdaMarginPct");
  const latestFcfRow = pickLatest("fcf");
  const latestConvRow = pickLatest("fcfConversionPct");
  const latestNdRow = pickLatest("netDebt");
  const latestLevRow = pickLatest("netLeverageX");

  return {
    sourceName,
    currency: workbookCurrency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      standardLabel: "Institutional B2B Information Services, Credit Rating Agencies, Credit Bureaus & Financial Index Providers",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestEndAsv: latestAsvRow?.endAsv,
      latestEndAsvCurrency: latestAsvRow?.endAsvCcy ?? latestAsvRow?.currency,
      latestEndClients: latestCliRow?.endClients,
      latestTotalRevenue: latestRevRow?.totalRevenue,
      latestTotalRevenueCurrency: latestRevRow?.totalRevenueCcy ?? latestRevRow?.currency,
      latestRecurringMixPct: latestRecRow?.recurringMixPct,
      latestRetentionRatePct: latestRetRow?.retentionRatePct,
      latestGrossMarginPct: latestGmRow?.grossMarginPct,
      latestEbitMarginPct: latestEbitRow?.ebitMarginPct,
      latestAdjEbitdaMarginPct: latestEbitdaRow?.adjEbitdaMarginPct,
      latestFcf: latestFcfRow?.fcf,
      latestFcfCurrency: latestFcfRow?.fcfCcy ?? latestFcfRow?.currency,
      latestFcfConversionPct: latestConvRow?.fcfConversionPct,
      latestNetDebt: latestNdRow?.netDebt,
      latestNetDebtCurrency: latestNdRow?.netDebtCcy ?? latestNdRow?.currency,
      latestNetLeverageX: latestLevRow?.netLeverageX,
      latestCurrency: latestRow?.currency ?? workbookCurrency,
    },
    schedule,
    checks,
    warnings,
  };
}

export function buildInfoServicesRatingsAuditMemoMarkdown(report: InfoSvcAuditReport, meta?: EngagementMetadata): string {
  const m = report.metrics;
  const lines: string[] = [];
  lines.push(`# Institutional B2B Information Services, Credit Ratings & Index Providers Audit Memo`);
  lines.push("");
  if (meta?.clientName) lines.push(`- **Client / Target:** ${meta.clientName}`);
  if (meta?.engagementPeriod) lines.push(`- **Period:** ${meta.engagementPeriod}`);
  if (meta?.reviewer) lines.push(`- **Reviewer:** ${meta.reviewer}`);
  lines.push(`- **Source Workbook:** ${report.sourceName}`);
  lines.push(`- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`);
  lines.push(`- **Periods Audited:** ${m.periodCount}${m.latestPeriod ? ` (Latest: ${m.latestPeriod})` : ""}`);
  if (m.latestEndAsv !== undefined) lines.push(`- **Ending ASV / Subscription Run-Rate:** ${formatInfoSvcMoney(m.latestEndAsv, m.latestEndAsvCurrency ?? m.latestCurrency)}`);
  if (m.latestEndClients !== undefined) lines.push(`- **Ending Clients / Subscribers:** ${Math.round(m.latestEndClients).toLocaleString("en-US")}`);
  if (m.latestTotalRevenue !== undefined) lines.push(`- **Total Revenue:** ${formatInfoSvcMoney(m.latestTotalRevenue, m.latestTotalRevenueCurrency ?? m.latestCurrency)}`);
  if (m.latestRecurringMixPct !== undefined) lines.push(`- **Recurring Revenue Mix:** ${(m.latestRecurringMixPct * 100).toFixed(1)}%`);
  if (m.latestRetentionRatePct !== undefined) lines.push(`- **Retention Rate:** ${(m.latestRetentionRatePct * 100).toFixed(1)}%`);
  if (m.latestGrossMarginPct !== undefined) lines.push(`- **Gross Margin:** ${(m.latestGrossMarginPct * 100).toFixed(2)}%`);
  if (m.latestEbitMarginPct !== undefined) lines.push(`- **Operating (EBIT) Margin:** ${(m.latestEbitMarginPct * 100).toFixed(2)}%`);
  if (m.latestAdjEbitdaMarginPct !== undefined) lines.push(`- **Adjusted EBITDA Margin:** ${(m.latestAdjEbitdaMarginPct * 100).toFixed(2)}%`);
  if (m.latestFcfConversionPct !== undefined) lines.push(`- **FCF Conversion:** ${(m.latestFcfConversionPct * 100).toFixed(1)}%`);
  if (m.latestNetLeverageX !== undefined) lines.push(`- **Net Leverage:** ${m.latestNetLeverageX.toFixed(2)}x`);
  lines.push("");

  if (report.checks.length > 0) {
    lines.push("## Detailed Audit Checks");
    lines.push("| ID | Period | Check | Status | Detail |");
    lines.push("| --- | --- | --- | --- | --- |");
    for (const c of report.checks) {
      const esc = (s: string) => s.replace(/\|/g, "\\|").replace(/\r?\n/g, " ");
      lines.push(`| ${esc(c.id)} | ${esc(c.period)} | ${esc(c.label)} | ${c.status} | ${esc(c.detail)} |`);
    }
    lines.push("");
  }
  if (report.warnings.length > 0) {
    lines.push("## Warnings & Scope Notes");
    for (const w of report.warnings) lines.push(`- ${w}`);
    lines.push("");
  }
  return lines.join("\n");
}
