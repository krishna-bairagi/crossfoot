import type {
  EngagementMetadata,
  PdfExtractionResult,
  XlsxCellModel,
  XlsxSheetModel,
  XlsxWorkbookModel,
} from "./types.ts";

export type AutoDlrCheckStatus = "PASS" | "WARNING" | "FAIL";
export type AutoDlrCheckUnit = "CURRENCY" | "PERCENT" | "UNITS" | "STORES" | "DAYS" | "TURNS" | "MULTIPLE" | "PER_UNIT";

export interface AutoDlrCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface AutoDlrAuditCheck {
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
  unit: AutoDlrCheckUnit;
  status: AutoDlrCheckStatus;
  detail: string;
  refs: AutoDlrCellRef[];
}

export interface AutoDlrPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  weeksInPeriod?: number;
  begStores?: number;
  storeOpenings?: number;
  storeClosures?: number;
  storeNetOther?: number;
  endStores?: number;
  newUnits?: number;
  usedUnits?: number;
  totalRetailUnits?: number;
  newAsp?: number;
  newAspCcy?: string;
  usedAsp?: number;
  usedAspCcy?: string;
  newVehicleRev?: number;
  newVehicleRevCcy?: string;
  usedVehicleRev?: number;
  usedVehicleRevCcy?: string;
  fixedOpsRev?: number;
  fixedOpsRevCcy?: string;
  fiRev?: number;
  fiRevCcy?: string;
  wholesaleOtherRev?: number;
  wholesaleOtherRevCcy?: string;
  diySales?: number;
  diySalesCcy?: string;
  difmSales?: number;
  difmSalesCcy?: string;
  totalRevenue?: number;
  totalRevenueCcy?: string;
  compSalesPct?: number;
  newVehicleGp?: number;
  newVehicleGpCcy?: string;
  usedVehicleGp?: number;
  usedVehicleGpCcy?: string;
  fixedOpsGp?: number;
  fixedOpsGpCcy?: string;
  fixedOpsGmPct?: number;
  fiGp?: number;
  fiGpCcy?: string;
  wholesaleOtherGp?: number;
  wholesaleOtherGpCcy?: string;
  newGpu?: number;
  newGpuCcy?: string;
  usedGpu?: number;
  usedGpuCcy?: string;
  fiPru?: number;
  fiPruCcy?: string;
  totalGpu?: number;
  totalGpuCcy?: string;
  cogs?: number;
  cogsCcy?: string;
  grossProfit?: number;
  grossProfitCcy?: string;
  grossProfitWasDerived?: boolean;
  grossMarginPct?: number;
  sgaExpense?: number;
  sgaExpenseCcy?: string;
  sgaOutflow?: number;
  sgaToGpPct?: number;
  sgaToRevPct?: number;
  fixedAbsorptionPct?: number;
  floorplanInt?: number;
  floorplanIntCcy?: string;
  floorplanCovX?: number;
  daExpense?: number;
  otherOpex?: number;
  ebit?: number;
  ebitCcy?: string;
  ebitMarginPct?: number;
  adjEbitda?: number;
  adjEbitdaCcy?: string;
  inventory?: number;
  inventoryCcy?: string;
  invTurnover?: number;
  dioDays?: number;
  ocf?: number;
  ocfCcy?: string;
  capex?: number;
  capexCcy?: string;
  fcf?: number;
  fcfCcy?: string;
  fcfMarginPct?: number;
  totalDebt?: number;
  totalDebtCcy?: string;
  cashEquiv?: number;
  cashEquivCcy?: string;
  netDebt?: number;
  netDebtCcy?: string;
  netLeverageX?: number;
  moneyTol: number;
}

export interface AutoDlrAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestEndStores?: number;
  latestTotalRetailUnits?: number;
  latestTotalRevenue?: number;
  latestTotalRevenueCurrency?: string;
  latestCompSalesPct?: number;
  latestTotalGpu?: number;
  latestTotalGpuCurrency?: string;
  latestFiPru?: number;
  latestFiPruCurrency?: string;
  latestGrossMarginPct?: number;
  latestFixedAbsorptionPct?: number;
  latestSgaToGpPct?: number;
  latestEbitMarginPct?: number;
  latestInvTurnover?: number;
  latestDioDays?: number;
  latestFcf?: number;
  latestFcfCurrency?: string;
  latestNetDebt?: number;
  latestNetDebtCurrency?: string;
  latestNetLeverageX?: number;
  latestCurrency: string;
}

export interface AutoDlrAuditReport {
  sourceName: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: AutoDlrAuditMetrics;
  schedule: AutoDlrPeriodSchedule[];
  checks: AutoDlrAuditCheck[];
  warnings: string[];
}

export interface AutoDlrAuditOptions {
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

export function formatAutoDlrMoney(v: number, currency = "USD"): string {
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
    } else if (/^\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(s)) {
      s = s.replace(/,/g, "");
    } else if (isEuLocale && /^\d+,\d+$/.test(s)) {
      s = s.replace(",", ".");
    } else if (isEuLocale && /^\d{1,3}\.\d{3}$/.test(s)) {
      s = s.replace(".", "");
    } else if (/^\d+,\d{1,2}$/.test(s)) {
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
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:trillions?|tn|T)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?trillions?\\b|\\(\\s*in\\s+trillions?\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD)\\s*(?:trillions?|tn|T)\\b`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:billions?|bn|B)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?billions?\\b|\\(\\s*in\\s+billions?\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD)\\s*(?:billions?|bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:millions?|mm|mn|M)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?millions?\\b|\\(\\s*in\\s+millions?\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD)\\s*(?:millions?|mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:thousands?|'?000s?|K)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:thousands?|'?000s?)\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:USD|EUR|GBP|CHF|JPY|HKD|CAD)\\s*(?:thousands?|K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferCountScaleFromText(label: string): number {
  if (/\(\s*(?:in\s+)?(?:billions?(?:\s+of)?(?:\s*(?:units?|vehicles?|stores?|dealerships?|franchises?))?|B(?:\s*(?:units?|vehicles?|stores?))?|bn)\s*\)|\bin\s+billions?\b/i.test(label)) return 1e9;
  if (/\(\s*(?:in\s+)?(?:millions?(?:\s+of)?(?:\s*(?:units?|vehicles?|stores?|dealerships?|franchises?))?|M(?:\s*(?:units?|vehicles?|stores?))?|MM|Mn)\s*\)|\bin\s+millions?\b/i.test(label)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?(?:\s+of)?(?:\s*(?:units?|vehicles?|stores?|dealerships?|franchises?))?|K(?:\s*(?:units?|vehicles?|stores?))?|'?000s?(?:\s*(?:units?|vehicles?|stores?))?)\s*\)|\bin\s+thousands?\b/i.test(label)) return 1e3;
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

type AutoDlrKey =
  | "BEG_STORES"
  | "STORE_OPENINGS"
  | "STORE_CLOSURES"
  | "STORE_NET_OTHER"
  | "END_STORES"
  | "NEW_UNITS"
  | "USED_UNITS"
  | "TOTAL_RETAIL_UNITS"
  | "NEW_ASP"
  | "USED_ASP"
  | "NEW_VEHICLE_REV"
  | "USED_VEHICLE_REV"
  | "FIXED_OPS_REV"
  | "FI_REV"
  | "WHOLESALE_OTHER_REV"
  | "DIY_SALES"
  | "DIFM_SALES"
  | "NET_SALES"
  | "TOTAL_REVENUE"
  | "COMP_SALES_PCT"
  | "NEW_VEHICLE_GP"
  | "USED_VEHICLE_GP"
  | "FIXED_OPS_GP"
  | "FIXED_OPS_GM_PCT"
  | "FI_GP"
  | "WHOLESALE_OTHER_GP"
  | "NEW_GPU"
  | "USED_GPU"
  | "FI_PRU"
  | "TOTAL_GPU"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "SGA_EXPENSE"
  | "SGA_TO_GP_PCT"
  | "SGA_TO_REV_PCT"
  | "FIXED_ABSORPTION_PCT"
  | "FLOORPLAN_INT"
  | "FLOORPLAN_COV_X"
  | "DA_EXPENSE"
  | "OTHER_OPEX"
  | "EBIT"
  | "EBIT_MARGIN_PCT"
  | "ADJ_EBITDA"
  | "INVENTORY"
  | "ACCOUNTS_PAYABLE"
  | "AP_TO_INV_PCT"
  | "INV_TURNOVER"
  | "DIO_DAYS"
  | "OCF"
  | "CAPEX"
  | "FCF"
  | "FCF_MARGIN_PCT"
  | "TOTAL_DEBT"
  | "CASH_EQUIV"
  | "NET_DEBT"
  | "NET_LEVERAGE_X";

interface ClassifiedAutoDlrRow {
  key: AutoDlrKey;
  priority: number;
  additive?: boolean;
}

function classifyAutoDlrRow(rawLabel: string): ClassifiedAutoDlrRow | null {
  const l = rawLabel.trim();
  if (!l || l.length > 160) return null;
  if (/\b(?:guidance|consensus|budget|forecast\s+range|target\s+range|note\s+\d|bps\s+ch(?:g|ange)|delta\s+vs|variance|intercompany|eliminations?)\b/i.test(l)) {
    return null;
  }

  const hasPctMarker = /\(\s*%\s*\)|%|\bpct\b|\bpercentage\b|\bbps\b/i.test(l);
  const isTotal = /\b(?:total|consolidated)\b/i.test(l);
  const isConsolidated = /\bconsolidated\b/i.test(l);
  const isNonGaap = /\b(?:pro\s+forma|illustrative|run[- ]rate)\b/i.test(l);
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
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR),?\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|(?:dollars?|euros?)\s+in\s+(?:trillions?|billions?|millions?|thousands?)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)(?:\s+of\s+(?:units?|vehicles?|stores?|dealerships?))?|'?000s?|actuals?|exact|unscaled|%|bps|x|units?|vehicles?|stores?|dealerships?|franchises?|locations?|days?|turns?|\$\/unit|\$\/vehicle|M|MM|Mn|B|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  // 1. Ratios, Margins, Per-Unit KPIs (ASP, GPU, F&I PRU, Fixed Absorption, SG&A % GP, AP-to-Inv, Floorplan Coverage)
  if (/\b(?:(?:same[- ]store|comparable|comp)\s+(?:store\s+|retail\s+(?:vehicle\s+unit\s+)?|domestic\s+|parts\s+|auto\s+parts\s+)?(?:sales?|revenues?)(?:\s+(?:growth|change))?)\b/i.test(lClean) && !hasLargeMoneyScaleMarker) {
    return { key: "COMP_SALES_PCT", priority: prio };
  }
  if (/\b(?:(?:accounts?\s+payable|\bap\b)\s*(?:to|\/)\s*inventor(?:y|ies)(?:\s+ratio)?)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "AP_TO_INV_PCT", priority: prio };
  }
  if (/\b(?:fixed\s+(?:operations?|ops?)\s+absorption(?:\s+rate)?|parts\s+(?:&|and)\s+service\s+absorption(?:\s+rate)?|service\s+absorption(?:\s+rate)?)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "FIXED_ABSORPTION_PCT", priority: prio };
  }
  if (/\b(?:(?:parts\s*(?:&|and)\s*service|service,?\s+body\s+and\s+parts|fixed\s+(?:operations?|ops?)|aftersales)\s+gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "FIXED_OPS_GM_PCT", priority: prio };
  }
  if (
    /\b(?:(?:adjusted\s+|adj\.?\s+)?(?:sg&a|selling,?\s+general\s+and\s+administrative))\b/i.test(lClean) &&
    /(?:(?:^|[\s(])(?:as\s+(?:a\s+)?)?(?:%|\bpct\b|\bpercent(?:age)?\b)\s+of\s+(?:gross\s+profit|gp\b)|(?:\bto\b|\/)\s*(?:gross\s+profit|gp\b)|%\s*gp\b)/i.test(l) &&
    !hasMoneyScaleMarker &&
    !isGrowthOrChange
  ) {
    const isAdjSgaPct = /\b(?:adjusted|adj\.?)\b/i.test(lClean);
    return { key: "SGA_TO_GP_PCT", priority: isNonGaap || isAdjSgaPct ? 1 : prio };
  }
  if (/\b(?:(?:adjusted\s+|adj\.?\s+)?sg&a|selling,?\s+general\s+and\s+administrative)\b/i.test(lClean) && (hasPctMarker || /\b(?:ratio|as\s+%\s+of)\b/i.test(l)) && !/\bgross\s+profit\b|\bgp\b/i.test(l) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    const isAdjSgaPct = /\b(?:adjusted|adj\.?)\b/i.test(lClean);
    return { key: "SGA_TO_REV_PCT", priority: isNonGaap || isAdjSgaPct ? 1 : prio };
  }
  if (/\b(?:floor\s*plan\s+interest\s+coverage(?:\s+ratio)?)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "FLOORPLAN_COV_X", priority: prio };
  }
  if (/\b(?:new\s+(?:retail\s+)?vehicles?\s+(?:average\s+selling\s+price|\basp\b|revenue\s+per\s+(?:retail\s+)?unit))\b/i.test(lClean) && !hasPctMarker && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "NEW_ASP", priority: prio };
  }
  if (/\b(?:used\s+(?:retail\s+)?vehicles?\s+(?:average\s+selling\s+price|\basp\b|revenue\s+per\s+(?:retail\s+)?unit))\b/i.test(lClean) && !hasPctMarker && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "USED_ASP", priority: prio };
  }
  if (/\b(?:new\s+(?:retail\s+)?vehicles?\s+(?:gross\s+profit\s+per\s+(?:retail\s+)?unit|\bgpu\b|pvr\b))\b/i.test(lClean) && !hasPctMarker && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "NEW_GPU", priority: prio };
  }
  if (/\b(?:(?:used|retail)\s+(?:retail\s+)?vehicles?\s+(?:gross\s+profit\s+per\s+(?:retail\s+)?unit|\bgpu\b|pvr\b))\b/i.test(lClean) && !/\bnew\b/i.test(lClean) && !hasPctMarker && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "USED_GPU", priority: prio };
  }
  if (/\b(?:(?:f&i|finance\s*(?:&|and)\s*insurance|cfs|customer\s+financial\s+services)\s+(?:gross\s+profit\s+|revenue\s+)?(?:per\s+(?:retail\s+)?unit|\bpru\b|\bpvr\b|\bgpu\b))\b/i.test(lClean) && !hasPctMarker && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "FI_PRU", priority: prio };
  }
  if (/\b(?:other\s+(?:gross\s+profit\s+per\s+(?:retail\s+)?unit|\bgpu\b))\b/i.test(lClean) && !hasPctMarker && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "FI_PRU", priority: 1 };
  }
  if (/\b(?:(?:total\s+|combined\s+|retail\s+|front[- ]and[- ]back\s+)?(?:gross\s+profit\s+per\s+(?:retail\s+)?unit|\bgpu\b|pvr\b))\b/i.test(lClean) && !/\b(?:new|used|f&i|finance|wholesale|other)\b/i.test(lClean) && !hasPctMarker && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "TOTAL_GPU", priority: prio };
  }
  if (/\b(?:(?:consolidated\s+|total\s+)?gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !/\b(?:new|used|parts|service|fixed|f&i|wholesale)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "GROSS_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:(?:operating|ebit)\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "EBIT_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:fcf\s+margin|free\s+cash\s+flow\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "FCF_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:inventory\s+turnover(?:\s+ratio)?|inventory\s+turns?)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "INV_TURNOVER", priority: prio };
  }
  if (/\b(?:days?\s+inventory\s+outstanding|\bdio\b|days?\s+supply\s+of\s+inventory)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "DIO_DAYS", priority: prio };
  }
  if (/\b(?:net\s+(?:debt\s*(?:\/|to)\s*(?:adj\.?\s*)?ebitda|leverage(?:\s+ratio)?))\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "NET_LEVERAGE_X", priority: prio };
  }

  // 2. Store / Dealership Rollforward & Vehicle Retail Unit Volumes
  const isCountCostGuard = /\b(?:costs?|expenses?|fees?|spend|pre[- ]?opening|impairment|charges?|sales|revenues?|margin|profit|asp\b|gpu\b|pru\b|pvr\b|per\s+unit|per\s+vehicle)\b/i.test(lClean);
  if (!isCountCostGuard && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    if (/\b(?:beginning|opening|beg\.?)\s+(?:dealerships?|franchises?|stores?|locations?)\b/i.test(lClean)) {
      return { key: "BEG_STORES", priority: prio };
    }
    if (/\b(?:(?:new\s+)?(?:dealership|franchise|store)\s+(?:openings?|additions?|acquisitions?)|(?:dealerships?|stores?)\s+(?:opened|acquired))\b/i.test(lClean)) {
      return { key: "STORE_OPENINGS", priority: prio };
    }
    if (/\b(?:(?:dealership|franchise|store)\s+(?:closures?|divestitures?|dispositions?)|(?:dealerships?|stores?)\s+(?:closed|divested|sold))\b/i.test(lClean)) {
      return { key: "STORE_CLOSURES", priority: prio };
    }
    if (/\b(?:(?:dealership|franchise|store)\s+(?:transfers?|relocations?|net\s+other))\b/i.test(lClean)) {
      return { key: "STORE_NET_OTHER", priority: prio };
    }
    if (/\b(?:(?:ending|end\.?|total)\s+(?:dealerships?|franchises?|stores?|locations?)|(?:dealership|store)\s+count)\b/i.test(lClean) && !/\b(?:beginning|opening|beg\.?|openings?|closures?|per\s+store)\b/i.test(lClean)) {
      return { key: "END_STORES", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
    }
    if (/\b(?:new\s+(?:retail\s+)?vehicles?\s+(?:retailed|sold|units?)|new\s+retail\s+units?)\b/i.test(lClean)) {
      return { key: "NEW_UNITS", priority: prio };
    }
    if (/\b(?:used\s+(?:retail\s+)?vehicles?\s+(?:retailed|sold|units?)|used\s+retail\s+units?|retail\s+used\s+units?)\b/i.test(lClean)) {
      return { key: "USED_UNITS", priority: prio };
    }
    if (/\b(?:total\s+(?:retail\s+)?(?:vehicle\s+)?units?(?:\s+(?:retailed|sold))?|total\s+vehicles?\s+retailed|retail\s+units?\s+sold)\b/i.test(lClean) && !/\b(?:new|used|wholesale)\b/i.test(lClean)) {
      return { key: "TOTAL_RETAIL_UNITS", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
    }
  }

  // 3. Segment Gross Profits (matched BEFORE revenue & total gross profit! RT88-02: never hijack consolidated GP!)
  if (/\bgross\s+profit\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|per\s+unit|\bgpu\b|\bpru\b|\bpvr\b|sg&a)\b/i.test(l)) {
    if (/\bnew\s+(?:retail\s+)?vehicles?(?:\s+retail)?\b/i.test(lClean)) return { key: "NEW_VEHICLE_GP", priority: prio, additive: !isTotal };
    if (/\b(?:used\s+(?:retail\s+)?vehicles?(?:\s+retail)?|retail\s+vehicles?)\b/i.test(lClean)) return { key: "USED_VEHICLE_GP", priority: prio, additive: !isTotal };
    if (/\b(?:parts\s*(?:&|and)\s*service|service,?\s+body\s+and\s+parts|service\s*(?:&|and)\s*parts|fixed\s+(?:operations?|ops?)|aftersales)\b/i.test(lClean)) return { key: "FIXED_OPS_GP", priority: prio, additive: !isTotal };
    if (/\b(?:f&i|finance\s*(?:&|and)\s*insurance|cfs|customer\s+financial\s+services)\b/i.test(lClean)) return { key: "FI_GP", priority: prio, additive: !isTotal };
    if (/\b(?:wholesale|fleet|commercial\s+trucks?|distribution|other(?:\s+vehicle)?)\b/i.test(lClean)) return { key: "WHOLESALE_OTHER_GP", priority: prio, additive: !isTotal };
    if (!/\b(?:new|used|retail|fleet|wholesale|other|parts|service|fixed|f&i|finance|cfs|commercial|distribution|aftersales)\b/i.test(lClean)) {
      return { key: "GROSS_PROFIT", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
    }
    return null;
  }

  // 4. COGS (matched before revenue!)
  if (/\b(?:cost\s+of\s+(?:net\s+sales?|sales?|revenues?|goods\s+sold|vehicles?\s+sold|merchandise(?:\s+sold)?)|\bcogs\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "COGS", priority: isNonGaap ? 1 : isTotal ? 3 : 2 };
  }

  // 5. Revenue Streams & Total Revenue
  const isNonRevGuard = /\b(?:cost\s+of|profit|margin|income|ebit|ebitda|expense|sg&a|inventory|per\s+unit|per\s+vehicle|asp\b|gpu\b|pru\b|pvr\b|units?\s+(?:sold|retailed)|same[- ]store|comparable|comp\b|absorption|floor\s*plan)\b/i.test(lClean);
  if (!isNonRevGuard && !hasPctMarker && !isGrowthOrChange) {
    if (
      /\b(?:total\s+(?:consolidated\s+)?(?:automotive\s+and\s+commercial\s+)?(?:net\s+)?(?:revenues?|sales)|consolidated\s+(?:net\s+)?(?:revenues?|sales)|^total\s+(?:net\s+)?revenues?$|^total\s+sales$|^revenues?$)\b/i.test(lClean) &&
      !/\b(?:new|used|parts|service|fixed|f&i|finance|wholesale|diy|difm|other)\b/i.test(l) &&
      !(/\bcommercial\b/i.test(l) && !/\btotal\s+automotive\s+and\s+commercial\b/i.test(l))
    ) {
      return { key: "TOTAL_REVENUE", priority: isNonGaap ? 1 : isConsolidated ? 4 : isTotal ? 3 : prio };
    }
    if (/^(?:total\s+)?net\s+sales$/i.test(lClean)) {
      return { key: "NET_SALES", priority: isNonGaap ? 1 : 3 };
    }
    if (/\b(?:new\s+(?:retail\s+)?vehicles?(?:\s+retail)?\s+(?:revenues?|sales))\b/i.test(lClean)) {
      return { key: "NEW_VEHICLE_REV", priority: prio, additive: !isTotal };
    }
    if (/\b(?:used\s+(?:retail\s+)?vehicles?(?:\s+retail)?\s+(?:revenues?|sales)|retail\s+(?:used\s+)?vehicles?\s+(?:revenues?|sales))\b/i.test(lClean)) {
      return { key: "USED_VEHICLE_REV", priority: prio, additive: !isTotal };
    }
    if (/\b(?:(?:parts\s*(?:&|and)\s*service|service,?\s+body\s+and\s+parts|service\s*(?:&|and)\s*parts|fixed\s+(?:operations?|ops?)|aftersales)(?:\s+(?:revenues?|sales))?)\b/i.test(lClean)) {
      return { key: "FIXED_OPS_REV", priority: prio, additive: !isTotal };
    }
    if (
      /\b(?:(?:f&i|finance\s*(?:&|and)\s*insurance|cfs|customer\s+financial\s+services|extended\s+protection\s+plan(?:\s*\(epp\))?)(?:,?\s+net)?(?:\s+(?:revenues?|sales))?)\b/i.test(lClean)
    ) {
      return { key: "FI_REV", priority: prio, additive: !isTotal };
    }
    if (/\b(?:(?:wholesale(?:\s+vehicle)?|fleet(?:\s+and\s+wholesale)?|commercial\s+trucks?|other(?:\s+dealership|\s+retail|\s+automotive|\s+sales\s+and)?)\s+(?:revenues?|sales)|^commercial\s+trucks?$)\b/i.test(lClean)) {
      return { key: "WHOLESALE_OTHER_REV", priority: prio, additive: !isTotal };
    }
    if (/\b(?:(?:diy|do[- ]it[- ]yourself|retail\s+diy)\s+(?:auto\s+parts\s+)?(?:revenues?|sales))\b/i.test(lClean)) {
      return { key: "DIY_SALES", priority: prio, additive: !isTotal };
    }
    if (/\b(?:(?:difm|do[- ]it[- ]for[- ]me|(?:domestic\s+)?commercial(?:\s+auto\s+parts)?|professional\s+installer)\s+(?:revenues?|sales))\b/i.test(lClean)) {
      return { key: "DIFM_SALES", priority: prio, additive: !isTotal };
    }
  }
  // CarMax Auto Finance (CAF) income (allow "income" explicitly for CAF!)
  if (/\b(?:carmax\s+auto\s+finance(?:\s*\(caf\))?\s+income|\bcaf\s+income\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "FI_REV", priority: prio, additive: !isTotal };
  }

  // 6. SG&A, Floorplan Interest, D&A, Other OpEx, EBIT, Adjusted EBITDA, Inventory, Accounts Payable, Cash Flow & Net Debt
  if (/\b(?:(?:new\s+vehicle\s+|used\s+vehicle\s+|total\s+)?floor\s*plan\s+interest(?:\s+expense)?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\bcoverage\b/i.test(l)) {
    return { key: "FLOORPLAN_INT", priority: isNonGaap ? 1 : isTotal ? 3 : 2, additive: !isTotal };
  }
  if (/\b(?:(?:adjusted\s+|adj\.?\s+)?(?:sg&a|selling,?\s+general\s+and\s+administrative|operating,?\s+selling,?\s+general\s+and\s+administrative)(?:\s+(?:expenses?|costs?))?)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:ratio|%|gross\s+profit)\b/i.test(l)) {
    const isAdjSga = /\b(?:adjusted|adj\.?|non[- ]gaap)\b/i.test(lClean);
    return { key: "SGA_EXPENSE", priority: isNonGaap || isAdjSga ? 1 : prio };
  }
  if (/\b(?:depreciation(?:\s+and\s+amortization)?|\bd&a\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:accumulated|ebitda)\b/i.test(l)) {
    return { key: "DA_EXPENSE", priority: prio };
  }
  if (/\b(?:asset\s+impairment|restructuring(?:\s+(?:costs?|charges?|expenses?))?|pre[- ]?opening\s+(?:costs?|expenses?)|other\s+operating\s+(?:expenses?|costs?|charges?))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "OTHER_OPEX", priority: prio, additive: !isTotal };
  }
  if (/\b(?:(?:consolidated\s+|adjusted\s+|adj\.?\s+)?operating\s+(?:income|profit)|\bebit\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|cash\s+flow|activities|ebitda)\b/i.test(l)) {
    const isAdjEbit = /\b(?:adjusted|adj\.?)\b/i.test(lClean);
    return { key: "EBIT", priority: isNonGaap || isAdjEbit ? 1 : prio };
  }
  if (/\b(?:(?:adjusted|adj\.?|consolidated|total)?\s*ebitda)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|leverage|debt|multiple|ratio)\b/i.test(l)) {
    const isAdj = /\b(?:adjusted|adj\.?)\b/i.test(lClean);
    return { key: "ADJ_EBITDA", priority: isNonGaap ? 1 : isAdj ? 3 : prio };
  }
  if (/\b(?:(?:ending\s+|vehicle\s+|merchandise\s+|parts\s+|total\s+)?inventor(?:y|ies))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:turnover|turns?|days?|dio|supply|write|provision|impairment|change\s+in|payable)\b/i.test(l)) {
    return { key: "INVENTORY", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
  }
  if (/\b(?:(?:trade\s+|total\s+)?accounts?\s+payable)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:to\s+inventor|\/|ratio|days?|change\s+in)\b/i.test(l)) {
    return { key: "ACCOUNTS_PAYABLE", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
  }
  if (/\b(?:operating\s+cash\s+flow|(?:net\s+)?cash\s+(?:provided\s+by|generated\s+(?:by|from)|from)\s+(?:operating\s+activities|operations)|\bocf\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "OCF", priority: prio };
  }
  if (/\b(?:capital\s+(?:expenditures?|spending)|purchases\s+of\s+property,?\s+(?:plant\s+)?and\s+equipment|\bcapex\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:intensity|%)\b/i.test(l)) {
    return { key: "CAPEX", priority: prio };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|conversion|yield)\b/i.test(l)) {
    return { key: "FCF", priority: prio };
  }
  if (/\b(?:net\s+(?:non[- ]?floor\s*plan\s+)?debt)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:ebitda|leverage|ratio)\b/i.test(l)) {
    return { key: "NET_DEBT", priority: prio };
  }
  if (/\b(?:(?:total|gross)\s+(?:non[- ]?floor\s*plan\s+)?(?:debt|borrowings))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:net|ebitda|leverage|service|issuance|repayment)\b/i.test(l)) {
    return { key: "TOTAL_DEBT", priority: isNonGaap ? 1 : isTotal ? 3 : prio };
  }
  if (/\b(?:cash\s+and\s+cash\s+equivalents?|unrestricted\s+cash|\bcash\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:flow|operating|free|provided|used|paid|restricted|beginning|ending|opening|closing|start\s+of|end\s+of|change\s+in|balance\s+at)\b/i.test(l)) {
    return { key: "CASH_EQUIV", priority: prio };
  }

  return null;
}

const PCT_KEYS = new Set<AutoDlrKey>([
  "COMP_SALES_PCT",
  "FIXED_OPS_GM_PCT",
  "GROSS_MARGIN_PCT",
  "SGA_TO_GP_PCT",
  "SGA_TO_REV_PCT",
  "FIXED_ABSORPTION_PCT",
  "AP_TO_INV_PCT",
  "EBIT_MARGIN_PCT",
  "FCF_MARGIN_PCT",
]);
const MONEY_KEYS = new Set<AutoDlrKey>([
  "NEW_VEHICLE_REV",
  "USED_VEHICLE_REV",
  "FIXED_OPS_REV",
  "FI_REV",
  "WHOLESALE_OTHER_REV",
  "DIY_SALES",
  "DIFM_SALES",
  "NET_SALES",
  "TOTAL_REVENUE",
  "NEW_VEHICLE_GP",
  "USED_VEHICLE_GP",
  "FIXED_OPS_GP",
  "FI_GP",
  "WHOLESALE_OTHER_GP",
  "COGS",
  "GROSS_PROFIT",
  "SGA_EXPENSE",
  "FLOORPLAN_INT",
  "DA_EXPENSE",
  "OTHER_OPEX",
  "EBIT",
  "ADJ_EBITDA",
  "INVENTORY",
  "ACCOUNTS_PAYABLE",
  "OCF",
  "CAPEX",
  "FCF",
  "TOTAL_DEBT",
  "CASH_EQUIV",
  "NET_DEBT",
]);
const PER_UNIT_KEYS = new Set<AutoDlrKey>([
  "NEW_ASP",
  "USED_ASP",
  "NEW_GPU",
  "USED_GPU",
  "FI_PRU",
  "TOTAL_GPU",
]);
const COUNT_KEYS = new Set<AutoDlrKey>([
  "BEG_STORES",
  "STORE_OPENINGS",
  "STORE_CLOSURES",
  "STORE_NET_OTHER",
  "END_STORES",
  "NEW_UNITS",
  "USED_UNITS",
  "TOTAL_RETAIL_UNITS",
]);
const CORE_AUTODLR_KEYS = new Set<AutoDlrKey>([
  "NEW_UNITS",
  "USED_UNITS",
  "TOTAL_RETAIL_UNITS",
  "NEW_ASP",
  "USED_ASP",
  "NEW_VEHICLE_REV",
  "USED_VEHICLE_REV",
  "FIXED_OPS_REV",
  "FI_REV",
  "DIY_SALES",
  "DIFM_SALES",
  "NEW_VEHICLE_GP",
  "USED_VEHICLE_GP",
  "FIXED_OPS_GP",
  "FIXED_OPS_GM_PCT",
  "FI_GP",
  "NEW_GPU",
  "USED_GPU",
  "FI_PRU",
  "TOTAL_GPU",
  "SGA_TO_GP_PCT",
  "FIXED_ABSORPTION_PCT",
  "FLOORPLAN_INT",
  "FLOORPLAN_COV_X",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedAutoDlrRow;
  sectionMoneyScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonAutoDealershipSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  const hasExplicitBanner =
    /\b(?:autonation|lithia|penske\s+automotive|group\s+1\s+automotive|asbury\s+automotive|sonic\s+automotive|carmax|carvana|autozone|o'?reilly\s+automotive|advance\s+auto\s+parts|genuine\s+parts|monro\b|inchcape|d'?ieteren|auto\s+dealer(?:ship)?|automotive\s+retail|franchised?\s+dealer(?:ship)?|aftermarket\s+auto\s+parts)\b/i.test(
      combined,
    );
  const distinctCoreKeys = new Set(rows.filter((r) => CORE_AUTODLR_KEYS.has(r.classified.key)).map((r) => r.classified.key));
  const hasTrueAutoDlrKey = distinctCoreKeys.size >= 1;
  const isHardOtherSector =
    /\b(?:revpar\b|hotel\s+adr\b|\badr\s*(?:\(|\/|per\s+room)|average\s+daily\s+rate\b|available\s+room|\bffo\b|\baffo\b|same[- ]store\s+noi|homes?\s+delivered|optioned\s+lots?|active\s+selling\s+communities|containerboard|mill\s+operating\s+rate|occ\s+fiber|basic\s+lease\s+rents?|flight\s+equipment|prasm\b|rasm\b|casm\b|carloads?\b|time\s+charter\s+equivalent|\btce\b|cet1\b|basel\s*iii|1940\s+act|pik\s+interest|capacity\s+factor|\bcafd\b|\bbess\b|bioreactor|pull[- ]through|gross[- ]to[- ]net|\bgtn\b|rnpv\b|\bndr\b|\bgrr\b|crpo\b|pue\b|critical\s+it\s+load|crack\s+spread|proved\s+reserves|combined\s+ratio|tvpi\b|moic\b|(?:wireless|mobile|postpaid|prepaid|telecom|broadband|subscriber)\s+arpu\b|lvmh|herm[eè]s|richemont|kering|lululemon|nike\b|dtc\s+penetration|mcdonald'?s|starbucks|chipotle|domino'?s|yum!\s+brands|systemwide\s+sales|average\s+unit\s+volume|\bauv\b|franchise\s+royalt|restaurant[- ]level|walmart|costco|kroger|cvs\s+health|walgreens|couche[- ]tard|casey'?s|prescriptions?\s+filled|fuel\s+gallons?\s+sold|member\s+renewal\s+rate|vehicles?\s+produced|gigafactory|battery\s+pack\s+cost|regulatory\s+credits?)\b/i.test(
      allDataText,
    );
  if (isHardOtherSector) return true;
  const isAutoOemBrandOnly =
    /\b(?:tesla\b|rivian\b|lucid\s+motors|general\s+motors|ford\s+motor|stellantis|toyota\s+motor|honda\s+motor|hyundai\s+motor|bmw\s+ag|mercedes[- ]benz|byd\b|nio\b|xpeng|polestar|ev\s+manufacturer)\b/i.test(
      allDataText,
    );
  if (isAutoOemBrandOnly && !hasExplicitBanner) return true;
  if (!hasExplicitBanner && !hasTrueAutoDlrKey) return true;
  if (!hasTrueAutoDlrKey && !(hasExplicitBanner && rows.length >= 2)) return true;
  return false;
}

export function runAutoDealershipAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: AutoDlrAuditOptions,
): AutoDlrAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: AutoDlrAuditCheck[] = [];
  const schedule: AutoDlrPeriodSchedule[] = [];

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
        standardLabel: "Institutional Automotive Dealerships, Mobility Retailers & Aftermarket Auto Parts Chains",
        periodCount: 0,
        latestCurrency: workbookCurrency,
      },
      schedule: [],
      checks: [],
      warnings: ["No spreadsheet workbook provided for Automotive Dealerships & Aftermarket Auto Parts audit."],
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
      const classified = classifyAutoDlrRow(label);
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
    if (isNonAutoDealershipSheet(sheet.name, bannerText, extractedRows, numericDataLabelParts.join(" "))) continue;

    const rowLabelCcyVotes = new Map<string, number>();
    for (const er of extractedRows) {
      if (!MONEY_KEYS.has(er.classified.key) && !PER_UNIT_KEYS.has(er.classified.key)) continue;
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
    const isUsedOnlyPeer = /\b(?:carmax|carvana)\b/i.test(sheetHeaderText);
    const isAftermarketPartsPeer = /\b(?:autozone|o'?reilly|advance\s+auto\s+parts|genuine\s+parts|monro|aftermarket\s+auto\s+parts)\b/i.test(sheetHeaderText);

    const keyUsesWholePct = new Map<AutoDlrKey, boolean>();
    for (const pk of PCT_KEYS) {
      let wVotes = 0;
      let dVotes = 0;
      for (const pc of periodCols) {
        for (const er of extractedRows) {
          if (er.classified.key !== pk) continue;
          const cell = sheet.cells.get(`${colToLetter(pc.col)}${er.row}`);
          if (!cell || cellHasRealPercentFmt(cell)) continue;
          const parsed = parseNumericWithCurrency(cell, false);
          if (parsed.value === undefined || parsed.isZeroDash || parsed.hadPercentSign || parsed.hadBps || parsed.hadMultipleX || /\bbps\b/i.test(er.label)) continue;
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
    const prevSeriesEndStores = new Map<string, { value: number; period: string; pInfo: PeriodKindInfo; ref: AutoDlrCellRef }>();
    const prevSeriesEndInv = new Map<string, { value: number; ccy: string; period: string; pInfo: PeriodKindInfo; ref: AutoDlrCellRef }>();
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
        ref: AutoDlrCellRef;
        extraRefs?: AutoDlrCellRef[];
        priority: number;
        scale: number;
        ccy: string;
        additive?: boolean;
      }

      const vals = new Map<AutoDlrKey, ValEntry>();
      const errKeys = new Map<AutoDlrKey, { code: string; ref: AutoDlrCellRef; priority: number }>();
      const additiveCcyMismatches: Array<{ key: AutoDlrKey; refs: AutoDlrCellRef[]; ccys: Set<string> }> = [];

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: AutoDlrCellRef = { sheet: sheet.name, address: addr, label: er.label };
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
          !COUNT_KEYS.has(key) &&
          !PER_UNIT_KEYS.has(key) &&
          key !== "NET_LEVERAGE_X" &&
          key !== "INV_TURNOVER" &&
          key !== "DIO_DAYS" &&
          key !== "FLOORPLAN_COV_X";
        const parsed = parseNumericWithCurrency(cell, useEuForKey);
        if (parsed.value === undefined) continue;

        let v = parsed.value;
        let usedScale = 1;

        if (PCT_KEYS.has(key)) {
          if (parsed.hadBps || /\bbps\b/i.test(er.label)) v = v / 10000;
          else if (parsed.hadPercentSign) v = v / 100;
          else if (!parsed.hadMultipleX && !cellHasRealPercentFmt(cell) && keyUsesWholePct.get(key)) v = v / 100;
        } else if (PER_UNIT_KEYS.has(key)) {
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
          .filter(([k]) => MONEY_KEYS.has(k) || PER_UNIT_KEYS.has(k))
          .map(([, ve]) => ve.ccy)
          .filter(Boolean),
      );
      const periodCcy = periodCcys.size === 1 ? [...periodCcys][0]! : finalSheetCcy;

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: AutoDlrCheckUnit,
        status: AutoDlrCheckStatus,
        detail: string,
        refs: AutoDlrCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        checkCounter++;
        checks.push({
          id: `AUTO-${checkCounter}`,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: AutoDlrCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "AUTO_CURRENCY_MISMATCH",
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
          `AUTO_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const entryRefs = (e: ValEntry): AutoDlrCellRef[] => [e.ref, ...(e.extraRefs ?? [])];
      const additiveMismatchKeys = new Set<AutoDlrKey>();
      for (const mm of additiveCcyMismatches) {
        additiveMismatchKeys.add(mm.key);
        const ccyList = [...mm.ccys].join(" vs ");
        pushCheck(
          "AUTO_CURRENCY_MISMATCH",
          `Currency Mismatch in ${mm.key.replace(/_/g, " ")} (${pc.label})`,
          "Single currency",
          ccyList,
          "CURRENCY",
          "FAIL",
          `Cannot sum additive ${mm.key.replace(/_/g, " ")} rows across mismatched currencies (${ccyList}) without explicit FX conversion.`,
          mm.refs,
        );
      }

      const begStoresE = vals.get("BEG_STORES");
      const openStoresE = vals.get("STORE_OPENINGS");
      const closeStoresE = vals.get("STORE_CLOSURES");
      const otherStoresE = vals.get("STORE_NET_OTHER");
      const endStoresE = vals.get("END_STORES");
      const newUnitsE = vals.get("NEW_UNITS");
      const usedUnitsE = vals.get("USED_UNITS");
      const totUnitsE = vals.get("TOTAL_RETAIL_UNITS");
      const newAspE = vals.get("NEW_ASP");
      const usedAspE = vals.get("USED_ASP");
      const newRevE = vals.get("NEW_VEHICLE_REV");
      const usedRevE = vals.get("USED_VEHICLE_REV");
      const fixedRevE = vals.get("FIXED_OPS_REV");
      const fiRevE = vals.get("FI_REV");
      const wholeRevE = vals.get("WHOLESALE_OTHER_REV");
      const diySalesE = vals.get("DIY_SALES");
      const difmSalesE = vals.get("DIFM_SALES");
      const netSalesE = vals.get("NET_SALES");
      const explicitTotRevE = vals.get("TOTAL_REVENUE");
      const totRevE = explicitTotRevE ?? netSalesE;
      const compSalesE = vals.get("COMP_SALES_PCT");
      const newGpE = vals.get("NEW_VEHICLE_GP");
      const usedGpE = vals.get("USED_VEHICLE_GP");
      const fixedGpE = vals.get("FIXED_OPS_GP");
      const fixedGmE = vals.get("FIXED_OPS_GM_PCT");
      const fiGpE = vals.get("FI_GP");
      const wholeGpE = vals.get("WHOLESALE_OTHER_GP");
      const newGpuE = vals.get("NEW_GPU");
      const usedGpuE = vals.get("USED_GPU");
      const fiPruE = vals.get("FI_PRU");
      const totGpuE = vals.get("TOTAL_GPU");
      const cogsE = vals.get("COGS");
      const gpE = vals.get("GROSS_PROFIT");
      const gmE = vals.get("GROSS_MARGIN_PCT");
      const sgaE = vals.get("SGA_EXPENSE");
      const sgaToGpE = vals.get("SGA_TO_GP_PCT");
      const sgaToRevE = vals.get("SGA_TO_REV_PCT");
      const fixedAbsE = vals.get("FIXED_ABSORPTION_PCT");
      const fpIntE = vals.get("FLOORPLAN_INT");
      const fpCovE = vals.get("FLOORPLAN_COV_X");
      const daE = vals.get("DA_EXPENSE");
      const otherOpexE = vals.get("OTHER_OPEX");
      const ebitE = vals.get("EBIT");
      const ebitMgnE = vals.get("EBIT_MARGIN_PCT");
      const ebitdaE = vals.get("ADJ_EBITDA");
      const invE = vals.get("INVENTORY");
      const apE = vals.get("ACCOUNTS_PAYABLE");
      const apToInvE = vals.get("AP_TO_INV_PCT");
      const invTurnE = vals.get("INV_TURNOVER");
      const dioE = vals.get("DIO_DAYS");
      const ocfE = vals.get("OCF");
      const capexE = vals.get("CAPEX");
      const fcfE = vals.get("FCF");
      const fcfMgnE = vals.get("FCF_MARGIN_PCT");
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
      let begStoresInv = false;
      let openStoresInv = false;
      let endStoresInv = false;
      let newUnitsInv = false;
      let usedUnitsInv = false;
      let totUnitsInv = false;
      let totRevInv = false;
      let gmInv = false;
      let invInv = false;
      let debtInv = false;
      let cashInv = false;

      if (begStoresE && begStoresE.value < 0) {
        begStoresInv = true;
        pushCheck("AUTO_BEG_STORES_DOMAIN_ERR", `Negative Beginning Dealership/Store Count (${pc.label})`, ">= 0 stores", begStoresE.value, "STORES", "FAIL", `Beginning store/dealership count cannot be negative.`, [begStoresE.ref]);
      }
      if (openStoresE && openStoresE.value < 0) {
        openStoresInv = true;
        pushCheck("AUTO_OPENINGS_DOMAIN_ERR", `Negative Store/Dealership Openings (${pc.label})`, ">= 0 stores", openStoresE.value, "STORES", "FAIL", `New store/dealership openings/acquisitions cannot be negative.`, [openStoresE.ref]);
      }
      if (endStoresE && endStoresE.value < 0) {
        endStoresInv = true;
        pushCheck("AUTO_STORES_DOMAIN_ERR", `Negative Ending Dealership/Store Count (${pc.label})`, ">= 0 stores", endStoresE.value, "STORES", "FAIL", `Ending store/dealership count cannot be negative.`, [endStoresE.ref]);
      }
      if (newUnitsE && newUnitsE.value < 0) {
        newUnitsInv = true;
        pushCheck("AUTO_NEW_UNITS_DOMAIN_ERR", `Negative New Retail Vehicle Units (${pc.label})`, ">= 0 units", newUnitsE.value, "UNITS", "FAIL", `New retail vehicle units cannot be negative.`, [newUnitsE.ref]);
      }
      if (usedUnitsE && usedUnitsE.value < 0) {
        usedUnitsInv = true;
        pushCheck("AUTO_USED_UNITS_DOMAIN_ERR", `Negative Used Retail Vehicle Units (${pc.label})`, ">= 0 units", usedUnitsE.value, "UNITS", "FAIL", `Used retail vehicle units cannot be negative.`, [usedUnitsE.ref]);
      }
      if (totUnitsE && totUnitsE.value <= 0) {
        totUnitsInv = true;
        pushCheck("AUTO_TOTAL_UNITS_DOMAIN_ERR", `Non-Positive Total Retail Vehicle Units (${pc.label})`, "> 0 units", totUnitsE.value, "UNITS", "FAIL", `Total retail vehicle units must be positive.`, [totUnitsE.ref]);
      }
      if (totRevE && totRevE.value <= 0) {
        totRevInv = true;
        pushCheck("AUTO_REV_DOMAIN_ERR", `Non-Positive Total Revenue (${pc.label})`, "> 0", totRevE.value, "CURRENCY", "FAIL", `Total Dealership / Parts Revenue must be positive.`, [totRevE.ref], undefined, totRevE.ccy);
      }
      if (gmE && gmE.value > 1.0) {
        gmInv = true;
        pushCheck("AUTO_GM_DOMAIN_ERR", `Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(1)}%) cannot exceed 100.0%.`, [gmE.ref]);
      }
      if (invE && invE.value <= 0) {
        invInv = true;
        pushCheck("AUTO_INV_DOMAIN_ERR", `Non-Positive Vehicle/Parts Inventory (${pc.label})`, "> 0", invE.value, "CURRENCY", "FAIL", `Vehicle/parts inventory must be positive.`, [invE.ref], undefined, invE.ccy);
      }
      if (debtE && debtE.value < 0) {
        debtInv = true;
        pushCheck("AUTO_DEBT_DOMAIN_ERR", `Negative Total Debt (${pc.label})`, ">= 0", debtE.value, "CURRENCY", "FAIL", `Total Debt cannot be negative.`, [debtE.ref], undefined, debtE.ccy);
      }
      if (cashE && cashE.value < 0) {
        cashInv = true;
        pushCheck("AUTO_CASH_DOMAIN_ERR", `Negative Cash / Bank Overdraft (${pc.label})`, ">= 0", cashE.value, "CURRENCY", "FAIL", `Cash (${formatAutoDlrMoney(cashE.value, cashE.ccy)}) is negative (bank overdraft).`, [cashE.ref], undefined, cashE.ccy);
      }
      if (ebitdaE && ebitdaE.value <= 0 && netLevE && netLevE.value !== 0) {
        pushCheck("AUTO_NET_LEVERAGE_DOMAIN_ERR", `Net Leverage Reported on Non-Positive EBITDA (${pc.label})`, "N/M (EBITDA <= 0)", netLevE.value, "MULTIPLE", "FAIL", `Reported Net Leverage (${netLevE.value.toFixed(2)}x) is economically meaningless (N/M) when Adjusted EBITDA is non-positive.`, [ebitdaE.ref, netLevE.ref]);
      }

      const seriesKey = pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H" ? pInfo.kind : undefined;

      // 1. Store / Dealership Count Rollforward & Carryforward
      if (begStoresE && !begStoresInv && openStoresE && !openStoresInv && closeStoresE && endStoresE && !endStoresInv) {
        const netOtherVal = otherStoresE ? otherStoresE.value : 0;
        const expEnd = begStoresE.value + openStoresE.value - Math.abs(closeStoresE.value) + netOtherVal;
        const diff = endStoresE.value - expEnd;
        const otherPart = otherStoresE ? ` + Net Other (${netOtherVal >= 0 ? "+" : ""}${netOtherVal.toFixed(0)})` : "";
        pushCheck(
          "AUTO_STORE_ROLLFORWARD",
          `Dealership / Store Count Rollforward (Beg + Openings − Closures${otherStoresE ? " + Other" : ""}) (${pc.label})`,
          expEnd,
          endStoresE.value,
          "STORES",
          Math.abs(diff) <= 0.01 ? "PASS" : "FAIL",
          `Beg (${begStoresE.value.toFixed(0)}) + Openings/Acq (${openStoresE.value.toFixed(0)}) − Closures/Divest (${Math.abs(closeStoresE.value).toFixed(0)})${otherPart} = ${expEnd.toFixed(0)} vs Ending ${endStoresE.value.toFixed(0)}.`,
          [begStoresE.ref, openStoresE.ref, closeStoresE.ref, ...(otherStoresE ? [otherStoresE.ref] : []), endStoresE.ref],
          diff,
        );
      }
      const prevSt = seriesKey ? prevSeriesEndStores.get(seriesKey) : undefined;
      if (prevSt && begStoresE && !begStoresInv && isConsecutivePeriod(prevSt.pInfo, pInfo)) {
        const diff = begStoresE.value - prevSt.value;
        pushCheck(
          "AUTO_STORE_CARRYFORWARD",
          `Dealership / Store Carryforward (${prevSt.period} End → ${pc.label} Beg)`,
          prevSt.value,
          begStoresE.value,
          "STORES",
          Math.abs(diff) <= 0.01 ? "PASS" : "FAIL",
          `${prevSt.period} Ending Stores (${prevSt.value.toFixed(0)}) vs ${pc.label} Beginning Stores (${begStoresE.value.toFixed(0)}).`,
          [prevSt.ref, begStoresE.ref],
          diff,
        );
      }
      if (seriesKey && endStoresE && !endStoresInv) {
        prevSeriesEndStores.set(seriesKey, { value: endStoresE.value, period: pc.label, pInfo, ref: endStoresE.ref });
      }

      // 2. Retail Vehicle Units Mix Bridge (New + Used = Total Retail Units)
      if (newUnitsE && !newUnitsInv && usedUnitsE && !usedUnitsInv && totUnitsE && !totUnitsInv) {
        const expUnits = newUnitsE.value + usedUnitsE.value;
        const diff = totUnitsE.value - expUnits;
        const unitTol = Math.max(1, 0.002 * Math.abs(expUnits));
        pushCheck(
          "AUTO_RETAIL_UNITS_MIX_PROOF",
          `Retail Vehicle Units Mix Bridge (New + Used = Total Retail Units) (${pc.label})`,
          expUnits,
          totUnitsE.value,
          "UNITS",
          Math.abs(diff) <= unitTol ? "PASS" : "FAIL",
          `New Units (${newUnitsE.value.toLocaleString("en-US")}) + Used Units (${usedUnitsE.value.toLocaleString("en-US")}) = ${expUnits.toLocaleString("en-US")} vs Total Retail Units ${totUnitsE.value.toLocaleString("en-US")}.`,
          [newUnitsE.ref, usedUnitsE.ref, totUnitsE.ref],
          diff,
        );
      }
      const effTotUnitsE =
        totUnitsE && !totUnitsInv
          ? totUnitsE
          : newUnitsE && !newUnitsInv && usedUnitsE && !usedUnitsInv
            ? { value: newUnitsE.value + usedUnitsE.value, ref: newUnitsE.ref, extraRefs: [usedUnitsE.ref], priority: 2, scale: 1, ccy: periodCcy }
            : usedUnitsE && !usedUnitsInv && !newUnitsE
              ? usedUnitsE
              : undefined;

      // 3. New & Used Vehicle Revenue Proofs (Units × ASP = Revenue)
      if (newUnitsE && !newUnitsInv && newUnitsE.value > 0 && newAspE && newRevE) {
        if (!hasCurrencyMismatch("New Vehicle Revenue", "CURRENCY", [newAspE, newRevE])) {
          const expNewRev = newUnitsE.value * newAspE.value;
          const diff = newRevE.value - expNewRev;
          const tol = Math.max(localMoneyTol(newRevE), 0.01 * Math.abs(expNewRev));
          pushCheck(
            "AUTO_NEW_VEHICLE_REV_PROOF",
            `New Vehicle Revenue Proof (New Units × New ASP) (${pc.label})`,
            expNewRev,
            newRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `New Units (${newUnitsE.value.toLocaleString("en-US")}) × New ASP (${formatAutoDlrMoney(newAspE.value, newRevE.ccy)}) = ${formatAutoDlrMoney(expNewRev, newRevE.ccy)} vs New Vehicle Revenue ${formatAutoDlrMoney(newRevE.value, newRevE.ccy)}.`,
            [newUnitsE.ref, newAspE.ref, ...entryRefs(newRevE)],
            diff,
            newRevE.ccy,
          );
        }
      }
      if (usedUnitsE && !usedUnitsInv && usedUnitsE.value > 0 && usedAspE && usedRevE) {
        if (!hasCurrencyMismatch("Used Vehicle Revenue", "CURRENCY", [usedAspE, usedRevE])) {
          const expUsedRev = usedUnitsE.value * usedAspE.value;
          const diff = usedRevE.value - expUsedRev;
          const tol = Math.max(localMoneyTol(usedRevE), 0.01 * Math.abs(expUsedRev));
          pushCheck(
            "AUTO_USED_VEHICLE_REV_PROOF",
            `Used Vehicle Revenue Proof (Used Units × Used ASP) (${pc.label})`,
            expUsedRev,
            usedRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Used Units (${usedUnitsE.value.toLocaleString("en-US")}) × Used ASP (${formatAutoDlrMoney(usedAspE.value, usedRevE.ccy)}) = ${formatAutoDlrMoney(expUsedRev, usedRevE.ccy)} vs Used Vehicle Revenue ${formatAutoDlrMoney(usedRevE.value, usedRevE.ccy)}.`,
            [usedUnitsE.ref, usedAspE.ref, ...entryRefs(usedRevE)],
            diff,
            usedRevE.ccy,
          );
        }
      }

      // 4. Unit Economics GPU & F&I PRU Proofs (New GPU, Used GPU, F&I PRU, Total Retail GPU)
      if (newUnitsE && !newUnitsInv && newUnitsE.value > 0 && newGpuE && newGpE) {
        if (!hasCurrencyMismatch("New Vehicle GPU", "PER_UNIT", [newGpuE, newGpE])) {
          const expNewGpu = newGpE.value / newUnitsE.value;
          const diff = newGpuE.value - expNewGpu;
          const tol = Math.max(15, 0.015 * Math.abs(expNewGpu));
          pushCheck(
            "AUTO_NEW_GPU_PROOF",
            `New Vehicle GPU Proof (New Vehicle GP ÷ New Units) (${pc.label})`,
            expNewGpu,
            newGpuE.value,
            "PER_UNIT",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `New Vehicle GP (${formatAutoDlrMoney(newGpE.value, newGpuE.ccy)}) / New Units (${newUnitsE.value.toLocaleString("en-US")}) = ${formatAutoDlrMoney(expNewGpu, newGpuE.ccy)}/unit vs reported ${formatAutoDlrMoney(newGpuE.value, newGpuE.ccy)}/unit.`,
            [...entryRefs(newGpE), newUnitsE.ref, newGpuE.ref],
            diff,
            newGpuE.ccy,
          );
        }
      }
      if (usedUnitsE && !usedUnitsInv && usedUnitsE.value > 0 && usedGpuE && usedGpE) {
        if (!hasCurrencyMismatch("Used Vehicle GPU", "PER_UNIT", [usedGpuE, usedGpE])) {
          const expUsedGpu = usedGpE.value / usedUnitsE.value;
          const diff = usedGpuE.value - expUsedGpu;
          const tol = Math.max(15, 0.015 * Math.abs(expUsedGpu));
          pushCheck(
            "AUTO_USED_GPU_PROOF",
            `Used Vehicle GPU Proof (Used Vehicle GP ÷ Used Units) (${pc.label})`,
            expUsedGpu,
            usedGpuE.value,
            "PER_UNIT",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Used Vehicle GP (${formatAutoDlrMoney(usedGpE.value, usedGpuE.ccy)}) / Used Units (${usedUnitsE.value.toLocaleString("en-US")}) = ${formatAutoDlrMoney(expUsedGpu, usedGpuE.ccy)}/unit vs reported ${formatAutoDlrMoney(usedGpuE.value, usedGpuE.ccy)}/unit.`,
            [...entryRefs(usedGpE), usedUnitsE.ref, usedGpuE.ref],
            diff,
            usedGpuE.ccy,
          );
        }
      }
      const effFiGpE = fiGpE ?? fiRevE; // F&I revenue is ~100% gross profit in dealership accounting!
      if (effTotUnitsE && effTotUnitsE.value > 0 && fiPruE && effFiGpE) {
        if (!hasCurrencyMismatch("F&I PRU", "PER_UNIT", [fiPruE, effFiGpE])) {
          const expFiPru = effFiGpE.value / effTotUnitsE.value;
          const diff = fiPruE.value - expFiPru;
          const tol = Math.max(15, 0.015 * Math.abs(expFiPru));
          pushCheck(
            "AUTO_FI_PRU_PROOF",
            `F&I Gross Profit per Retail Unit (PRU) Proof (${pc.label})`,
            expFiPru,
            fiPruE.value,
            "PER_UNIT",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `F&I GP (${formatAutoDlrMoney(effFiGpE.value, fiPruE.ccy)}) / Retail Units (${effTotUnitsE.value.toLocaleString("en-US")}) = ${formatAutoDlrMoney(expFiPru, fiPruE.ccy)}/unit vs reported ${formatAutoDlrMoney(fiPruE.value, fiPruE.ccy)}/unit.`,
            [...entryRefs(effFiGpE), ...entryRefs(effTotUnitsE), fiPruE.ref],
            diff,
            fiPruE.ccy,
          );
        }
      }
      if (effTotUnitsE && effTotUnitsE.value > 0 && totGpuE) {
        const retailGpParts = [newGpE, usedGpE, effFiGpE].filter((x): x is ValEntry => Boolean(x));
        if (retailGpParts.length >= 2) {
          if (!hasCurrencyMismatch("Total Retail GPU", "PER_UNIT", [...retailGpParts, totGpuE])) {
            const expFrontBack = retailGpParts.reduce((s, e) => s + e.value, 0) / effTotUnitsE.value;
            const expAllGp = gpE && gpE.ccy === totGpuE.ccy ? gpE.value / effTotUnitsE.value : undefined;
            const useAll = expAllGp !== undefined && Math.abs(totGpuE.value - expAllGp) < Math.abs(totGpuE.value - expFrontBack);
            const expTotGpu = useAll ? expAllGp! : expFrontBack;
            const diff = totGpuE.value - expTotGpu;
            const tol = Math.max(20, 0.015 * Math.abs(expTotGpu));
            pushCheck(
              "AUTO_TOTAL_GPU_PROOF",
              `Total Retail GPU Proof (${useAll ? "Total GP" : "Vehicle + F&I GP"} ÷ Retail Units) (${pc.label})`,
              expTotGpu,
              totGpuE.value,
              "PER_UNIT",
              Math.abs(diff) <= tol ? "PASS" : "FAIL",
              `${useAll ? "Total GP" : "Retail Vehicle + F&I GP"} / Retail Units (${effTotUnitsE.value.toLocaleString("en-US")}) = ${formatAutoDlrMoney(expTotGpu, totGpuE.ccy)}/unit vs reported ${formatAutoDlrMoney(totGpuE.value, totGpuE.ccy)}/unit.`,
              [...(useAll ? [gpE!.ref] : retailGpParts.flatMap((e) => entryRefs(e))), ...entryRefs(effTotUnitsE), totGpuE.ref],
              diff,
              totGpuE.ccy,
            );
          }
        }
      }

      // 5. Dealership / Aftermarket Revenue Mix Bridge
      const hasAdditiveRevCcyMismatch =
        additiveMismatchKeys.has("NEW_VEHICLE_REV") ||
        additiveMismatchKeys.has("USED_VEHICLE_REV") ||
        additiveMismatchKeys.has("FIXED_OPS_REV") ||
        additiveMismatchKeys.has("FI_REV") ||
        additiveMismatchKeys.has("WHOLESALE_OTHER_REV") ||
        additiveMismatchKeys.has("DIY_SALES") ||
        additiveMismatchKeys.has("DIFM_SALES");
      const dlrRevParts = [newRevE, usedRevE, fixedRevE, fiRevE, wholeRevE].filter((x): x is ValEntry => Boolean(x));
      const partsRevParts = [diySalesE, difmSalesE, wholeRevE].filter((x): x is ValEntry => Boolean(x));
      const revParts = dlrRevParts.length >= 2 ? dlrRevParts : partsRevParts.length >= 2 ? partsRevParts : [];
      if (totRevE && !totRevInv && revParts.length >= 2 && !hasAdditiveRevCcyMismatch) {
        if (!hasCurrencyMismatch("Dealership / Aftermarket Revenue Mix", "CURRENCY", [...revParts, totRevE])) {
          const expRev = revParts.reduce((s, e) => s + e.value, 0);
          const diff = totRevE.value - expRev;
          const tol = localMoneyTol(...revParts, totRevE);
          pushCheck(
            "AUTO_REV_MIX_PROOF",
            `Dealership / Aftermarket Revenue Mix Bridge (${pc.label})`,
            expRev,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of automotive revenue streams = ${formatAutoDlrMoney(expRev, totRevE.ccy)} vs Total Revenue ${formatAutoDlrMoney(totRevE.value, totRevE.ccy)}.`,
            [...revParts.flatMap((e) => entryRefs(e)), totRevE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 6. Segment Gross Profit Mix Bridge & Consolidated Gross Profit Bridge & Margin %
      const hasAdditiveGpCcyMismatch =
        additiveMismatchKeys.has("NEW_VEHICLE_GP") ||
        additiveMismatchKeys.has("USED_VEHICLE_GP") ||
        additiveMismatchKeys.has("FIXED_OPS_GP") ||
        additiveMismatchKeys.has("FI_GP") ||
        additiveMismatchKeys.has("WHOLESALE_OTHER_GP");
      const hasCompleteVehicleFixedGp = Boolean(newGpE && usedGpE && fixedGpE);
      const gpParts = [
        newGpE,
        usedGpE,
        fixedGpE,
        fiGpE ?? (hasCompleteVehicleFixedGp && !isUsedOnlyPeer && fiRevE ? fiRevE : undefined),
        wholeGpE,
      ].filter((x): x is ValEntry => Boolean(x));
      if (gpE && gpParts.length >= 2 && !hasAdditiveGpCcyMismatch) {
        if (!hasCurrencyMismatch("Gross Profit Mix", "CURRENCY", [...gpParts, gpE])) {
          const expGpMix = gpParts.reduce((s, e) => s + e.value, 0);
          const diff = gpE.value - expGpMix;
          const tol = localMoneyTol(...gpParts, gpE);
          pushCheck(
            "AUTO_GP_MIX_PROOF",
            `Dealership Gross Profit Mix Bridge (New + Used + Fixed Ops + F&I${wholeGpE ? " + Wholesale" : ""}) (${pc.label})`,
            expGpMix,
            gpE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of segment Gross Profits = ${formatAutoDlrMoney(expGpMix, gpE.ccy)} vs Total Gross Profit ${formatAutoDlrMoney(gpE.value, gpE.ccy)}.`,
            [...gpParts.flatMap((e) => entryRefs(e)), gpE.ref],
            diff,
            gpE.ccy,
          );
        }
      }
      if (totRevE && !totRevInv && cogsE && gpE) {
        if (!hasCurrencyMismatch("Gross Profit Bridge", "CURRENCY", [totRevE, cogsE, gpE])) {
          const effCogs = expenseOutflow(cogsE);
          const expGp = totRevE.value - effCogs;
          const diff = gpE.value - expGp;
          const tol = localMoneyTol(totRevE, cogsE, gpE);
          pushCheck(
            "AUTO_GROSS_PROFIT_PROOF",
            `Consolidated Gross Profit Bridge (Total Revenue − Cost of Sales) (${pc.label})`,
            expGp,
            gpE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Revenue (${formatAutoDlrMoney(totRevE.value, gpE.ccy)}) − Cost of Sales (${formatAutoDlrMoney(effCogs, gpE.ccy)}) = ${formatAutoDlrMoney(expGp, gpE.ccy)} vs Gross Profit ${formatAutoDlrMoney(gpE.value, gpE.ccy)}.`,
            [totRevE.ref, cogsE.ref, gpE.ref],
            diff,
            gpE.ccy,
          );
        }
      }
      const effGpVal = gpE ? gpE.value : totRevE && cogsE && totRevE.ccy === cogsE.ccy ? totRevE.value - expenseOutflow(cogsE) : undefined;
      if (totRevE && !totRevInv && gmE && !gmInv && (gpE || cogsE)) {
        const gmEntries = [totRevE, ...(gpE ? [gpE] : [cogsE!])];
        if (!hasCurrencyMismatch("Gross Margin", "PERCENT", gmEntries)) {
          const expGm = effGpVal! / totRevE.value;
          const diff = gmE.value - expGm;
          pushCheck(
            "AUTO_GROSS_MARGIN_PROOF",
            `Consolidated Gross Margin Proof (Gross Profit ÷ Total Revenue) (${pc.label})`,
            expGm,
            gmE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Gross Profit (${formatAutoDlrMoney(effGpVal!, totRevE.ccy)}) / Total Revenue (${formatAutoDlrMoney(totRevE.value, totRevE.ccy)}) = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
            [...gmEntries.map((e) => e.ref), gmE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (fixedRevE && fixedRevE.value > 0 && fixedGpE && fixedGmE) {
        if (!hasCurrencyMismatch("Fixed Operations Gross Margin", "PERCENT", [fixedRevE, fixedGpE])) {
          const expFgm = fixedGpE.value / fixedRevE.value;
          const diff = fixedGmE.value - expFgm;
          pushCheck(
            "AUTO_FIXED_OPS_GM_PROOF",
            `Parts & Service (Fixed Ops) Gross Margin Proof (${pc.label})`,
            expFgm,
            fixedGmE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Fixed Ops GP (${formatAutoDlrMoney(fixedGpE.value, fixedRevE.ccy)}) / Fixed Ops Rev (${formatAutoDlrMoney(fixedRevE.value, fixedRevE.ccy)}) = ${(expFgm * 100).toFixed(2)}% vs reported ${(fixedGmE.value * 100).toFixed(2)}%.`,
            [...entryRefs(fixedGpE), ...entryRefs(fixedRevE), fixedGmE.ref],
            diff,
            fixedRevE.ccy,
          );
        }
      }

      // 7. SG&A % of Gross Profit, SG&A % of Revenue, Fixed Ops Absorption, EBIT Bridge, EBIT Margin & Floorplan Coverage
      const sgaOutVal = sgaE ? expenseOutflow(sgaE) : undefined;
      const hasSgaSignConflict = Boolean(cogsE && cogsE.value > 0 && sgaE && sgaE.value < 0);
      if (hasSgaSignConflict) {
        pushCheck(
          "AUTO_SGA_SIGN_ERR",
          `Expense Sign-Convention Conflict on SG&A (${pc.label})`,
          ">= 0 (matching positive COGS)",
          sgaE!.value,
          "CURRENCY",
          "FAIL",
          `SG&A (${formatAutoDlrMoney(sgaE!.value, sgaE!.ccy)}) is negative while Cost of Sales (${formatAutoDlrMoney(cogsE!.value, cogsE!.ccy)}) is positive — possible sign-flip error.`,
          [cogsE!.ref, sgaE!.ref],
          undefined,
          sgaE!.ccy,
        );
      }
      const isPositiveExpenseSheet = Boolean((cogsE && cogsE.value > 0) || (sgaE && sgaE.value > 0));
      const fpIntIsNetCredit = Boolean(fpIntE && fpIntE.value < 0 && isPositiveExpenseSheet);
      const fpIntOutVal = fpIntE ? (fpIntIsNetCredit ? fpIntE.value : expenseOutflow(fpIntE)) : undefined;
      const daOutVal = daE ? expenseOutflow(daE) : undefined;
      // RT88-09: Follow SG&A sign convention on Other OpEx so negative net divestiture gains (+EBIT) work cleanly!
      const otherOpexSignedOutVal = otherOpexE
        ? sgaE && sgaE.value < 0 && !hasSgaSignConflict
          ? -otherOpexE.value
          : otherOpexE.value
        : undefined;

      if (sgaE && effGpVal !== undefined && effGpVal > 0 && sgaToGpE) {
        const sgEntries = [sgaE, ...(gpE ? [gpE] : [totRevE!, cogsE!])];
        if (!hasCurrencyMismatch("SG&A % of Gross Profit", "PERCENT", sgEntries)) {
          const expSgaGp = sgaOutVal! / effGpVal;
          const diff = sgaToGpE.value - expSgaGp;
          pushCheck(
            "AUTO_SGA_TO_GP_PROOF",
            `SG&A as % of Gross Profit Proof (SG&A ÷ Gross Profit) (${pc.label})`,
            expSgaGp,
            sgaToGpE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `SG&A (${formatAutoDlrMoney(sgaOutVal!, sgaE.ccy)}) / Gross Profit (${formatAutoDlrMoney(effGpVal, sgaE.ccy)}) = ${(expSgaGp * 100).toFixed(2)}% vs reported ${(sgaToGpE.value * 100).toFixed(2)}%.`,
            [...sgEntries.map((e) => e.ref), sgaToGpE.ref],
            diff,
            sgaE.ccy,
          );
        }
      }
      if (sgaE && totRevE && !totRevInv && sgaToRevE) {
        if (!hasCurrencyMismatch("SG&A % of Revenue", "PERCENT", [sgaE, totRevE])) {
          const expSgaRev = sgaOutVal! / totRevE.value;
          const diff = sgaToRevE.value - expSgaRev;
          pushCheck(
            "AUTO_SGA_TO_REV_PROOF",
            `SG&A as % of Revenue Proof (${pc.label})`,
            expSgaRev,
            sgaToRevE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `SG&A (${formatAutoDlrMoney(sgaOutVal!, totRevE.ccy)}) / Total Revenue (${formatAutoDlrMoney(totRevE.value, totRevE.ccy)}) = ${(expSgaRev * 100).toFixed(2)}% vs reported ${(sgaToRevE.value * 100).toFixed(2)}%.`,
            [sgaE.ref, totRevE.ref, sgaToRevE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (fixedGpE && sgaE && sgaOutVal! > 0 && fixedAbsE) {
        if (!hasCurrencyMismatch("Fixed Operations Absorption Rate", "PERCENT", [fixedGpE, sgaE])) {
          const expSgaOnly = fixedGpE.value / sgaOutVal!;
          const expWithFp =
            fpIntOutVal !== undefined && fpIntOutVal > 0 && fpIntE!.ccy === sgaE.ccy
              ? fixedGpE.value / (sgaOutVal! + fpIntOutVal)
              : undefined;
          const useWithFp = expWithFp !== undefined && Math.abs(fixedAbsE.value - expWithFp) < Math.abs(fixedAbsE.value - expSgaOnly);
          const expAbs = useWithFp ? expWithFp! : expSgaOnly;
          const diff = fixedAbsE.value - expAbs;
          pushCheck(
            "AUTO_FIXED_ABSORPTION_PROOF",
            `Fixed Operations Absorption Rate Proof (Fixed Ops GP ÷ ${useWithFp ? "(SG&A + Floorplan Int)" : "SG&A"}) (${pc.label})`,
            expAbs,
            fixedAbsE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Fixed Ops GP (${formatAutoDlrMoney(fixedGpE.value, sgaE.ccy)}) / ${useWithFp ? `SG&A + Floorplan Int (${formatAutoDlrMoney(sgaOutVal! + fpIntOutVal!, sgaE.ccy)})` : `SG&A (${formatAutoDlrMoney(sgaOutVal!, sgaE.ccy)})`} = ${(expAbs * 100).toFixed(2)}% vs reported ${(fixedAbsE.value * 100).toFixed(2)}%.`,
            [...entryRefs(fixedGpE), sgaE.ref, ...(useWithFp && fpIntE ? entryRefs(fpIntE) : []), fixedAbsE.ref],
            diff,
            sgaE.ccy,
          );
        }
      }
      if ((gpE || (totRevE && cogsE)) && sgaE && ebitE) {
        const ebEntries = [
          ...(gpE ? [gpE] : [totRevE!, cogsE!]),
          sgaE,
          ...(daE ? [daE] : []),
          ...(otherOpexE ? [otherOpexE] : []),
          ...(fpIntE ? [fpIntE] : []),
          ebitE,
        ];
        if (!hasCurrencyMismatch("Operating Income Bridge", "CURRENCY", ebEntries)) {
          const gpBase = gpE ? gpE.value : totRevE!.value - expenseOutflow(cogsE!);
          const othDed = otherOpexSignedOutVal ?? 0;
          const othDesc = otherOpexSignedOutVal !== undefined
            ? otherOpexSignedOutVal < 0
              ? ` + Other Op Income/Gain (${formatAutoDlrMoney(-otherOpexSignedOutVal, ebitE.ccy)})`
              : ` − Other OpEx (${formatAutoDlrMoney(otherOpexSignedOutVal, ebitE.ccy)})`
            : "";
          const othSuf = otherOpexSignedOutVal !== undefined ? (otherOpexSignedOutVal < 0 ? " + Other Op Gain" : " − Other OpEx") : "";
          const candidates: Array<{ exp: number; desc: string; suffix: string }> = [
            {
              exp: gpBase - sgaOutVal! - othDed,
              desc: `Gross Profit (${formatAutoDlrMoney(gpBase, ebitE.ccy)}) − SG&A (${formatAutoDlrMoney(sgaOutVal!, ebitE.ccy)})${othDesc}`,
              suffix: othSuf,
            },
          ];
          if (daOutVal !== undefined) {
            candidates.push({
              exp: gpBase - sgaOutVal! - othDed - daOutVal,
              desc: `Gross Profit (${formatAutoDlrMoney(gpBase, ebitE.ccy)}) − SG&A (${formatAutoDlrMoney(sgaOutVal!, ebitE.ccy)})${othDesc} − D&A (${formatAutoDlrMoney(daOutVal, ebitE.ccy)})`,
              suffix: `${othSuf} − D&A`,
            });
          }
          // Floorplan interest is reported in Operating Expenses by some dealers (PAG/GPI) and below Operating Income by others (AN/LAD)!
          if (fpIntOutVal !== undefined) {
            for (const base of [...candidates]) {
              candidates.push({
                exp: base.exp - fpIntOutVal,
                desc: `${base.desc} ${fpIntOutVal < 0 ? `+ Floorplan Credit (${formatAutoDlrMoney(-fpIntOutVal, ebitE.ccy)})` : `− Floorplan Int (${formatAutoDlrMoney(fpIntOutVal, ebitE.ccy)})`}`,
                suffix: `${base.suffix} − Floorplan Int`,
              });
            }
          }
          let best = candidates[0]!;
          for (const c of candidates) {
            if (Math.abs(ebitE.value - c.exp) < Math.abs(ebitE.value - best.exp)) best = c;
          }
          const diff = ebitE.value - best.exp;
          const tol = localMoneyTol(...ebEntries);
          pushCheck(
            "AUTO_EBIT_BRIDGE_PROOF",
            `Operating Income (EBIT) Bridge Proof (GP − SG&A${best.suffix}) (${pc.label})`,
            best.exp,
            ebitE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${best.desc} = ${formatAutoDlrMoney(best.exp, ebitE.ccy)} vs reported EBIT ${formatAutoDlrMoney(ebitE.value, ebitE.ccy)}.`,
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
            "AUTO_EBIT_MARGIN_PROOF",
            `Operating (EBIT) Margin Proof (${pc.label})`,
            expEbitMgn,
            ebitMgnE.value,
            "PERCENT",
            Math.abs(diff) <= tightMarginPctTol ? "PASS" : "FAIL",
            `Operating Income (${formatAutoDlrMoney(ebitE.value, totRevE.ccy)}) / Total Revenue (${formatAutoDlrMoney(totRevE.value, totRevE.ccy)}) = ${(expEbitMgn * 100).toFixed(2)}% vs reported ${(ebitMgnE.value * 100).toFixed(2)}%.`,
            [ebitE.ref, totRevE.ref, ebitMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (fpIntE && fpIntIsNetCredit && fpCovE && fpCovE.value > 0) {
        pushCheck(
          "AUTO_FLOORPLAN_DOMAIN_ERR",
          `Positive Floorplan Coverage on Net Floorplan Credit (${pc.label})`,
          "N/M (Net Floorplan Credit)",
          fpCovE.value,
          "MULTIPLE",
          "FAIL",
          `Floorplan interest (${formatAutoDlrMoney(fpIntE.value, fpIntE.ccy)}) is a net assistance credit on a positive-expense sheet; positive coverage (${fpCovE.value.toFixed(2)}x) is invalid.`,
          [...entryRefs(fpIntE), fpCovE.ref],
        );
      } else if (fpIntE && fpIntOutVal! > 0 && (ebitE || ebitdaE) && fpCovE) {
        const covNumE = ebitE ?? ebitdaE!;
        if (!hasCurrencyMismatch("Floorplan Interest Coverage", "MULTIPLE", [covNumE, fpIntE])) {
          const cands: Array<{ exp: number; lbl: string; ref: AutoDlrCellRef }> = [];
          if (ebitE && ebitE.ccy === fpIntE.ccy) cands.push({ exp: ebitE.value / fpIntOutVal!, lbl: "EBIT", ref: ebitE.ref });
          if (ebitdaE && ebitdaE.ccy === fpIntE.ccy) cands.push({ exp: ebitdaE.value / fpIntOutVal!, lbl: "Adj. EBITDA", ref: ebitdaE.ref });
          let best = cands[0]!;
          for (const c of cands) if (Math.abs(fpCovE.value - c.exp) < Math.abs(fpCovE.value - best.exp)) best = c;
          const diff = fpCovE.value - best.exp;
          const tol = Math.max(0.1, 0.015 * Math.abs(best.exp));
          const negEbitNote = best.lbl === "Adj. EBITDA" && ebitE && ebitE.value <= 0 ? ` (Note: GAAP EBIT is non-positive at ${formatAutoDlrMoney(ebitE.value, ebitE.ccy)})` : "";
          pushCheck(
            "AUTO_FLOORPLAN_COVERAGE_PROOF",
            `Floorplan Interest Coverage Proof (${best.lbl} ÷ Floorplan Interest) (${pc.label})`,
            best.exp,
            fpCovE.value,
            "MULTIPLE",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `${best.lbl} / Floorplan Interest (${formatAutoDlrMoney(fpIntOutVal!, fpIntE.ccy)}) = ${best.exp.toFixed(2)}x vs reported ${fpCovE.value.toFixed(2)}x.${negEbitNote}`,
            [best.ref, ...entryRefs(fpIntE), fpCovE.ref],
            diff,
          );
        }
      }
      // Aftermarket Auto Parts Signature Working-Capital Proof: Accounts Payable / Inventory (AutoZone/O'Reilly/AAP)
      if (apE && invE && !invInv && apToInvE) {
        if (!hasCurrencyMismatch("AP-to-Inventory Ratio", "PERCENT", [apE, invE])) {
          const expApInv = apE.value / invE.value;
          const diff = apToInvE.value - expApInv;
          pushCheck(
            "AUTO_AP_TO_INV_PROOF",
            `Accounts Payable to Inventory Ratio Proof (AP ÷ Inventory) (${pc.label})`,
            expApInv,
            apToInvE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Accounts Payable (${formatAutoDlrMoney(apE.value, invE.ccy)}) / Inventory (${formatAutoDlrMoney(invE.value, invE.ccy)}) = ${(expApInv * 100).toFixed(2)}% vs reported ${(apToInvE.value * 100).toFixed(2)}%.`,
            [apE.ref, invE.ref, apToInvE.ref],
            diff,
            invE.ccy,
          );
        }
      }

      // 8. Inventory Turnover & DIO (53-week dual-candidate, Ending or Avg Inventory, 365/360)
      const prevInv = seriesKey ? prevSeriesEndInv.get(seriesKey) : undefined;
      const avgInvVal =
        invE && !invInv && prevInv && prevInv.ccy === invE.ccy && isConsecutivePeriod(prevInv.pInfo, pInfo) && prevInv.value > 0
          ? (prevInv.value + invE.value) / 2
          : undefined;
      if (!isAmbiguousYtd && cogsE && invE && !invInv && invTurnE) {
        if (!hasCurrencyMismatch("Inventory Turnover", "TURNS", [cogsE, invE])) {
          let bestTurn: { exp: number; useAvg: boolean; annCogs: number } | undefined;
          for (const af of annFactors) {
            const annCogs = expenseOutflow(cogsE) * af;
            const cEnd = { exp: annCogs / invE.value, useAvg: false, annCogs };
            if (!bestTurn || Math.abs(invTurnE.value - cEnd.exp) < Math.abs(invTurnE.value - bestTurn.exp)) bestTurn = cEnd;
            if (avgInvVal !== undefined) {
              const cAvg = { exp: annCogs / avgInvVal, useAvg: true, annCogs };
              if (Math.abs(invTurnE.value - cAvg.exp) < Math.abs(invTurnE.value - bestTurn.exp)) bestTurn = cAvg;
            }
          }
          const bt = bestTurn!;
          const diff = invTurnE.value - bt.exp;
          const turnTol = Math.max(0.08, 0.015 * Math.abs(bt.exp));
          pushCheck(
            "AUTO_INV_TURNOVER_PROOF",
            `Vehicle / Parts Inventory Turnover Proof (Annualized COGS ÷ ${bt.useAvg ? "Avg " : ""}Inventory) (${pc.label})`,
            bt.exp,
            invTurnE.value,
            "TURNS",
            Math.abs(diff) <= turnTol ? "PASS" : "FAIL",
            `COGS (${formatAutoDlrMoney(bt.annCogs, cogsE.ccy)}) / ${bt.useAvg ? `Avg Inventory (${formatAutoDlrMoney(avgInvVal!, invE.ccy)})` : `Inventory (${formatAutoDlrMoney(invE.value, invE.ccy)})`} = ${bt.exp.toFixed(2)}x vs reported ${invTurnE.value.toFixed(2)}x.`,
            [cogsE.ref, ...(bt.useAvg && prevInv ? [prevInv.ref] : []), invE.ref, invTurnE.ref],
            diff,
          );
        }
      }
      if (!isAmbiguousYtd && cogsE && expenseOutflow(cogsE) > 0 && invE && !invInv && dioE) {
        if (!hasCurrencyMismatch("Days Inventory Outstanding", "DAYS", [cogsE, invE])) {
          const dioCands: Array<{ exp: number; days: number; useAvg: boolean; annCogs: number }> = [];
          for (const af of annFactors) {
            const annCogs = expenseOutflow(cogsE) * af;
            dioCands.push({ exp: (invE.value / annCogs) * 365, days: 365, useAvg: false, annCogs });
            dioCands.push({ exp: (invE.value / annCogs) * 360, days: 360, useAvg: false, annCogs });
            if (avgInvVal !== undefined) {
              dioCands.push({ exp: (avgInvVal / annCogs) * 365, days: 365, useAvg: true, annCogs });
              dioCands.push({ exp: (avgInvVal / annCogs) * 360, days: 360, useAvg: true, annCogs });
            }
          }
          let best = dioCands[0]!;
          for (const c of dioCands) if (Math.abs(dioE.value - c.exp) < Math.abs(dioE.value - best.exp)) best = c;
          const diff = dioE.value - best.exp;
          const dioTol = Math.max(1.0, 0.015 * Math.abs(best.exp));
          pushCheck(
            "AUTO_DIO_PROOF",
            `Days Inventory Outstanding (DIO) Proof (${best.useAvg ? "Avg " : ""}Inventory ÷ COGS × ${best.days}) (${pc.label})`,
            best.exp,
            dioE.value,
            "DAYS",
            Math.abs(diff) <= dioTol ? "PASS" : "FAIL",
            `${best.useAvg ? `Avg Inventory (${formatAutoDlrMoney(avgInvVal!, invE.ccy)})` : `Inventory (${formatAutoDlrMoney(invE.value, invE.ccy)})`} / Annualized COGS (${formatAutoDlrMoney(best.annCogs, cogsE.ccy)}) × ${best.days} = ${best.exp.toFixed(1)} days vs reported ${dioE.value.toFixed(1)} days.`,
            [...(best.useAvg && prevInv ? [prevInv.ref] : []), invE.ref, cogsE.ref, dioE.ref],
            diff,
          );
        }
      }
      if (seriesKey && invE && !invInv) {
        prevSeriesEndInv.set(seriesKey, { value: invE.value, ccy: invE.ccy, period: pc.label, pInfo, ref: invE.ref });
      }

      // 9. FCF Bridge, FCF Margin %, Net Debt Bridge & Net Leverage
      if (ocfE && capexE && fcfE) {
        if (!hasCurrencyMismatch("Free Cash Flow Bridge", "CURRENCY", [ocfE, capexE, fcfE])) {
          const expFcf = ocfE.value - Math.abs(capexE.value);
          const diff = fcfE.value - expFcf;
          const tol = localMoneyTol(ocfE, capexE, fcfE);
          pushCheck(
            "AUTO_FCF_BRIDGE_PROOF",
            `Free Cash Flow Bridge Proof (OCF − CapEx) (${pc.label})`,
            expFcf,
            fcfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `OCF (${formatAutoDlrMoney(ocfE.value, fcfE.ccy)}) − CapEx (${formatAutoDlrMoney(Math.abs(capexE.value), fcfE.ccy)}) = ${formatAutoDlrMoney(expFcf, fcfE.ccy)} vs FCF ${formatAutoDlrMoney(fcfE.value, fcfE.ccy)}.`,
            [ocfE.ref, capexE.ref, fcfE.ref],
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
            "AUTO_FCF_MARGIN_PROOF",
            `Free Cash Flow Margin Proof (FCF ÷ Total Revenue) (${pc.label})`,
            expFm,
            fcfMgnE.value,
            "PERCENT",
            Math.abs(diff) <= tightMarginPctTol ? "PASS" : "FAIL",
            `FCF (${formatAutoDlrMoney(effFcfE.value, totRevE.ccy)}) / Total Revenue (${formatAutoDlrMoney(totRevE.value, totRevE.ccy)}) = ${(expFm * 100).toFixed(2)}% vs reported ${(fcfMgnE.value * 100).toFixed(2)}%.`,
            [...fmEntries.map((e) => e.ref), fcfMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }
      if (debtE && !debtInv && cashE && !cashInv && netDebtE) {
        if (!hasCurrencyMismatch("Net Debt Bridge", "CURRENCY", [debtE, cashE, netDebtE])) {
          const expNd = debtE.value - cashE.value;
          const diff = netDebtE.value - expNd;
          const tol = localMoneyTol(debtE, cashE, netDebtE);
          pushCheck(
            "AUTO_NET_DEBT_PROOF",
            `Net Debt Bridge Proof (Total Debt − Cash) (${pc.label})`,
            expNd,
            netDebtE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Debt (${formatAutoDlrMoney(debtE.value, netDebtE.ccy)}) − Cash (${formatAutoDlrMoney(cashE.value, netDebtE.ccy)}) = ${formatAutoDlrMoney(expNd, netDebtE.ccy)} vs Net Debt ${formatAutoDlrMoney(netDebtE.value, netDebtE.ccy)}.`,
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
            "AUTO_NET_LEVERAGE_PROOF",
            `Net Leverage Proof (Net Debt ÷ Annualized Adj. EBITDA) (${pc.label})`,
            bestNl.exp,
            netLevE.value,
            "MULTIPLE",
            Math.abs(diff) <= levTol ? "PASS" : "FAIL",
            `Net Debt (${formatAutoDlrMoney(effNetDebtE.value, ebitdaE.ccy)}) / Annualized Adj. EBITDA (${formatAutoDlrMoney(ebitdaE.value * bestNl.af, ebitdaE.ccy)}) = ${bestNl.exp.toFixed(2)}x vs reported ${netLevE.value.toFixed(2)}x.`,
            [...nlEntries.map((e) => e.ref), netLevE.ref],
            diff,
          );
        }
      }

      // ── 5 Peer-Tiered AMBER Institutional Risk Watches ──
      if (compSalesE && compSalesE.value < 0) {
        pushCheck(
          "AUTO_WATCH_NEG_COMP_SALES",
          `Negative Same-Store Automotive Sales Watch (< 0.0%) (${pc.label})`,
          ">= 0.00%",
          compSalesE.value,
          "PERCENT",
          "WARNING",
          `Same-store sales (${(compSalesE.value * 100).toFixed(1)}%) turned negative — monitor new-car GPU normalization and consumer affordability.`,
          [compSalesE.ref],
        );
      }

      const repSgaGp = sgaToGpE?.value;
      const compSgaGp = sgaE && effGpVal !== undefined && effGpVal > 0 && (!gpE || sgaE.ccy === gpE.ccy) ? sgaOutVal! / effGpVal : undefined;
      const effSgaGp = repSgaGp ?? compSgaGp;
      const watchSgaGp = repSgaGp !== undefined && compSgaGp !== undefined ? Math.max(repSgaGp, compSgaGp) : effSgaGp;
      const sgaGpThreshold = isUsedOnlyPeer ? 0.85 : 0.72;
      if (!isAftermarketPartsPeer && watchSgaGp !== undefined && watchSgaGp > sgaGpThreshold) {
        const refs = compSgaGp !== undefined && (repSgaGp === undefined || compSgaGp > repSgaGp)
          ? [...(sgaToGpE ? [sgaToGpE.ref] : []), sgaE!.ref, ...(gpE ? [gpE.ref] : [totRevE!.ref, cogsE!.ref])]
          : [sgaToGpE!.ref];
        const thStr = `${(sgaGpThreshold * 100).toFixed(1)}%`;
        pushCheck(
          "AUTO_WATCH_HIGH_SGA_TO_GP",
          `Elevated Dealership SG&A % of Gross Profit Watch (> ${thStr}) (${pc.label})`,
          `<= ${(sgaGpThreshold * 100).toFixed(2)}%`,
          watchSgaGp,
          "PERCENT",
          "WARNING",
          `SG&A % of Gross Profit (${(watchSgaGp * 100).toFixed(1)}%) exceeds ${thStr} — dealership operating leverage is deteriorating as vehicle GPUs normalize.`,
          refs,
        );
      }

      const repAbs = fixedAbsE?.value;
      const compAbs = fixedGpE && sgaE && sgaOutVal! > 0 && fixedGpE.ccy === sgaE.ccy ? fixedGpE.value / sgaOutVal! : undefined;
      const effAbs = repAbs ?? compAbs;
      const watchAbs = repAbs !== undefined && compAbs !== undefined ? Math.min(repAbs, compAbs) : effAbs;
      if (watchAbs !== undefined && watchAbs < 0.85) {
        const refs = compAbs !== undefined && (repAbs === undefined || compAbs < repAbs)
          ? [...(fixedAbsE ? [fixedAbsE.ref] : []), ...entryRefs(fixedGpE!), sgaE!.ref]
          : [fixedAbsE!.ref];
        pushCheck(
          "AUTO_WATCH_LOW_FIXED_ABSORPTION",
          `Low Fixed Operations Absorption Watch (< 85.0%) (${pc.label})`,
          ">= 85.00%",
          watchAbs,
          "PERCENT",
          "WARNING",
          `Parts & Service absorption (${(watchAbs * 100).toFixed(1)}%) is below 85.0% — dealership depends on cyclical vehicle sales to cover store overhead.`,
          refs,
        );
      }

      const repEbitMgn = ebitMgnE?.value;
      const compEbitMgn = ebitE && totRevE && !totRevInv && ebitE.ccy === totRevE.ccy ? ebitE.value / totRevE.value : undefined;
      const effEbitMgn = repEbitMgn ?? compEbitMgn;
      const watchEbitMgn = repEbitMgn !== undefined && compEbitMgn !== undefined ? Math.min(repEbitMgn, compEbitMgn) : effEbitMgn;
      const ebitThreshold = isAftermarketPartsPeer ? 0.10 : 0.035;
      if (watchEbitMgn !== undefined && watchEbitMgn < ebitThreshold) {
        const refs = compEbitMgn !== undefined && (repEbitMgn === undefined || compEbitMgn < repEbitMgn)
          ? [...(ebitMgnE ? [ebitMgnE.ref] : []), ebitE!.ref, totRevE!.ref]
          : [ebitMgnE!.ref];
        const ebPctStr = `${(ebitThreshold * 100).toFixed(1)}%`;
        pushCheck(
          "AUTO_WATCH_LOW_EBIT_MARGIN",
          `Compressed Operating (EBIT) Margin Watch (< ${ebPctStr}) (${pc.label})`,
          `>= ${(ebitThreshold * 100).toFixed(2)}%`,
          watchEbitMgn,
          "PERCENT",
          "WARNING",
          `Operating Margin (${(watchEbitMgn * 100).toFixed(2)}%) is below ${ebPctStr} peer floor — watch floorplan expense and front-end GPU compression.`,
          refs,
        );
      }

      const repLev = netLevE?.value;
      const compLev = !isAmbiguousYtd && effNetDebtE && ebitdaE && ebitdaE.value > 0 && effNetDebtE.ccy === ebitdaE.ccy ? effNetDebtE.value / (ebitdaE.value * annFactor) : undefined;
      const effLev = repLev ?? compLev;
      const watchLev = repLev !== undefined && compLev !== undefined ? Math.max(repLev, compLev) : effLev;
      if (watchLev !== undefined && watchLev > 3.5) {
        const refs = compLev !== undefined && (repLev === undefined || compLev > repLev)
          ? [...(netLevE ? [netLevE.ref] : []), ...(netDebtE ? [netDebtE.ref] : [debtE!.ref, cashE!.ref]), ebitdaE!.ref]
          : [netLevE!.ref];
        pushCheck(
          "AUTO_WATCH_HIGH_NET_LEVERAGE",
          `Elevated Net Leverage Watch (> 3.5x) (${pc.label})`,
          "<= 3.50x",
          watchLev,
          "MULTIPLE",
          "WARNING",
          `Net Leverage (${watchLev.toFixed(2)}x) exceeds 3.5x institutional dealership / aftermarket credit threshold.`,
          refs,
        );
      }

      const effGm = gmE && !gmInv ? gmE.value : effGpVal !== undefined && totRevE && !totRevInv && (!gpE || gpE.ccy === totRevE.ccy) ? effGpVal / totRevE.value : undefined;
      const effInvTurn = invTurnE?.value ?? (!isAmbiguousYtd && cogsE && invE && !invInv && cogsE.ccy === invE.ccy ? (expenseOutflow(cogsE) * annFactor) / invE.value : undefined);
      const effDio = dioE?.value ?? (!isAmbiguousYtd && cogsE && expenseOutflow(cogsE) > 0 && invE && !invInv && cogsE.ccy === invE.ccy ? (invE.value / (expenseOutflow(cogsE) * annFactor)) * 365 : undefined);
      const effFcfMgn = fcfMgnE?.value ?? (effFcfE && totRevE && !totRevInv && effFcfE.ccy === totRevE.ccy ? effFcfE.value / totRevE.value : undefined);

      schedule.push({
        sheet: sheet.name,
        period: pc.label,
        periodColIdx: pc.col,
        currency: periodCcy,
        monthsInPeriod: pInfo.months,
        weeksInPeriod: pInfo.weeks,
        begStores: begStoresE?.value,
        storeOpenings: openStoresE?.value,
        storeClosures: closeStoresE?.value,
        storeNetOther: otherStoresE?.value,
        endStores: endStoresE?.value,
        newUnits: newUnitsE?.value,
        usedUnits: usedUnitsE?.value,
        totalRetailUnits: effTotUnitsE?.value,
        newAsp: newAspE?.value,
        newAspCcy: newAspE?.ccy,
        usedAsp: usedAspE?.value,
        usedAspCcy: usedAspE?.ccy,
        newVehicleRev: newRevE?.value,
        newVehicleRevCcy: newRevE?.ccy,
        usedVehicleRev: usedRevE?.value,
        usedVehicleRevCcy: usedRevE?.ccy,
        fixedOpsRev: fixedRevE?.value,
        fixedOpsRevCcy: fixedRevE?.ccy,
        fiRev: fiRevE?.value,
        fiRevCcy: fiRevE?.ccy,
        wholesaleOtherRev: wholeRevE?.value,
        wholesaleOtherRevCcy: wholeRevE?.ccy,
        diySales: diySalesE?.value,
        diySalesCcy: diySalesE?.ccy,
        difmSales: difmSalesE?.value,
        difmSalesCcy: difmSalesE?.ccy,
        totalRevenue: totRevE?.value,
        totalRevenueCcy: totRevE?.ccy,
        compSalesPct: compSalesE?.value,
        newVehicleGp: newGpE?.value,
        newVehicleGpCcy: newGpE?.ccy,
        usedVehicleGp: usedGpE?.value,
        usedVehicleGpCcy: usedGpE?.ccy,
        fixedOpsGp: fixedGpE?.value,
        fixedOpsGpCcy: fixedGpE?.ccy,
        fixedOpsGmPct: fixedGmE?.value,
        fiGp: effFiGpE?.value,
        fiGpCcy: effFiGpE?.ccy,
        wholesaleOtherGp: wholeGpE?.value,
        wholesaleOtherGpCcy: wholeGpE?.ccy,
        newGpu: newGpuE?.value,
        newGpuCcy: newGpuE?.ccy,
        usedGpu: usedGpuE?.value,
        usedGpuCcy: usedGpuE?.ccy,
        fiPru: fiPruE?.value,
        fiPruCcy: fiPruE?.ccy,
        totalGpu: totGpuE?.value,
        totalGpuCcy: totGpuE?.ccy,
        cogs: cogsE?.value,
        cogsCcy: cogsE?.ccy,
        grossProfit: effGpVal,
        grossProfitCcy: gpE?.ccy ?? totRevE?.ccy,
        grossProfitWasDerived: !gpE,
        grossMarginPct: effGm,
        sgaExpense: sgaE?.value,
        sgaExpenseCcy: sgaE?.ccy,
        sgaOutflow: sgaOutVal,
        sgaToGpPct: effSgaGp,
        sgaToRevPct: sgaToRevE?.value,
        fixedAbsorptionPct: effAbs,
        floorplanInt: fpIntE?.value,
        floorplanIntCcy: fpIntE?.ccy,
        floorplanCovX: fpCovE?.value,
        daExpense: daE?.value,
        otherOpex: otherOpexE?.value,
        ebit: ebitE?.value,
        ebitCcy: ebitE?.ccy,
        ebitMarginPct: effEbitMgn,
        adjEbitda: ebitdaE?.value,
        adjEbitdaCcy: ebitdaE?.ccy,
        inventory: invE?.value,
        inventoryCcy: invE?.ccy,
        invTurnover: effInvTurn,
        dioDays: effDio,
        ocf: ocfE?.value,
        ocfCcy: ocfE?.ccy,
        capex: capexE?.value,
        capexCcy: capexE?.ccy,
        fcf: effFcfE?.value,
        fcfCcy: effFcfE?.ccy,
        fcfMarginPct: effFcfMgn,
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

  const overallStatus: AutoDlrAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const chronoSchedule = schedule
    .map((s, idx) => ({ s, key: periodChronoKey(s.period, idx) }))
    .sort((a, b) => a.key - b.key)
    .map((x) => x.s);
  const latestRow = chronoSchedule.length > 0 ? chronoSchedule[chronoSchedule.length - 1] : undefined;
  const pickLatest = <K extends keyof AutoDlrPeriodSchedule>(k: K): AutoDlrPeriodSchedule | undefined => {
    for (let i = chronoSchedule.length - 1; i >= 0; i--) {
      if (chronoSchedule[i]![k] !== undefined) return chronoSchedule[i]!;
    }
    return undefined;
  };

  const latestStRow = pickLatest("endStores");
  const latestUnitsRow = pickLatest("totalRetailUnits");
  const latestRevRow = pickLatest("totalRevenue");
  const latestCompRow = pickLatest("compSalesPct");
  const latestGpuRow = pickLatest("totalGpu");
  const latestFiRow = pickLatest("fiPru");
  const latestGmRow = pickLatest("grossMarginPct");
  const latestAbsRow = pickLatest("fixedAbsorptionPct");
  const latestSgaGpRow = pickLatest("sgaToGpPct");
  const latestEbitRow = pickLatest("ebitMarginPct");
  const latestTurnRow = pickLatest("invTurnover");
  const latestDioRow = pickLatest("dioDays");
  const latestFcfRow = pickLatest("fcf");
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
      standardLabel: "Institutional Automotive Dealerships, Mobility Retailers & Aftermarket Auto Parts Chains",
      periodCount: schedule.length,
      latestPeriod: latestRow?.period,
      latestEndStores: latestStRow?.endStores,
      latestTotalRetailUnits: latestUnitsRow?.totalRetailUnits,
      latestTotalRevenue: latestRevRow?.totalRevenue,
      latestTotalRevenueCurrency: latestRevRow?.totalRevenueCcy ?? latestRevRow?.currency,
      latestCompSalesPct: latestCompRow?.compSalesPct,
      latestTotalGpu: latestGpuRow?.totalGpu,
      latestTotalGpuCurrency: latestGpuRow?.totalGpuCcy ?? latestGpuRow?.currency,
      latestFiPru: latestFiRow?.fiPru,
      latestFiPruCurrency: latestFiRow?.fiPruCcy ?? latestFiRow?.currency,
      latestGrossMarginPct: latestGmRow?.grossMarginPct,
      latestFixedAbsorptionPct: latestAbsRow?.fixedAbsorptionPct,
      latestSgaToGpPct: latestSgaGpRow?.sgaToGpPct,
      latestEbitMarginPct: latestEbitRow?.ebitMarginPct,
      latestInvTurnover: latestTurnRow?.invTurnover,
      latestDioDays: latestDioRow?.dioDays,
      latestFcf: latestFcfRow?.fcf,
      latestFcfCurrency: latestFcfRow?.fcfCcy ?? latestFcfRow?.currency,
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

export function buildAutoDealershipAuditMemoMarkdown(report: AutoDlrAuditReport, meta?: EngagementMetadata): string {
  const m = report.metrics;
  const lines: string[] = [];
  lines.push(`# Institutional Automotive Dealerships & Aftermarket Auto Parts Audit Memo`);
  lines.push("");
  if (meta?.clientName) lines.push(`- **Client / Target:** ${meta.clientName}`);
  if (meta?.engagementPeriod) lines.push(`- **Period:** ${meta.engagementPeriod}`);
  if (meta?.reviewer) lines.push(`- **Reviewer:** ${meta.reviewer}`);
  lines.push(`- **Source Workbook:** ${report.sourceName}`);
  lines.push(`- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`);
  lines.push(`- **Periods Audited:** ${m.periodCount}${m.latestPeriod ? ` (Latest: ${m.latestPeriod})` : ""}`);
  if (m.latestEndStores !== undefined) lines.push(`- **Ending Dealerships / Stores:** ${Math.round(m.latestEndStores).toLocaleString("en-US")}`);
  if (m.latestTotalRetailUnits !== undefined) lines.push(`- **Total Retail Vehicle Units:** ${Math.round(m.latestTotalRetailUnits).toLocaleString("en-US")}`);
  if (m.latestTotalRevenue !== undefined) lines.push(`- **Total Revenue:** ${formatAutoDlrMoney(m.latestTotalRevenue, m.latestTotalRevenueCurrency ?? m.latestCurrency)}`);
  if (m.latestTotalGpu !== undefined) lines.push(`- **Total Retail GPU:** ${formatAutoDlrMoney(m.latestTotalGpu, m.latestTotalGpuCurrency ?? m.latestCurrency)}/unit`);
  if (m.latestFiPru !== undefined) lines.push(`- **F&I PRU:** ${formatAutoDlrMoney(m.latestFiPru, m.latestFiPruCurrency ?? m.latestCurrency)}/unit`);
  if (m.latestFixedAbsorptionPct !== undefined) lines.push(`- **Fixed Operations Absorption:** ${(m.latestFixedAbsorptionPct * 100).toFixed(1)}%`);
  if (m.latestSgaToGpPct !== undefined) lines.push(`- **SG&A % of Gross Profit:** ${(m.latestSgaToGpPct * 100).toFixed(1)}%`);
  if (m.latestGrossMarginPct !== undefined) lines.push(`- **Gross Margin:** ${(m.latestGrossMarginPct * 100).toFixed(2)}%`);
  if (m.latestEbitMarginPct !== undefined) lines.push(`- **Operating (EBIT) Margin:** ${(m.latestEbitMarginPct * 100).toFixed(2)}%`);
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
