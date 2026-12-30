/**
 * Crossfoot v10.1.0 — Institutional MedTech, Robotic Surgery, Medical Devices & Clinical Diagnostics Audit Engine (#79)
 *
 * Zero-upload, browser-native institutional auditor covering global medical technology,
 * surgical robotics, implantable devices, diabetes/CGM & clinical diagnostics leaders:
 *   - Robotic Surgery & Orthopedic/Cardiovascular Devices: Intuitive Surgical (ISRG), Stryker (SYK),
 *     Medtronic (MDT), Boston Scientific (BSX), Edwards Lifesciences (EW), Zimmer Biomet (ZBH)
 *   - Diagnostics, CGM, Med-Supply & Imaging: Abbott Labs (ABT), Danaher Diagnostics (DHR),
 *     Becton Dickinson (BDX), DexCom (DXCM), GE HealthCare (GEHC), Siemens Healthineers (SHL, EUR),
 *     Alcon (ALC, CHF), Smith & Nephew (SN, GBP), ResMed (RMD), Hologic (HOLX), CooperCompanies (COO)
 *
 * Verifies 19 deterministic institutional MedTech proofs + multi-period carryforwards:
 *   1. Installed Base Rollforward & Carryforward: Beg Systems + Systems Placed/Shipped − Retirements/Deinstalls = End Installed Base
 *   2. Capital Systems Revenue Proof: Systems Placed × ASP (Average Selling Price) = Capital Systems Revenue
 *   3. Procedure Utilization Proof: Avg (or End) Installed Base × Annualized Procedures per System = Total Procedures
 *   4. Recurring Consumables / Instruments Revenue Proof: Total Procedures × Revenue per Procedure = Instruments & Accessories / Consumables Revenue
 *   5. Installed Base Pull-Through Proof: Avg (or End) Installed Base × Annual Revenue per System = Recurring Consumables/Service Revenue (when Procedures absent)
 *   6. Revenue Mix Bridge: Capital Systems + Consumables/Instruments + Service & Maintenance (+ Other) = Total Revenue
 *   7. Recurring Revenue Mix % Proof: (Consumables/Instruments + Service) ÷ Total Revenue = Recurring Revenue Mix %
 *   8. Gross Profit & Gross Margin % Proof: Total Revenue − Cost of Sales/Products = Gross Profit; Gross Profit ÷ Total Revenue = Gross Margin %
 *   9. R&D Intensity % Proof: R&D Expense ÷ Total Revenue = R&D % of Revenue (FDA PMA / 510(k) / EU MDR clinical R&D)
 *  10. SG&A Intensity % Proof: SG&A Expense ÷ Total Revenue = SG&A % of Revenue (direct clinical salesforce)
 *  11. Operating Income (EBIT) Bridge & Margin %: Gross Profit − R&D − SG&A (− Amortization/Other OpEx) = Operating Income (with sign-flip & negative divestiture gain support)
 *  12. Adjusted EBITDA Bridge & Margin %: EBIT + D&A (+ optional SBC) = Adjusted EBITDA
 *  13. Free Cash Flow Bridge, FCF Margin & FCF Conversion %: OCF − CapEx = FCF; FCF ÷ Revenue; FCF ÷ Adj. EBITDA / Adj. Net Income
 *  14. Field / Consignment Inventory Turnover & DIO Proof: Annualized COGS ÷ Avg (or End) Inventory = Turns; 365 ÷ Turns = DIO
 *  15. Net Debt & Net Leverage Proof: Total Debt − Cash & Cash Equivalents = Net Debt; Net Debt ÷ Annualized Adj. EBITDA = Net Leverage (x)
 *  + 5 Peer-Tiered AMBER Institutional Risk Watches (Recurring Mix < 55%, Gross Margin < 60% [50% Imaging/Diag], R&D < 5% or > 18%, DIO > 180d, Net Leverage > 3.5x)
 */

import type { EngagementMetadata, PdfExtractionResult, XlsxCellModel, XlsxSheetModel, XlsxWorkbookModel } from "./types.ts";

export type MedtechCheckStatus = "PASS" | "WARNING" | "FAIL";
export type MedtechCheckUnit =
  | "CURRENCY"
  | "PERCENT"
  | "SYSTEMS"
  | "PROCEDURES"
  | "PER_UNIT"
  | "DAYS"
  | "TURNS"
  | "MULTIPLE";

export interface MedtechCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface MedtechAuditCheck {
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
  unit: MedtechCheckUnit;
  status: MedtechCheckStatus;
  detail: string;
  refs: MedtechCellRef[];
}

export interface MedtechPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  monthsInPeriod: number;
  moneyTol: number;
  begInstalledBase?: number;
  systemsPlaced?: number;
  systemsRetired?: number;
  endInstalledBase?: number;
  systemAsp?: number;
  systemAspCcy?: string;
  procedures?: number;
  procsPerSystem?: number;
  revPerProcedure?: number;
  revPerProcedureCcy?: string;
  capitalSystemsRev?: number;
  capitalSystemsRevCcy?: string;
  consumablesRev?: number;
  consumablesRevCcy?: string;
  serviceRev?: number;
  serviceRevCcy?: string;
  otherRev?: number;
  otherRevCcy?: string;
  totalRevenue?: number;
  totalRevenueCcy?: string;
  recurringMixPct?: number;
  costOfSales?: number;
  costOfSalesCcy?: string;
  grossProfit?: number;
  grossProfitCcy?: string;
  grossMarginPct?: number;
  rdExpense?: number;
  rdExpenseCcy?: string;
  rdPctRev?: number;
  sgaExpense?: number;
  sgaExpenseCcy?: string;
  sgaPctRev?: number;
  daExpense?: number;
  daExpenseCcy?: string;
  sbcExpense?: number;
  sbcExpenseCcy?: string;
  otherOpex?: number;
  otherOpexCcy?: string;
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
  inventory?: number;
  inventoryCcy?: string;
  inventoryTurns?: number;
  dioDays?: number;
  totalDebt?: number;
  totalDebtCcy?: string;
  cashEquiv?: number;
  cashEquivCcy?: string;
  netDebt?: number;
  netDebtCcy?: string;
  netLeverageX?: number;
}

export interface MedtechAuditMetrics {
  periodCount: number;
  primaryCurrency: string;
  latestEndInstalledBase?: number;
  latestProcedures?: number;
  latestRevPerProcedure?: number;
  latestRevPerProcedureCurrency?: string;
  latestTotalRevenue?: number;
  latestTotalRevenueCurrency?: string;
  latestRecurringMixPct?: number;
  latestGrossMarginPct?: number;
  latestRdPctRev?: number;
  latestEbitMarginPct?: number;
  latestAdjEbitdaMarginPct?: number;
  latestFcf?: number;
  latestFcfCurrency?: string;
  latestFcfConversionPct?: number;
  latestDioDays?: number;
  latestNetDebt?: number;
  latestNetDebtCurrency?: string;
  latestNetLeverageX?: number;
}

export interface MedtechAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  checks: MedtechAuditCheck[];
  schedule: MedtechPeriodSchedule[];
  metrics: MedtechAuditMetrics;
  warnings: string[];
}

export interface MedtechAuditOptions {
  materiality?: number;
  currency?: string;
}

export function formatMedtechMoney(value: number, currency = "USD"): string {
  const symMap: Record<string, string> = {
    USD: "$",
    EUR: "€",
    GBP: "£",
    CHF: "CHF ",
    JPY: "¥",
    CAD: "C$",
    AUD: "A$",
    SEK: "SEK ",
    DKK: "DKK ",
    CNY: "CN¥",
    INR: "₹",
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

export function formatMedtechCount(value: number): string {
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
  if (/\bCAD\b|(?<![A-Za-z])C\$/i.test(t)) return "CAD";
  if (/\bAUD\b|(?<![A-Za-z])A\$/i.test(t)) return "AUD";
  if (/\bJPY\b|¥|\byen\b/i.test(t)) return "JPY";
  if (/\bSEK\b/i.test(t)) return "SEK";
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
    s = s.replace(/\s*(?:days?|systems?|procedures?|units?|\/\s*(?:procedure|system|unit))$/i, "").trim();
    // RT91-10: Strip currency tokens BEFORE mScale so "$1.5M USD" parses cleanly as 1.5e6 USD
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
    // RT91-10: Gate single-dot 3-digit grouping (`1.500`) on isEuLocale so USD "$1.500" stays 1.5!
    if (/^\d{1,3}(?:\.\d{3}){2,}(?:,\d+)?$/.test(s) || /^\d{1,3}\.\d{3},\d+$/.test(s)) {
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
  const bareIso = "USD|EUR|GBP|CHF|JPY|CAD|SEK|DKK|NOK|AUD|HKD|SGD|CNY|RMB|KRW|INR|MXN|BRL";
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)?(?:actuals?|exact|unscaled)\\s*\\)`, "i").test(t)) return 1;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:trillions?|tn|T)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?trillions?\\b|\\(\\s*(?:in\\s+)?(?:trillions?|tn)\\s*\\)|\\b(?:${bareIso})\\s*(?:trillions?|tn|T)\\b`, "i").test(t)) return 1e12;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:billions?|bn|B)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?billions?\\b|\\(\\s*(?:in\\s+)?(?:billions?|bn)\\s*\\)|\\b(?:${bareIso})\\s*(?:billions?|bn|B)\\b`, "i").test(t)) return 1e9;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:millions?|mm|mn|M)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?millions?\\b|\\(\\s*(?:in\\s+)?(?:millions?|mm|mn)\\s*\\)|\\b(?:${bareIso})\\s*(?:millions?|mm|mn|M)\\b`, "i").test(t)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?(?:(?:dollars?|euros?)\\s+in\\s+|${CCY_TOK},?\\s*(?:in\\s+)?)(?:thousands?|'?000s?|K)\\b|\\b(?:amounts?\\s+|dollars?\\s+|euros?\\s+)?in\\s+(?:${CCY_TOK}\\s*)?(?:thousands?|'?000s?)\\b|\\(\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\s*\\)|\\b(?:${bareIso})\\s*(?:thousands?|K|000s?)\\b`, "i").test(t)) return 1e3;
  if (/\(\s*(?:in\s+)?(?:actuals?|exact|unscaled)\s*\)|\bin\s+(?:actuals?|exact|unscaled)\b/i.test(t)) return 1;
  return undefined;
}

function inferCountScaleFromText(label: string): number {
  if (/\(\s*(?:in\s+)?(?:billions?(?:\s+of)?(?:\s*(?:procedures?|tests?|assays?|systems?|units?))?|B(?:\s*(?:procedures?|tests?))?|bn)\s*\)|\bin\s+billions?\b/i.test(label)) return 1e9;
  if (/\(\s*(?:in\s+)?(?:millions?(?:\s+of)?(?:\s*(?:procedures?|tests?|assays?|systems?|units?))?|M(?:\s*(?:procedures?|tests?))?|MM|Mn)\s*\)|\bin\s+millions?\b/i.test(label)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?(?:\s+of)?(?:\s*(?:procedures?|tests?|assays?|systems?|units?))?|K(?:\s*(?:procedures?|tests?))?|'?000s?(?:\s*(?:procedures?|tests?|systems?))?)\s*\)|\bin\s+thousands?\b/i.test(label)) return 1e3;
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

type MedtechKey =
  | "BEG_INSTALLED_BASE"
  | "SYSTEMS_PLACED"
  | "SYSTEMS_RETIRED"
  | "END_INSTALLED_BASE"
  | "SYSTEM_ASP"
  | "PROCEDURES"
  | "PROCS_PER_SYSTEM"
  | "REV_PER_PROCEDURE"
  | "CAPITAL_SYSTEMS_REV"
  | "CONSUMABLES_REV"
  | "SERVICE_REV"
  | "OTHER_REV"
  | "TOTAL_REVENUE"
  | "RECURRING_MIX_PCT"
  | "COST_OF_SALES"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "RD_EXPENSE"
  | "RD_PCT_REV"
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
  | "INVENTORY"
  | "INVENTORY_TURNS"
  | "DIO_DAYS"
  | "TOTAL_DEBT"
  | "CASH_EQUIV"
  | "NET_DEBT"
  | "NET_LEVERAGE_X";

interface ClassifiedMedtechRow {
  key: MedtechKey;
  priority: number;
  additive?: boolean;
}

function classifyMedtechRow(rawLabel: string): ClassifiedMedtechRow | null {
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
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR),?\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|(?:dollars?|euros?)\s+in\s+(?:trillions?|billions?|millions?|thousands?)|in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)(?:\s+of\s+(?:procedures?|systems?|units?|tests?))?|trillions?|billions?|millions?|thousands?|tn|bn|'?000s?|actuals?|exact|unscaled|gaap|non[- ]gaap|%|x|systems?|procedures?|units?|days?|turns?|\$\/procedure|\$\/system|M|MM|Mn|B|T|K)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();
  const isMemoOrSubItem = /\b(?:of\s+which|including|incl\.?|memo)\b/i.test(lClean);
  const isSegmentOrNonOp =
    /\b(?:segment|division|unit|non[- ]operating|other\s+operating\s+income|noncontrolling|minority|attributable\s+to\s+noncontrolling)\b/i.test(lClean) ||
    /^(?:cardiovascular|medsurg|neuroscience|diabetes|orthopaedics|orthopedics|imaging|ultrasound|diagnostics|surgical|vision)\s+(?:segment\s+)?(?:total\s+)?(?:revenues?|sales|operating\s+income|ebit\b|ebitda\b)/i.test(lClean);

  // 1. Ratios, Margins, Utilization, ASP, Rev/Procedure, Turns & DIO
  if (
    !/\bnon[- ]?recurring\b/i.test(lClean) &&
    (
      /(?:^|[\s(])(?:(?:recurring|consumables?\s+(?:and|&)\s+service)\s+(?:revenue\s+)?(?:mix|share|%))(?=$|[\s,;:])/i.test(lClean) ||
      (hasPctMarker && /\b(?:recurring|consumables?\s+(?:and|&)\s+service)\s+revenues?\b/i.test(lClean))
    ) &&
    !hasMoneyScaleMarker &&
    !isGrowthOrChange
  ) {
    return { key: "RECURRING_MIX_PCT", priority: prio };
  }
  if (/\b(?:(?:system|device|robot|analyzer|capital\s+system)\s+(?:average\s+selling\s+price|\basp\b)|average\s+selling\s+price\s+per\s+system|\bsystem\s+asp\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "SYSTEM_ASP", priority: prio };
  }
  if (/\b(?:(?:instruments?\s+(?:and|&)\s+accessories|consumables?|disposables?|recurring)?\s*revenues?\s+per\s+(?:procedure|surgery|case|test)|per[- ]procedure\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !hasLargeMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "REV_PER_PROCEDURE", priority: prio };
  }
  if (/\b(?:(?:annualized\s+|average\s+)?procedures?\s+per\s+(?:system|installed\s+system|robot|analyzer)|system\s+utilization(?:\s+procedures?)?)\b/i.test(lClean) && !hasPctMarker && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "PROCS_PER_SYSTEM", priority: prio };
  }
  if (/\b(?:(?:consolidated\s+|total\s+)?gross\s+(?:profit\s+)?margin)\b/i.test(lClean) && !hasMoneyScaleMarker && !isGrowthOrChange) {
    return { key: "GROSS_MARGIN_PCT", priority: prio };
  }
  if (
    (
      /(?:^|[\s(])(?:(?:r&d|research\s+(?:and|&)\s+development)\s+(?:%\s+of\s+(?:revenues?|sales)|intensity|as\s+a?\s*%\s+of\s+(?:revenues?|sales)|ratio))(?=$|[\s,;:])/i.test(lClean) ||
      (hasPctMarker && /\b(?:r&d|research\s+(?:and|&)\s+development)\b/i.test(lClean))
    ) &&
    !hasMoneyScaleMarker &&
    !isGrowthOrChange
  ) {
    return { key: "RD_PCT_REV", priority: prio };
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
  if (/\b(?:inventory\s+turnover(?:\s+ratio)?|inventory\s+turns?)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "INVENTORY_TURNS", priority: prio };
  }
  if (/\b(?:days?\s+inventory\s+outstanding|\bdio\b|days?\s+in\s+inventory)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "DIO_DAYS", priority: prio };
  }
  if (/\b(?:net\s+(?:debt\s*(?:\/|to)\s*(?:adj\.?\s*)?ebitda|leverage(?:\s+ratio)?))\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    return { key: "NET_LEVERAGE_X", priority: prio };
  }

  // 2. Installed Base Rollforward & Procedure Volume (Counts — NO money scale!)
  const isNotCountMetric = /\b(?:revenues?|sales?|fees?|income|costs?|expenses?|margin|asp\b|per\s+procedure|per\s+system|price)\b/i.test(lClean);
  if (!isNotCountMetric && !hasMoneyScaleMarker && !hasPctMarker && !isGrowthOrChange) {
    if (/\b(?:beginning|opening|beg\.?)\s+(?:installed\s+base|installed\s+systems?|clinical\s+installed\s+base|surgical\s+systems?)\b/i.test(lClean)) {
      return { key: "BEG_INSTALLED_BASE", priority: prio };
    }
    if (/\b(?:(?:new\s+)?(?:systems?|robots?|analyzers?|surgical\s+systems?)\s+(?:placed|shipped|installed|delivered)|system\s+placements?|new\s+system\s+installations?)\b/i.test(lClean)) {
      return { key: "SYSTEMS_PLACED", priority: prio };
    }
    if (/\b(?:(?:systems?|robots?|analyzers?)\s+(?:retired|deinstalled|trade[- ]ins?|removed)|system\s+(?:retirements?|deinstallations?|trade[- ]ins?))\b/i.test(lClean)) {
      return { key: "SYSTEMS_RETIRED", priority: prio };
    }
    if (/\b(?:(?:ending|end\.?|total|period[- ]end)\s+(?:installed\s+base|installed\s+systems?|clinical\s+installed\s+base)|^installed\s+base$)\b/i.test(lClean)) {
      return { key: "END_INSTALLED_BASE", priority: isTotal ? 3 : prio };
    }
    if (/\b(?:(?:total\s+|da\s+vinci\s+|robotic\s+|surgical\s+|clinical\s+)?procedures?(?:\s+(?:performed|volume|count))?|diagnostic\s+(?:tests?|assays?)\s+volume)\b/i.test(lClean)) {
      return { key: "PROCEDURES", priority: prio };
    }
  }

  // 3. Cost of Sales / Products (BEFORE Revenue!) — RT91-04: additive split COGS (ISRG Product + Service, Systems + Instruments & Accessories)
  if (
    !isMemoOrSubItem &&
    /\b(?:cost\s+of\s+(?:sales|products?(?:\s+revenues?)?|goods\s+sold|revenues?|devices?|services?(?:\s+revenues?)?|systems?|equipment|instruments?\s+(?:and|&)\s+accessories|consumables?)|\bcogs\b)\b/i.test(lClean) &&
    !hasPctMarker &&
    !isGrowthOrChange
  ) {
    const isTotalCogs = isTotal || /^(?:cost\s+of\s+(?:sales|revenues?|goods\s+sold)|cogs)$/i.test(lClean);
    return { key: "COST_OF_SALES", priority: isNonGaap ? 1 : isTotalCogs ? 3 : 2, additive: !isTotalCogs };
  }

  // 4. Revenue Mix Streams (Capital Systems, Consumables/Instruments, Service) & Total Revenue
  // RT91-05: Strict non-revenue guard so deferred revenue / warranty reserves / tax credits / backlog / capex never hijack revenue lines
  const isNonRevGuard =
    /\b(?:cost\s+of|profit|margin|operating\s+income|net\s+income|ebit|ebitda|expense|sg&a|r&d|mix|share|per\s+procedure|per\s+system|asp\b|installed\s+base|inventory|dio\b|turns?|deferred|unearned|contract\s+liabilit|warranty|reserve|accrual|tax\s+credit|amortization|depreciation|write[- ]?down|obsolescence|impairment|backlog|prepaid|receivable|payable|capex|additions?\s+to|purchase\s+of|change\s+in|shipments?|units?)\b/i.test(
      lClean,
    );
  if (!isNonRevGuard && !hasPctMarker && !isGrowthOrChange) {
    // RT91-08: Support verbatim MDT "Total revenue, net", ISRG "Total product and service revenues", "Total revenues (incl. service)"
    if (
      !isSegmentOrNonOp &&
      !isMemoOrSubItem &&
      (
        /\b(?:total\s+(?:consolidated\s+)?(?:net\s+|operating\s+|product\s+(?:and|&)\s+service\s+)?(?:revenues?|sales)(?:,\s*net)?|consolidated\s+(?:net\s+|operating\s+)?(?:revenues?|sales)(?:,\s*net)?|^(?:net\s+|operating\s+)?(?:revenues?|sales)(?:,\s*net)?$)\b/i.test(lClean)
      ) &&
      !/\b(?:systems?|capital|consumables?|instruments?|accessories|disposables?|implants?|maintenance|other)\b/i.test(lClean) &&
      (!/\bservice\b/i.test(lClean) || /\bproduct\s+(?:and|&)\s+service\b/i.test(lClean))
    ) {
      return { key: "TOTAL_REVENUE", priority: isNonGaap ? 1 : isConsolidated ? 4 : isTotal ? 3 : prio };
    }
    if (
      !isMemoOrSubItem &&
      (
        /\b(?:(?:capital\s+)?(?:systems?|surgical\s+systems?|equipment|capital\s+equipment|devices?|products?)\s+(?:revenues?|sales))\b/i.test(lClean) ||
        /^(?:systems?|equipment)$/i.test(lClean)
      ) &&
      !/\bproduct\s+(?:and|&)\s+service\b/i.test(lClean)
    ) {
      return { key: "CAPITAL_SYSTEMS_REV", priority: prio, additive: !isTotal };
    }
    if (
      !isMemoOrSubItem &&
      (
        /\b(?:instruments?\s+(?:and|&)\s+accessories|consumables?|disposables?|reagents?|sensors?|implants?|single[- ]use)\s+(?:revenues?|sales)\b/i.test(lClean) ||
        /^(?:instruments?\s+(?:and|&)\s+accessories|consumables?|disposables?)$/i.test(lClean)
      ) &&
      !/\b(?:inventory|cost)\b/i.test(lClean)
    ) {
      return { key: "CONSUMABLES_REV", priority: prio, additive: !isTotal };
    }
    if (
      !isMemoOrSubItem &&
      (
        /\b(?:(?:services?|service\s+(?:and|&)\s+maintenance|maintenance|clinical\s+services?)\s+(?:revenues?|sales))\b/i.test(lClean) ||
        /^services?$/i.test(lClean)
      )
    ) {
      return { key: "SERVICE_REV", priority: prio, additive: !isTotal };
    }
    if (!isMemoOrSubItem && /\b(?:other\s+(?:operating\s+|product\s+|medtech\s+)?(?:revenues?|sales))\b/i.test(lClean)) {
      return { key: "OTHER_REV", priority: prio, additive: !isTotal };
    }
  }

  // 5. Gross Profit, R&D, SG&A, D&A, SBC, Other OpEx, EBIT, Adj. EBITDA, Cash Flow, Inventory & Net Debt
  // RT91-08: Support "Adjusted/Non-GAAP gross profit", "Gross profit (loss)", and "Gross margin ($M)" (with money scale marker)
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
  // RT91-09: Exclude IPR&D, R&D tax credits, capitalized R&D, R&D headcount/engineers/prepaid/accrued/assets
  if (
    !isMemoOrSubItem &&
    /\b(?:(?:research\s+(?:and|&)\s+development|\br&d\b|clinical\s+(?:and|&)\s+regulatory\s+r&d)(?:\s+(?:expenses?|costs?))?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !isGrowthOrChange &&
    !/\b(?:in[- ]process|ipr&d|tax\s+credit|capitalized|headcount|engineers?|centers?|prepaid|accrued|assets?)\b/i.test(l)
  ) {
    return { key: "RD_EXPENSE", priority: prio };
  }
  // RT91-08: Support DXCM split "Selling and marketing" + "General and administrative" (additive at priority 2), superseded by combined SG&A (priority 3, non-additive)
  if (
    !isMemoOrSubItem &&
    /\b(?:(?:adjusted\s+|adj\.?\s+)?(?:sg&a|selling,?\s+general\s+(?:and|&)\s+administrative|selling\s+(?:and|&)\s+(?:administrative|marketing)|sales\s+(?:and|&)\s+marketing|general\s+(?:and|&)\s+administrative)(?:\s+(?:expenses?|costs?))?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !isGrowthOrChange &&
    !/\b(?:ratio|%)\b/i.test(l)
  ) {
    const isAdj = /\b(?:adjusted|adj\.?|non[- ]gaap)\b/i.test(l);
    const isCombinedSga = /\b(?:sg&a|selling,?\s+general\s+(?:and|&)\s+administrative|selling\s+(?:and|&)\s+administrative)\b/i.test(lClean);
    return { key: "SGA_EXPENSE", priority: isNonGaap || isAdj ? 1 : isCombinedSga || isTotal ? 3 : 2, additive: !isCombinedSga && !isTotal };
  }
  // RT91-06: Combined "Depreciation and amortization" / "D&A" at priority 3 non-additive supersedes split Depreciation + Amortization (priority 2 additive)
  if (
    !isMemoOrSubItem &&
    /\b(?:depreciation(?:\s+(?:and|&)\s+amortization)?|\bd&a\b|amortization\s+of\s+(?:acquired\s+)?intangible(?:\s+assets?)?s?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !isGrowthOrChange &&
    !/\b(?:accumulated|ebitda)\b/i.test(l)
  ) {
    const isCombinedDa = /\b(?:depreciation\s+(?:and|&)\s+amortization|\bd&a\b)\b/i.test(lClean);
    return { key: "DA_EXPENSE", priority: isCombinedDa || isTotal ? 3 : 2, additive: !isCombinedDa && !isTotal };
  }
  if (/\b(?:(?:stock|share)[- ]based\s+compensation|\bsbc\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange) {
    return { key: "SBC_EXPENSE", priority: prio };
  }
  // RT91-08 + RT91-09: Add MDT "Acquisition-related items" and reject balance-sheet accruals/reserves/liabilities/payables/cash payments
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
  if (!isMemoOrSubItem && /\b(?:capital\s+(?:expenditures?|spending)|purchases\s+of\s+property,?\s+(?:plant\s+)?and\s+equipment|\bcapex\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:intensity|%)\b/i.test(l)) {
    return { key: "CAPEX", priority: prio, additive: !isTotal };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:margin|conversion|yield)\b/i.test(l)) {
    const isAdjFcf = /\b(?:adjusted|adj\.?|non[- ]gaap)\b/i.test(l);
    return { key: "FCF", priority: isNonGaap || isAdjFcf ? 1 : prio };
  }
  if (/\b(?:(?:total\s+|ending\s+|net\s+)?inventor(?:y|ies)|field\s+inventor(?:y|ies))\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:turnover|turns?|days?|dio|change\s+in|write[- ]down|reserve|ap\s+to)\b/i.test(l)) {
    return { key: "INVENTORY", priority: prio };
  }
  if (/\b(?:net\s+debt)\b/i.test(lClean) && !hasPctMarker && !isGrowthOrChange && !/\b(?:ebitda|leverage|ratio)\b/i.test(l)) {
    return { key: "NET_DEBT", priority: prio };
  }
  // RT91-08: Support split Short-Term / Current Portion of LT Debt + Long-Term Debt (additive at priority 2), superseded by Total/Gross Debt (priority 3 non-additive)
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
    !/\b(?:flow|operating|free|provided|used|paid|restricted|beginning|ending|opening|closing|start\s+of|end\s+of|change\s+in|balance\s+at|taxes?|interest|bonus|dividends?|financing|acquisition|settlement)\b/i.test(l)
  ) {
    return { key: "CASH_EQUIV", priority: prio };
  }

  return null;
}

const PCT_KEYS = new Set<MedtechKey>([
  "RECURRING_MIX_PCT",
  "GROSS_MARGIN_PCT",
  "RD_PCT_REV",
  "SGA_PCT_REV",
  "EBIT_MARGIN_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "FCF_MARGIN_PCT",
  "FCF_CONVERSION_PCT",
]);
const MONEY_KEYS = new Set<MedtechKey>([
  "CAPITAL_SYSTEMS_REV",
  "CONSUMABLES_REV",
  "SERVICE_REV",
  "OTHER_REV",
  "TOTAL_REVENUE",
  "COST_OF_SALES",
  "GROSS_PROFIT",
  "RD_EXPENSE",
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
  "INVENTORY",
  "TOTAL_DEBT",
  "CASH_EQUIV",
  "NET_DEBT",
]);
const UNIT_PRICE_KEYS = new Set<MedtechKey>(["SYSTEM_ASP", "REV_PER_PROCEDURE"]);
const COUNT_KEYS = new Set<MedtechKey>([
  "BEG_INSTALLED_BASE",
  "SYSTEMS_PLACED",
  "SYSTEMS_RETIRED",
  "END_INSTALLED_BASE",
  "PROCEDURES",
]);
const SIGNATURE_MEDTECH_KEYS = new Set<MedtechKey>([
  "BEG_INSTALLED_BASE",
  "SYSTEMS_PLACED",
  "END_INSTALLED_BASE",
  "SYSTEM_ASP",
  "PROCEDURES",
  "PROCS_PER_SYSTEM",
  "REV_PER_PROCEDURE",
  "CAPITAL_SYSTEMS_REV",
  "CONSUMABLES_REV",
]);

interface ExtractedRow {
  row: number;
  label: string;
  classified: ClassifiedMedtechRow;
  sectionMoneyScale: number;
  sectionCcy: string;
}

function getRowString(sheet: XlsxSheetModel, row: number, col: number): string {
  const cell = sheet.cells.get(`${colToLetter(col)}${row}`);
  const v = cellEffectiveValue(cell);
  if (v === undefined || v === null) return "";
  return String(v).trim();
}

function isNonMedtechSheet(sheetName: string, bannerText: string, rows: ExtractedRow[], numericDataLabels = ""): boolean {
  const combined = `${sheetName} ${bannerText}`;
  const allDataText = `${combined} ${numericDataLabels}`;
  // RT91-11: Include Cooper Companies / CooperVision / Beckman Coulter / Cepheid / SHL
  const hasExplicitBanner =
    /\b(?:intuitive\s+surgical|isrg\b|da\s+vinci|stryker|syk\b|medtronic|mdt\b|boston\s+scientific|bsx\b|edwards\s+lifesciences|abbott\s+lab|danaher\s+diag|beckman\s+coulter|cepheid|becton\s+dickinson|bdx\b|zimmer\s+biomet|zbh\b|dexcom|dxcm\b|ge\s+healthcare|gehc\b|siemens\s+healthineers|shl\b|alcon|smith\s+(?:&|and)\s+nephew|resmed|hologic|cooper\s*companies|coopervision|medtech|medical\s+devices?|surgical\s+robotics?|clinical\s+diagnostics?)\b/i.test(
      combined,
    );
  const sigKeys = new Set(rows.map((r) => r.classified.key).filter((k) => SIGNATURE_MEDTECH_KEYS.has(k)));
  // RT91-12: Require >=2 MedTech signature keys OR a strong clinical/installed-base signature when no explicit banner
  const hasStrongSignature =
    sigKeys.size >= 2 ||
    sigKeys.has("BEG_INSTALLED_BASE") ||
    sigKeys.has("END_INSTALLED_BASE") ||
    sigKeys.has("SYSTEMS_PLACED") ||
    sigKeys.has("PROCEDURES") ||
    sigKeys.has("PROCS_PER_SYSTEM") ||
    sigKeys.has("REV_PER_PROCEDURE");
  // RT91-11 + RT91-12: Strictly exclusive non-MedTech sectors vs non-exclusive terms gated on !hasExplicitBanner
  const isStrictOtherSector =
    /\b(?:revpar\b|hotel\s+adr\b|available\s+room|\bffo\b|\baffo\b|same[- ]store\s+noi|homes?\s+delivered|optioned\s+lots?|containerboard|mill\s+operating\s+rate|occ\s+fiber|basic\s+lease\s+rents?|flight\s+equipment|prasm\b|rasm\b|casm\b|carloads?\b|time\s+charter\s+equivalent|\btce\b|cet1\b|basel\s*iii|1940\s+act|pik\s+interest|capacity\s+factor|\bcafd\b|\bbess\b|patent\s+cliff|clinical\s+trial\s+backlog|pue\b|critical\s+it\s+load|crack\s+spread|proved\s+reserves|(?:wireless|mobile|postpaid|prepaid|telecom|broadband)\s+arpu\b|lvmh|herm[eè]s|richemont|kering|lululemon|nike\b|mcdonald'?s|starbucks|chipotle|domino'?s|systemwide\s+sales|average\s+unit\s+volume|\bauv\b|walmart|costco|kroger|cvs\s+health|walgreens|couche[- ]tard|prescriptions?\s+filled|fuel\s+gallons?\s+sold|autonation|lithia|penske|carmax|carvana|autozone|floor\s*plan\s+interest|new\s+vehicle\s+gpu|magic\s+number|cac\s+payback|annual\s+subscription\s+value|\basv\b|rated\s+debt\s+issuance|index[- ]linked\s+etf\s+aum|rate\s+per\s+contract|\brpc\b|clearing\s+(?:and|&)\s+transaction|average\s+daily\s+volume|performance\s+bonds?|guaranty\s+fund|licensed\s+beds|medical\s+loss\s+ratio|\bmlr\b)\b/i.test(
      allDataText,
    );
  const isAdjacentOtherSector =
    !hasExplicitBanner &&
    /\b(?:book[- ]to[- ]bill|bioreactor|gross[- ]to[- ]net|\bgtn\b|rnpv\b|tvpi\b|moic\b|hospital\s+admissions|lithography|semiconductor|wafer\s+fab|wafer|printer|toner|office\s+hardware|outpatient\s+surgery|ambulatory\s+surgery|\basc\b|\barr\b|\bmrr\b|\bnrr\b|\bgrr\b)\b/i.test(
      allDataText,
    );
  if (isStrictOtherSector || isAdjacentOtherSector) return true;
  if (!hasExplicitBanner && !hasStrongSignature) return true;
  return false;
}

export function runMedtechDevicesAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: MedtechAuditOptions,
): MedtechAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: MedtechAuditCheck[] = [];
  const schedule: MedtechPeriodSchedule[] = [];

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
      warnings: ["No Excel workbook provided for MedTech & Medical Devices audit."],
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
      const classified = classifyMedtechRow(label);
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
    if (isNonMedtechSheet(sheet.name, bannerText, extractedRows, numericLabels.join(" "))) continue;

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
    // RT91-15: Cover full Diagnostics/Imaging/Vision peer tier (ABT, DHR, SHL, ALC, HOLX)
    const isImagingDiagPeer = /\b(?:ge\s+healthcare|gehc\b|siemens\s+healthineers|shl\b|philips|becton\s+dickinson|bdx\b|abbott|abt\b|danaher|dhr\b|alcon|alc\b|hologic|holx\b|imaging|diagnostics?)\b/i.test(sheetHeaderText);

    const keyUsesWholePct = new Map<MedtechKey, boolean>();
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
    const prevSeriesEndIb = new Map<string, { value: number; period: string; pInfo: PeriodKindInfo; ref: MedtechCellRef }>();
    const prevSeriesInv = new Map<string, { value: number; ccy: string; pInfo: PeriodKindInfo; ref: MedtechCellRef }>();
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
        ref: MedtechCellRef;
        extraRefs?: MedtechCellRef[];
        priority: number;
        scale: number;
        ccy: string;
        additive?: boolean;
      }

      const vals = new Map<MedtechKey, ValEntry>();
      const errKeys = new Map<MedtechKey, { code: string; ref: MedtechCellRef; priority: number }>();
      const additiveCcyMismatches: Array<{ key: MedtechKey; refs: MedtechCellRef[]; ccys: Set<string> }> = [];
      const additiveSignConflicts = new Map<MedtechKey, MedtechCellRef[]>();

      for (const er of extractedRows) {
        const addr = `${colToLetter(pc.col)}${er.row}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const ref: MedtechCellRef = { sheet: sheet.name, address: addr, label: er.label };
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
          !UNIT_PRICE_KEYS.has(key) &&
          key !== "PROCS_PER_SYSTEM" &&
          key !== "INVENTORY_TURNS" &&
          key !== "DIO_DAYS" &&
          key !== "NET_LEVERAGE_X";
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
        unit: MedtechCheckUnit,
        status: MedtechCheckStatus,
        detail: string,
        refs: MedtechCellRef[],
        variance?: number,
        overrideCcy?: string,
      ) => {
        if (status === "FAIL") periodFailedKeys.add(accountKey);
        checkCounter++;
        checks.push({
          id: `MEDT-${checkCounter}`,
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

      const hasCurrencyMismatch = (contextLabel: string, unit: MedtechCheckUnit, entries: ValEntry[]): boolean => {
        const distinct = new Set(entries.map((e) => e.ccy));
        if (distinct.size <= 1) return false;
        const ccyList = [...distinct].join(" vs ");
        pushCheck(
          "MEDT_CURRENCY_MISMATCH",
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
          `MEDT_ERR_${k}`,
          `Formula Error in ${info.ref.label ?? k} (${pc.label})`,
          "Valid numeric value",
          info.code,
          "CURRENCY",
          "FAIL",
          `Cell ${info.ref.sheet}!${info.ref.address} evaluated to ${info.code}.`,
          [info.ref],
        );
      }

      const entryRefs = (e: ValEntry): MedtechCellRef[] => [e.ref, ...(e.extraRefs ?? [])];
      const additiveMismatchKeys = new Set<MedtechKey>();
      for (const mm of additiveCcyMismatches) {
        additiveMismatchKeys.add(mm.key);
        const ccyList = [...mm.ccys].join(" vs ");
        pushCheck(
          "MEDT_CURRENCY_MISMATCH",
          `Currency Mismatch in ${mm.key.replace(/_/g, " ")} (${pc.label})`,
          "Single currency",
          ccyList,
          "CURRENCY",
          "FAIL",
          `Cannot sum additive ${mm.key.replace(/_/g, " ")} rows across mismatched currencies (${ccyList}) without explicit FX conversion.`,
          mm.refs,
        );
      }

      const begIbE = vals.get("BEG_INSTALLED_BASE");
      const placedE = vals.get("SYSTEMS_PLACED");
      const retiredE = vals.get("SYSTEMS_RETIRED");
      const endIbE = vals.get("END_INSTALLED_BASE");
      const aspE = vals.get("SYSTEM_ASP");
      const procsE = vals.get("PROCEDURES");
      const procsPerSysE = vals.get("PROCS_PER_SYSTEM");
      const revPerProcE = vals.get("REV_PER_PROCEDURE");
      const capRevE = vals.get("CAPITAL_SYSTEMS_REV");
      const consRevE = vals.get("CONSUMABLES_REV");
      const svcRevE = vals.get("SERVICE_REV");
      const othRevE = vals.get("OTHER_REV");
      const totRevE = vals.get("TOTAL_REVENUE");
      const recMixE = vals.get("RECURRING_MIX_PCT");
      const cosE = vals.get("COST_OF_SALES");
      const gpE = vals.get("GROSS_PROFIT");
      const gmE = vals.get("GROSS_MARGIN_PCT");
      const rdE = vals.get("RD_EXPENSE");
      const rdPctE = vals.get("RD_PCT_REV");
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
      const invE = vals.get("INVENTORY");
      const turnsE = vals.get("INVENTORY_TURNS");
      const dioE = vals.get("DIO_DAYS");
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
      let begIbInv = false;
      let endIbInv = false;
      let totRevInv = false;
      let gmInv = false;
      let debtInv = false;
      let cashInv = false;

      if (begIbE && begIbE.value < 0) {
        begIbInv = true;
        pushCheck("MEDT_BEG_IB_DOMAIN_ERR", `Negative Beginning Installed Base (${pc.label})`, ">= 0 systems", begIbE.value, "SYSTEMS", "FAIL", `Beginning installed base cannot be negative.`, [begIbE.ref]);
      }
      if (endIbE && endIbE.value < 0) {
        endIbInv = true;
        pushCheck("MEDT_END_IB_DOMAIN_ERR", `Negative Ending Installed Base (${pc.label})`, ">= 0 systems", endIbE.value, "SYSTEMS", "FAIL", `Ending installed base cannot be negative.`, [endIbE.ref]);
      }
      if (totRevE && totRevE.value <= 0) {
        totRevInv = true;
        pushCheck("MEDT_REV_DOMAIN_ERR", `Non-Positive Total MedTech Revenue (${pc.label})`, "> 0", totRevE.value, "CURRENCY", "FAIL", `Total revenue must be positive.`, [totRevE.ref], undefined, totRevE.ccy);
      }
      if (gmE && gmE.value > 1.0) {
        gmInv = true;
        pushCheck("MEDT_GM_DOMAIN_ERR", `Gross Margin Exceeds 100% (${pc.label})`, "<= 100.00%", gmE.value, "PERCENT", "FAIL", `Gross Margin (${(gmE.value * 100).toFixed(1)}%) cannot exceed 100.0%.`, [gmE.ref]);
      }
      if (debtE && debtE.value < 0) {
        debtInv = true;
        pushCheck("MEDT_DEBT_DOMAIN_ERR", `Negative Total Debt (${pc.label})`, ">= 0", debtE.value, "CURRENCY", "FAIL", `Total Debt cannot be negative.`, [debtE.ref], undefined, debtE.ccy);
      }
      if (cashE && cashE.value < 0) {
        cashInv = true;
        pushCheck("MEDT_CASH_DOMAIN_ERR", `Negative Cash (${pc.label})`, ">= 0", cashE.value, "CURRENCY", "FAIL", `Cash cannot be negative.`, [cashE.ref], undefined, cashE.ccy);
      }
      if (ebitdaE && ebitdaE.value <= 0 && netLevE && netLevE.value !== 0) {
        pushCheck("MEDT_NET_LEVERAGE_DOMAIN_ERR", `Net Leverage Reported on Non-Positive EBITDA (${pc.label})`, "N/M (EBITDA <= 0)", netLevE.value, "MULTIPLE", "FAIL", `Reported Net Leverage (${netLevE.value.toFixed(2)}x) is N/M when Adjusted EBITDA is non-positive.`, [ebitdaE.ref, netLevE.ref]);
      }

      const seriesKey = pInfo.kind === "FY" || pInfo.kind === "Q" || pInfo.kind === "H" ? pInfo.kind : undefined;

      // 1. Installed Base Rollforward & Carryforward
      if (begIbE && !begIbInv && placedE && endIbE && !endIbInv) {
        const retVal = retiredE ? Math.abs(retiredE.value) : 0;
        const expEndIb = begIbE.value + placedE.value - retVal;
        const diff = endIbE.value - expEndIb;
        pushCheck(
          "MEDT_INSTALLED_BASE_ROLLFORWARD",
          `Installed Base Rollforward (Beg + Placed${retiredE ? " − Retired" : ""}) (${pc.label})`,
          expEndIb,
          endIbE.value,
          "SYSTEMS",
          Math.abs(diff) <= 0.01 ? "PASS" : "FAIL",
          `Beg Installed Base (${begIbE.value.toLocaleString("en-US")}) + Placed (${placedE.value.toLocaleString("en-US")})${retiredE ? ` − Retired (${retVal.toLocaleString("en-US")})` : ""} = ${expEndIb.toLocaleString("en-US")} vs Ending ${endIbE.value.toLocaleString("en-US")}.`,
          [begIbE.ref, placedE.ref, ...(retiredE ? [retiredE.ref] : []), endIbE.ref],
          diff,
        );
      }
      const prevIb = seriesKey ? prevSeriesEndIb.get(seriesKey) : undefined;
      if (prevIb && begIbE && !begIbInv && isConsecutivePeriod(prevIb.pInfo, pInfo)) {
        const diff = begIbE.value - prevIb.value;
        pushCheck(
          "MEDT_INSTALLED_BASE_CARRYFORWARD",
          `Installed Base Carryforward (${prevIb.period} End → ${pc.label} Beg)`,
          prevIb.value,
          begIbE.value,
          "SYSTEMS",
          Math.abs(diff) <= 0.01 ? "PASS" : "FAIL",
          `${prevIb.period} Ending Installed Base (${prevIb.value.toLocaleString("en-US")}) vs ${pc.label} Beginning (${begIbE.value.toLocaleString("en-US")}).`,
          [prevIb.ref, begIbE.ref],
          diff,
        );
      }
      if (seriesKey && endIbE && !endIbInv) {
        prevSeriesEndIb.set(seriesKey, { value: endIbE.value, period: pc.label, pInfo, ref: endIbE.ref });
      }

      // 2. Capital Systems Revenue Proof: Systems Placed × System ASP = Capital Systems Revenue
      if (placedE && placedE.value > 0 && aspE && capRevE && !additiveMismatchKeys.has("CAPITAL_SYSTEMS_REV")) {
        if (!hasCurrencyMismatch("Capital Systems Revenue", "CURRENCY", [aspE, capRevE])) {
          const expCapRev = placedE.value * aspE.value;
          const diff = capRevE.value - expCapRev;
          const tol = Math.max(localMoneyTol(capRevE), 0.015 * Math.abs(expCapRev));
          pushCheck(
            "MEDT_CAPITAL_REV_PROOF",
            `Capital Systems Revenue Proof (Systems Placed × System ASP) (${pc.label})`,
            expCapRev,
            capRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Systems Placed (${placedE.value.toLocaleString("en-US")}) × ASP (${formatMedtechMoney(aspE.value, capRevE.ccy)}) = ${formatMedtechMoney(expCapRev, capRevE.ccy)} vs Systems Revenue ${formatMedtechMoney(capRevE.value, capRevE.ccy)}.`,
            [placedE.ref, aspE.ref, ...entryRefs(capRevE)],
            diff,
            capRevE.ccy,
          );
        }
      }

      // 3. System Utilization Proof: Avg (or End) Installed Base × Procedures per System = Total Procedures
      if (!isAmbiguousYtd && endIbE && !endIbInv && endIbE.value > 0 && procsPerSysE && procsE) {
        const avgIb = begIbE && !begIbInv && begIbE.value > 0 ? (begIbE.value + endIbE.value) / 2 : undefined;
        const cands: Array<{ exp: number; desc: string; refs: MedtechCellRef[] }> = [];
        for (const af of annFactors) {
          cands.push({ exp: (endIbE.value * procsPerSysE.value) / af, desc: "Ending IB", refs: [endIbE.ref, procsPerSysE.ref] });
          if (avgIb) cands.push({ exp: (avgIb * procsPerSysE.value) / af, desc: "Avg IB", refs: [begIbE!.ref, endIbE.ref, procsPerSysE.ref] });
        }
        let best = cands[0]!;
        for (const c of cands) if (Math.abs(procsE.value - c.exp) < Math.abs(procsE.value - best.exp)) best = c;
        const diff = procsE.value - best.exp;
        const tol = Math.max(50, 0.015 * Math.abs(best.exp));
        pushCheck(
          "MEDT_UTILIZATION_PROOF",
          `System Utilization Proof (${best.desc} × Procedures/System) (${pc.label})`,
          best.exp,
          procsE.value,
          "PROCEDURES",
          Math.abs(diff) <= tol ? "PASS" : "FAIL",
          `${best.desc} × Procedures/System (${procsPerSysE.value.toFixed(1)}) = ${formatMedtechCount(best.exp)} vs Total Procedures ${formatMedtechCount(procsE.value)}.`,
          [...best.refs, procsE.ref],
          diff,
        );
      }

      // 4. Consumables / Instruments Revenue Proof: Total Procedures × Rev per Procedure = Consumables Revenue
      if (procsE && procsE.value > 0 && revPerProcE && consRevE && !additiveMismatchKeys.has("CONSUMABLES_REV")) {
        if (!hasCurrencyMismatch("Consumables / Instruments Revenue", "CURRENCY", [revPerProcE, consRevE])) {
          const expConsRev = procsE.value * revPerProcE.value;
          const diff = consRevE.value - expConsRev;
          const tol = Math.max(localMoneyTol(consRevE), 0.015 * Math.abs(expConsRev));
          pushCheck(
            "MEDT_CONSUMABLES_REV_PROOF",
            `Instruments & Consumables Revenue Proof (Procedures × Rev/Procedure) (${pc.label})`,
            expConsRev,
            consRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Procedures (${formatMedtechCount(procsE.value)}) × Rev/Procedure (${formatMedtechMoney(revPerProcE.value, consRevE.ccy)}) = ${formatMedtechMoney(expConsRev, consRevE.ccy)} vs Consumables Revenue ${formatMedtechMoney(consRevE.value, consRevE.ccy)}.`,
            [procsE.ref, revPerProcE.ref, ...entryRefs(consRevE)],
            diff,
            consRevE.ccy,
          );
        }
      }

      // 5. Revenue Mix Bridge & Recurring Revenue Mix % Proof
      const hasAdditiveRevMismatch =
        additiveMismatchKeys.has("CAPITAL_SYSTEMS_REV") ||
        additiveMismatchKeys.has("CONSUMABLES_REV") ||
        additiveMismatchKeys.has("SERVICE_REV") ||
        additiveMismatchKeys.has("OTHER_REV");
      const revParts = [capRevE, consRevE, svcRevE, othRevE].filter((x): x is ValEntry => Boolean(x));
      if (totRevE && !totRevInv && revParts.length >= 2 && !hasAdditiveRevMismatch) {
        if (!hasCurrencyMismatch("MedTech Revenue Mix", "CURRENCY", [...revParts, totRevE])) {
          const expRev = revParts.reduce((s, e) => s + e.value, 0);
          const diff = totRevE.value - expRev;
          const tol = localMoneyTol(...revParts, totRevE);
          pushCheck(
            "MEDT_REV_MIX_PROOF",
            `MedTech Revenue Mix Bridge (Systems + Consumables${svcRevE ? " + Service" : ""}${othRevE ? " + Other" : ""}) (${pc.label})`,
            expRev,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of revenue streams = ${formatMedtechMoney(expRev, totRevE.ccy)} vs Total Revenue ${formatMedtechMoney(totRevE.value, totRevE.ccy)}.`,
            [...revParts.flatMap((e) => entryRefs(e)), totRevE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      const recParts = [consRevE, svcRevE].filter((x): x is ValEntry => Boolean(x));
      const hasAdditiveRecMismatch = additiveMismatchKeys.has("CONSUMABLES_REV") || additiveMismatchKeys.has("SERVICE_REV");
      if (recParts.length >= 1 && totRevE && !totRevInv && recMixE && !hasAdditiveRecMismatch) {
        if (!hasCurrencyMismatch("Recurring Revenue Mix %", "PERCENT", [...recParts, totRevE])) {
          const expRecMix = recParts.reduce((s, e) => s + e.value, 0) / totRevE.value;
          const diff = recMixE.value - expRecMix;
          pushCheck(
            "MEDT_RECURRING_MIX_PROOF",
            `Recurring Revenue Mix Proof ((Consumables + Service) ÷ Total Revenue) (${pc.label})`,
            expRecMix,
            recMixE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Recurring Revenue (${formatMedtechMoney(recParts.reduce((s, e) => s + e.value, 0), totRevE.ccy)}) / Total Revenue = ${(expRecMix * 100).toFixed(2)}% vs reported ${(recMixE.value * 100).toFixed(2)}%.`,
            [...recParts.flatMap((e) => entryRefs(e)), totRevE.ref, recMixE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 6. Gross Profit, Gross Margin, R&D %, SG&A %, EBIT Bridge & Margin, Adj. EBITDA Bridge & Margin
      const hasCosMismatch = additiveMismatchKeys.has("COST_OF_SALES");
      const hasSgaMismatch = additiveMismatchKeys.has("SGA_EXPENSE");
      if (totRevE && !totRevInv && cosE && gpE && !hasCosMismatch) {
        if (!hasCurrencyMismatch("Gross Profit Bridge", "CURRENCY", [totRevE, cosE, gpE])) {
          const effCos = expenseOutflow(cosE);
          const expGp = totRevE.value - effCos;
          const diff = gpE.value - expGp;
          const tol = localMoneyTol(totRevE, cosE, gpE);
          pushCheck(
            "MEDT_GROSS_PROFIT_PROOF",
            `Gross Profit Bridge Proof (Total Revenue − Cost of Sales) (${pc.label})`,
            expGp,
            gpE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Revenue (${formatMedtechMoney(totRevE.value, gpE.ccy)}) − Cost of Sales (${formatMedtechMoney(effCos, gpE.ccy)}) = ${formatMedtechMoney(expGp, gpE.ccy)} vs Gross Profit ${formatMedtechMoney(gpE.value, gpE.ccy)}.`,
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
            "MEDT_GROSS_MARGIN_PROOF",
            `Gross Margin Proof (Gross Profit ÷ Total Revenue) (${pc.label})`,
            expGm,
            gmE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Gross Profit (${formatMedtechMoney(effGpVal!, totRevE.ccy)}) / Total Revenue = ${(expGm * 100).toFixed(2)}% vs reported ${(gmE.value * 100).toFixed(2)}%.`,
            [...gmEntries.flatMap((e) => entryRefs(e)), gmE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      if (rdE && totRevE && !totRevInv && rdPctE) {
        if (!hasCurrencyMismatch("R&D Intensity %", "PERCENT", [rdE, totRevE])) {
          const expRdPct = expenseOutflow(rdE) / totRevE.value;
          const diff = rdPctE.value - expRdPct;
          pushCheck(
            "MEDT_RD_INTENSITY_PROOF",
            `R&D Intensity Proof (R&D Expense ÷ Total Revenue) (${pc.label})`,
            expRdPct,
            rdPctE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `R&D (${formatMedtechMoney(expenseOutflow(rdE), totRevE.ccy)}) / Total Revenue = ${(expRdPct * 100).toFixed(2)}% vs reported ${(rdPctE.value * 100).toFixed(2)}%.`,
            [rdE.ref, totRevE.ref, rdPctE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      if (sgaE && totRevE && !totRevInv && sgaPctE && !hasSgaMismatch) {
        if (!hasCurrencyMismatch("SG&A Intensity %", "PERCENT", [sgaE, totRevE])) {
          const expSgaPct = expenseOutflow(sgaE) / totRevE.value;
          const diff = sgaPctE.value - expSgaPct;
          pushCheck(
            "MEDT_SGA_INTENSITY_PROOF",
            `SG&A Intensity Proof (SG&A Expense ÷ Total Revenue) (${pc.label})`,
            expSgaPct,
            sgaPctE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `SG&A (${formatMedtechMoney(expenseOutflow(sgaE), totRevE.ccy)}) / Total Revenue = ${(expSgaPct * 100).toFixed(2)}% vs reported ${(sgaPctE.value * 100).toFixed(2)}%.`,
            [...entryRefs(sgaE), totRevE.ref, sgaPctE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      const hasOpexSignConflict = Boolean(rdE && sgaE && ((rdE.value > 0 && sgaE.value < 0) || (rdE.value < 0 && sgaE.value > 0)));
      if (hasOpexSignConflict) {
        pushCheck(
          "MEDT_OPEX_SIGN_ERR",
          `Expense Sign-Convention Conflict between R&D and SG&A (${pc.label})`,
          "Consistent expense signs",
          sgaE!.value,
          "CURRENCY",
          "FAIL",
          `R&D (${formatMedtechMoney(rdE!.value, rdE!.ccy)}) and SG&A (${formatMedtechMoney(sgaE!.value, sgaE!.ccy)}) have opposite signs.`,
          [rdE!.ref, sgaE!.ref],
          undefined,
          sgaE!.ccy,
        );
      }
      const isNegOpexConv = Boolean((sgaE && sgaE.value < 0) || (!sgaE && rdE && rdE.value < 0));
      const otherOpexSignedOut = otherOpexE ? (isNegOpexConv ? -otherOpexE.value : otherOpexE.value) : undefined;
      const daOutVal = daE ? expenseOutflow(daE) : undefined;
      const sbcOutVal = sbcE ? expenseOutflow(sbcE) : undefined;

      if ((gpE || (totRevE && cosE && !hasCosMismatch)) && (sgaE || rdE) && ebitE && !hasOpexSignConflict && !hasSgaMismatch) {
        const ebEntries = [
          ...(gpE ? [gpE] : [totRevE!, cosE!]),
          ...(rdE ? [rdE] : []),
          ...(sgaE ? [sgaE] : []),
          ...(daE ? [daE] : []),
          ...(otherOpexE ? [otherOpexE] : []),
          ebitE,
        ];
        if (!hasCurrencyMismatch("Operating Income Bridge", "CURRENCY", ebEntries)) {
          const gpBase = gpE ? gpE.value : totRevE!.value - expenseOutflow(cosE!);
          const rdDed = rdE ? expenseOutflow(rdE) : 0;
          const sgaDed = sgaE ? expenseOutflow(sgaE) : 0;
          const othDed = otherOpexSignedOut ?? 0;
          const cands: Array<{ exp: number; suffix: string }> = [
            { exp: gpBase - rdDed - sgaDed - othDed, suffix: "" },
          ];
          if (daOutVal !== undefined) {
            cands.push({ exp: gpBase - rdDed - sgaDed - othDed - daOutVal, suffix: " − D&A" });
          }
          let best = cands[0]!;
          for (const c of cands) if (Math.abs(ebitE.value - c.exp) < Math.abs(ebitE.value - best.exp)) best = c;
          const diff = ebitE.value - best.exp;
          const tol = localMoneyTol(...ebEntries);
          pushCheck(
            "MEDT_EBIT_BRIDGE_PROOF",
            `Operating Income (EBIT) Bridge Proof (GP − R&D − SG&A${otherOpexE ? " − Other OpEx" : ""}${best.suffix}) (${pc.label})`,
            best.exp,
            ebitE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Expected EBIT (${formatMedtechMoney(best.exp, ebitE.ccy)}) vs reported EBIT ${formatMedtechMoney(ebitE.value, ebitE.ccy)}.`,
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
            "MEDT_EBIT_MARGIN_PROOF",
            `Operating (EBIT) Margin Proof (${pc.label})`,
            expEbitMgn,
            ebitMgnE.value,
            "PERCENT",
            Math.abs(diff) <= tightMarginPctTol ? "PASS" : "FAIL",
            `EBIT (${formatMedtechMoney(ebitE.value, totRevE.ccy)}) / Total Revenue = ${(expEbitMgn * 100).toFixed(2)}% vs reported ${(ebitMgnE.value * 100).toFixed(2)}%.`,
            [ebitE.ref, totRevE.ref, ebitMgnE.ref],
            diff,
            totRevE.ccy,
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
            "MEDT_EBITDA_BRIDGE_PROOF",
            `Adjusted EBITDA Bridge Proof (EBIT + D&A${useSbc ? " + SBC" : ""}) (${pc.label})`,
            expEbda,
            ebitdaE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `EBIT + D&A${useSbc ? " + SBC" : ""} = ${formatMedtechMoney(expEbda, ebitdaE.ccy)} vs Adj. EBITDA ${formatMedtechMoney(ebitdaE.value, ebitdaE.ccy)}.`,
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
            "MEDT_EBITDA_MARGIN_PROOF",
            `Adjusted EBITDA Margin Proof (${pc.label})`,
            expEm,
            ebitdaMgnE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Adj. EBITDA (${formatMedtechMoney(ebitdaE.value, totRevE.ccy)}) / Total Revenue = ${(expEm * 100).toFixed(2)}% vs reported ${(ebitdaMgnE.value * 100).toFixed(2)}%.`,
            [ebitdaE.ref, totRevE.ref, ebitdaMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // 7. FCF Bridge, FCF Margin, FCF Conversion, Consignment/Field Inventory Turns & DIO, Net Debt & Net Leverage
      const capexSignConflictRefs = additiveSignConflicts.get("CAPEX");
      if (capexSignConflictRefs) {
        pushCheck(
          "MEDT_CAPEX_SIGN_ERR",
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
            "MEDT_FCF_BRIDGE_PROOF",
            `Free Cash Flow Bridge Proof (OCF − CapEx) (${pc.label})`,
            expFcf,
            fcfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `OCF (${formatMedtechMoney(ocfE.value, fcfE.ccy)}) − CapEx (${formatMedtechMoney(Math.abs(capexE.value), fcfE.ccy)}) = ${formatMedtechMoney(expFcf, fcfE.ccy)} vs FCF ${formatMedtechMoney(fcfE.value, fcfE.ccy)}.`,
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
            "MEDT_FCF_MARGIN_PROOF",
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
        const convCands: Array<{ exp: number; lbl: string; ref: MedtechCellRef }> = [];
        if (ebitdaE && ebitdaE.value > 0 && ebitdaE.ccy === effFcfE.ccy) convCands.push({ exp: effFcfE.value / ebitdaE.value, lbl: "Adj. EBITDA", ref: ebitdaE.ref });
        if (adjNiE && adjNiE.value > 0 && adjNiE.ccy === effFcfE.ccy) convCands.push({ exp: effFcfE.value / adjNiE.value, lbl: "Adj. Net Income", ref: adjNiE.ref });
        if (convCands.length > 0) {
          let best = convCands[0]!;
          for (const c of convCands) if (Math.abs(fcfConvE.value - c.exp) < Math.abs(fcfConvE.value - best.exp)) best = c;
          const diff = fcfConvE.value - best.exp;
          pushCheck(
            "MEDT_FCF_CONVERSION_PROOF",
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

      const prevInv = seriesKey ? prevSeriesInv.get(seriesKey) : undefined;
      const avgInvVal =
        invE && invE.value > 0 && prevInv && prevInv.ccy === invE.ccy && isConsecutivePeriod(prevInv.pInfo, pInfo)
          ? (prevInv.value + invE.value) / 2
          : undefined;
      if (!isAmbiguousYtd && cosE && !hasCosMismatch && invE && invE.value > 0 && turnsE) {
        if (!hasCurrencyMismatch("Inventory Turnover", "TURNS", [cosE, invE])) {
          const effCos = expenseOutflow(cosE);
          const cands: Array<{ exp: number; refs: MedtechCellRef[] }> = [];
          for (const af of annFactors) {
            cands.push({ exp: (effCos * af) / invE.value, refs: [...entryRefs(cosE), invE.ref] });
            if (avgInvVal && avgInvVal > 0) cands.push({ exp: (effCos * af) / avgInvVal, refs: [...entryRefs(cosE), prevInv!.ref, invE.ref] });
          }
          let best = cands[0]!;
          for (const c of cands) if (Math.abs(turnsE.value - c.exp) < Math.abs(turnsE.value - best.exp)) best = c;
          const diff = turnsE.value - best.exp;
          pushCheck(
            "MEDT_INV_TURNS_PROOF",
            `Inventory Turnover Proof (Annualized COGS ÷ Inventory) (${pc.label})`,
            best.exp,
            turnsE.value,
            "TURNS",
            Math.abs(diff) <= Math.max(0.05, 0.015 * Math.abs(best.exp)) ? "PASS" : "FAIL",
            `Annualized COGS / Inventory = ${best.exp.toFixed(2)}x vs reported ${turnsE.value.toFixed(2)}x.`,
            [...best.refs, turnsE.ref],
            diff,
          );
        }
      }
      // RT91-18: Emit currency mismatch if DIO relies on COGS/Inventory (turnsE absent) and cosE.ccy !== invE.ccy
      if (!isAmbiguousYtd && dioE && !turnsE && cosE && !hasCosMismatch && invE && invE.value > 0 && cosE.ccy !== invE.ccy) {
        hasCurrencyMismatch("Days Inventory Outstanding", "DAYS", [cosE, invE]);
      }
      if (!isAmbiguousYtd && dioE && ((turnsE && turnsE.value > 0) || (cosE && !hasCosMismatch && invE && invE.value > 0 && cosE.ccy === invE.ccy))) {
        const dioCands: Array<{ exp: number; refs: MedtechCellRef[] }> = [];
        if (turnsE && turnsE.value > 0) {
          dioCands.push({ exp: 365 / turnsE.value, refs: [turnsE.ref] });
          dioCands.push({ exp: 360 / turnsE.value, refs: [turnsE.ref] });
        }
        if (cosE && !hasCosMismatch && invE && invE.value > 0 && cosE.ccy === invE.ccy) {
          const effCos = expenseOutflow(cosE);
          if (effCos > 0) {
            for (const af of annFactors) {
              dioCands.push({ exp: (invE.value / (effCos * af)) * 365, refs: [invE.ref, ...entryRefs(cosE)] });
              if (avgInvVal && avgInvVal > 0) dioCands.push({ exp: (avgInvVal / (effCos * af)) * 365, refs: [prevInv!.ref, invE.ref, ...entryRefs(cosE)] });
            }
          }
        }
        if (dioCands.length > 0) {
          let best = dioCands[0]!;
          for (const c of dioCands) if (Math.abs(dioE.value - c.exp) < Math.abs(dioE.value - best.exp)) best = c;
          const diff = dioE.value - best.exp;
          pushCheck(
            "MEDT_DIO_PROOF",
            `Days Inventory Outstanding (DIO) Proof (${pc.label})`,
            best.exp,
            dioE.value,
            "DAYS",
            Math.abs(diff) <= Math.max(1.5, 0.015 * Math.abs(best.exp)) ? "PASS" : "FAIL",
            `Implied DIO = ${best.exp.toFixed(1)} days vs reported ${dioE.value.toFixed(1)} days.`,
            [...best.refs, dioE.ref],
            diff,
          );
        }
      }
      if (seriesKey && invE && invE.value > 0) {
        prevSeriesInv.set(seriesKey, { value: invE.value, ccy: invE.ccy, pInfo, ref: invE.ref });
      }

      if (debtE && !debtInv && !additiveMismatchKeys.has("TOTAL_DEBT") && cashE && !cashInv && netDebtE) {
        if (!hasCurrencyMismatch("Net Debt Bridge", "CURRENCY", [debtE, cashE, netDebtE])) {
          const expNd = debtE.value - cashE.value;
          const diff = netDebtE.value - expNd;
          const tol = localMoneyTol(debtE, cashE, netDebtE);
          pushCheck(
            "MEDT_NET_DEBT_PROOF",
            `Net Debt Bridge Proof (Total Debt − Cash) (${pc.label})`,
            expNd,
            netDebtE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Debt (${formatMedtechMoney(debtE.value, netDebtE.ccy)}) − Cash (${formatMedtechMoney(cashE.value, netDebtE.ccy)}) = ${formatMedtechMoney(expNd, netDebtE.ccy)} vs Net Debt ${formatMedtechMoney(netDebtE.value, netDebtE.ccy)}.`,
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
          pushCheck(
            "MEDT_NET_LEVERAGE_PROOF",
            `Net Leverage Proof (Net Debt ÷ Annualized Adj. EBITDA) (${pc.label})`,
            bestNl.exp,
            netLevE.value,
            "MULTIPLE",
            Math.abs(diff) <= Math.max(0.05, 0.015 * Math.abs(bestNl.exp)) ? "PASS" : "FAIL",
            `Net Debt / Annualized Adj. EBITDA = ${bestNl.exp.toFixed(2)}x vs reported ${netLevE.value.toFixed(2)}x.`,
            [...nlEntries.map((e) => e.ref), netLevE.ref],
            diff,
          );
        }
      }

      // ── 5 Peer-Tiered AMBER Institutional Risk Watches (with cascading AMBER suppression) ──
      const repRecMix = recMixE?.value;
      const compRecMix = recParts.length >= 1 && totRevE && !totRevInv && !hasAdditiveRecMismatch && recParts.every((e) => e.ccy === totRevE.ccy)
        ? recParts.reduce((s, e) => s + e.value, 0) / totRevE.value
        : undefined;
      const watchRecMix =
        repRecMix !== undefined && compRecMix !== undefined
          ? periodFailedKeys.has("MEDT_RECURRING_MIX_PROOF") || periodFailedKeys.has("MEDT_REV_MIX_PROOF")
            ? Math.max(repRecMix, compRecMix)
            : Math.min(repRecMix, compRecMix)
          : repRecMix ?? compRecMix;
      if (watchRecMix !== undefined && watchRecMix < 0.55) {
        const refs = compRecMix !== undefined && (repRecMix === undefined || compRecMix < repRecMix)
          ? [...(recMixE ? [recMixE.ref] : []), ...recParts.flatMap((e) => entryRefs(e)), totRevE!.ref]
          : [recMixE!.ref];
        pushCheck(
          "MEDT_WATCH_LOW_RECURRING_MIX",
          `Capital-Heavy Revenue Mix Watch (Recurring Consumables+Service < 55.0%) (${pc.label})`,
          ">= 55.00%",
          watchRecMix,
          "PERCENT",
          "WARNING",
          `Recurring consumables & service mix (${(watchRecMix * 100).toFixed(1)}%) is below 55.0% — elevated hospital capex cyclicality.`,
          refs,
        );
      }

      const repGm = gmE && !gmInv ? gmE.value : undefined;
      const compGm = effGpVal !== undefined && totRevE && !totRevInv && (!gpE || gpE.ccy === totRevE.ccy) ? effGpVal / totRevE.value : undefined;
      const watchGm =
        repGm !== undefined && compGm !== undefined
          ? periodFailedKeys.has("MEDT_GROSS_MARGIN_PROOF") || periodFailedKeys.has("MEDT_GROSS_PROFIT_PROOF") || periodFailedKeys.has("MEDT_REV_MIX_PROOF")
            ? Math.max(repGm, compGm)
            : Math.min(repGm, compGm)
          : repGm ?? compGm;
      const gmFloor = isImagingDiagPeer ? 0.50 : 0.60;
      if (watchGm !== undefined && watchGm < gmFloor) {
        const refs = compGm !== undefined && (repGm === undefined || compGm < repGm)
          ? [...(gmE ? [gmE.ref] : []), ...(gpE ? [gpE.ref] : [totRevE!.ref, cosE!.ref]), totRevE!.ref]
          : [gmE!.ref];
        pushCheck(
          "MEDT_WATCH_LOW_GROSS_MARGIN",
          `Compressed MedTech Gross Margin Watch (< ${(gmFloor * 100).toFixed(0)}%) (${pc.label})`,
          `>= ${(gmFloor * 100).toFixed(1)}%`,
          watchGm,
          "PERCENT",
          "WARNING",
          `Gross Margin (${(watchGm * 100).toFixed(1)}%) fell below ${(gmFloor * 100).toFixed(0)}% MedTech peer floor.`,
          refs,
        );
      }

      const repRdPct = rdPctE?.value;
      const compRdPct = rdE && totRevE && !totRevInv && rdE.ccy === totRevE.ccy ? expenseOutflow(rdE) / totRevE.value : undefined;
      const effRdPct = repRdPct ?? compRdPct;
      if (effRdPct !== undefined && !periodFailedKeys.has("MEDT_RD_INTENSITY_PROOF") && !periodFailedKeys.has("MEDT_REV_MIX_PROOF") && (effRdPct < 0.05 || effRdPct > 0.18)) {
        const refs = rdPctE ? [rdPctE.ref] : [rdE!.ref, totRevE!.ref];
        pushCheck(
          "MEDT_WATCH_RD_INTENSITY",
          `R&D Innovation Intensity Watch (${effRdPct < 0.05 ? "< 5.0% Under-Investment" : "> 18.0% Elevated Burn"}) (${pc.label})`,
          "5.0% .. 18.0%",
          effRdPct,
          "PERCENT",
          "WARNING",
          `R&D intensity (${(effRdPct * 100).toFixed(1)}% of revenue) is outside the 5%–18% mature MedTech benchmark band.`,
          refs,
        );
      }

      const repDio = dioE?.value;
      const compDio = !isAmbiguousYtd && cosE && invE && invE.value > 0 && cosE.ccy === invE.ccy && expenseOutflow(cosE) > 0
        ? (invE.value / (expenseOutflow(cosE) * annFactor)) * 365
        : undefined;
      const watchDio =
        repDio !== undefined && compDio !== undefined
          ? periodFailedKeys.has("MEDT_DIO_PROOF") || periodFailedKeys.has("MEDT_INV_TURNS_PROOF")
            ? Math.min(repDio, compDio)
            : Math.max(repDio, compDio)
          : repDio ?? compDio;
      if (watchDio !== undefined && watchDio > 180) {
        const refs = compDio !== undefined && (repDio === undefined || compDio > repDio)
          ? [...(dioE ? [dioE.ref] : []), invE!.ref, cosE!.ref]
          : [dioE!.ref];
        pushCheck(
          "MEDT_WATCH_HIGH_DIO",
          `Elevated Field / Consignment Inventory DIO Watch (> 180 days) (${pc.label})`,
          "<= 180.0 days",
          watchDio,
          "DAYS",
          "WARNING",
          `Inventory DIO (${watchDio.toFixed(1)} days) exceeds 180 days — watch sterile-implant shelf-life obsolescence and hospital consignment bloat.`,
          refs,
        );
      }

      const repLev = netLevE?.value;
      const compLev = !isAmbiguousYtd && effNetDebtE && ebitdaE && ebitdaE.value > 0 && effNetDebtE.ccy === ebitdaE.ccy ? effNetDebtE.value / (ebitdaE.value * annFactor) : undefined;
      const watchLev =
        repLev !== undefined && compLev !== undefined
          ? periodFailedKeys.has("MEDT_NET_LEVERAGE_PROOF") || periodFailedKeys.has("MEDT_NET_DEBT_PROOF") || periodFailedKeys.has("MEDT_EBITDA_BRIDGE_PROOF")
            ? Math.min(repLev, compLev)
            : Math.max(repLev, compLev)
          : repLev ?? compLev;
      if (watchLev !== undefined && watchLev > 3.5) {
        const refs = compLev !== undefined && (repLev === undefined || compLev > repLev)
          ? [...(netLevE ? [netLevE.ref] : []), ...(netDebtE ? [netDebtE.ref] : [debtE!.ref, cashE!.ref]), ebitdaE!.ref]
          : [netLevE!.ref];
        pushCheck(
          "MEDT_WATCH_HIGH_NET_LEVERAGE",
          `Elevated MedTech Net Leverage Watch (> 3.5x) (${pc.label})`,
          "<= 3.50x",
          watchLev,
          "MULTIPLE",
          "WARNING",
          `Net Leverage (${watchLev.toFixed(2)}x) exceeds 3.5x institutional MedTech M&A / credit threshold.`,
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
        begInstalledBase: begIbE?.value,
        systemsPlaced: placedE?.value,
        systemsRetired: retiredE ? Math.abs(retiredE.value) : undefined,
        endInstalledBase: endIbE?.value,
        systemAsp: aspE?.value,
        systemAspCcy: aspE?.ccy,
        procedures: procsE?.value,
        procsPerSystem: procsPerSysE?.value,
        revPerProcedure: revPerProcE?.value,
        revPerProcedureCcy: revPerProcE?.ccy,
        capitalSystemsRev: capRevE?.value,
        capitalSystemsRevCcy: capRevE?.ccy,
        consumablesRev: consRevE?.value,
        consumablesRevCcy: consRevE?.ccy,
        serviceRev: svcRevE?.value,
        serviceRevCcy: svcRevE?.ccy,
        otherRev: othRevE?.value,
        otherRevCcy: othRevE?.ccy,
        totalRevenue: totRevE?.value,
        totalRevenueCcy: totRevE?.ccy,
        recurringMixPct: repRecMix ?? compRecMix,
        costOfSales: cosE ? expenseOutflow(cosE) : undefined,
        costOfSalesCcy: cosE?.ccy,
        grossProfit: effGpVal,
        grossProfitCcy: gpE?.ccy ?? totRevE?.ccy,
        grossMarginPct: repGm ?? compGm,
        rdExpense: rdE ? expenseOutflow(rdE) : undefined,
        rdExpenseCcy: rdE?.ccy,
        rdPctRev: effRdPct,
        sgaExpense: sgaE ? expenseOutflow(sgaE) : undefined,
        sgaExpenseCcy: sgaE?.ccy,
        sgaPctRev: sgaPctE?.value ?? (sgaE && totRevE && !totRevInv && sgaE.ccy === totRevE.ccy ? expenseOutflow(sgaE) / totRevE.value : undefined),
        daExpense: daOutVal,
        daExpenseCcy: daE?.ccy,
        sbcExpense: sbcOutVal,
        sbcExpenseCcy: sbcE?.ccy,
        otherOpex: otherOpexSignedOut,
        otherOpexCcy: otherOpexE?.ccy,
        ebit: ebitE?.value,
        ebitCcy: ebitE?.ccy,
        ebitMarginPct: ebitMgnE?.value ?? (ebitE && totRevE && !totRevInv && ebitE.ccy === totRevE.ccy ? ebitE.value / totRevE.value : undefined),
        adjEbitda: ebitdaE?.value,
        adjEbitdaCcy: ebitdaE?.ccy,
        adjEbitdaMarginPct: ebitdaMgnE?.value ?? (ebitdaE && totRevE && !totRevInv && ebitdaE.ccy === totRevE.ccy ? ebitdaE.value / totRevE.value : undefined),
        adjNetIncome: adjNiE?.value,
        adjNetIncomeCcy: adjNiE?.ccy,
        ocf: ocfE?.value,
        ocfCcy: ocfE?.ccy,
        capex: capexE ? Math.abs(capexE.value) : undefined,
        capexCcy: capexE?.ccy,
        fcf: effFcfE?.value,
        fcfCcy: effFcfE?.ccy,
        fcfMarginPct: fcfMgnE?.value ?? (effFcfE && totRevE && !totRevInv && effFcfE.ccy === totRevE.ccy ? effFcfE.value / totRevE.value : undefined),
        fcfConversionPct: fcfConvE?.value ?? (effFcfE && ebitdaE && ebitdaE.value > 0 && effFcfE.ccy === ebitdaE.ccy ? effFcfE.value / ebitdaE.value : undefined),
        inventory: invE?.value,
        inventoryCcy: invE?.ccy,
        inventoryTurns: turnsE?.value,
        dioDays: repDio ?? compDio,
        totalDebt: debtE?.value,
        totalDebtCcy: debtE?.ccy,
        cashEquiv: cashE?.value,
        cashEquivCcy: cashE?.ccy,
        netDebt: effNetDebtE?.value,
        netDebtCcy: effNetDebtE?.ccy,
        netLeverageX: repLev ?? compLev,
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: MedtechAuditReport["overallStatus"] =
    schedule.length === 0 || (passCount === 0 && warningCount === 0 && failCount === 0)
      ? "INCOMPLETE"
      : failCount > 0
        ? "FAIL"
        : warningCount > 0
          ? "WARNING"
          : "PASS";

  const latest = schedule[schedule.length - 1];
  const latestWith = <T>(getter: (s: MedtechPeriodSchedule) => T | undefined): T | undefined => {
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
      latestEndInstalledBase: latestWith((s) => s.endInstalledBase),
      latestProcedures: latestWith((s) => s.procedures),
      latestRevPerProcedure: latestWith((s) => s.revPerProcedure),
      latestRevPerProcedureCurrency: latestWith((s) => (s.revPerProcedure !== undefined ? s.revPerProcedureCcy ?? s.currency : undefined)),
      latestTotalRevenue: latestWith((s) => s.totalRevenue),
      latestTotalRevenueCurrency: latestWith((s) => (s.totalRevenue !== undefined ? s.totalRevenueCcy ?? s.currency : undefined)),
      latestRecurringMixPct: latestWith((s) => s.recurringMixPct),
      latestGrossMarginPct: latestWith((s) => s.grossMarginPct),
      latestRdPctRev: latestWith((s) => s.rdPctRev),
      latestEbitMarginPct: latestWith((s) => s.ebitMarginPct),
      latestAdjEbitdaMarginPct: latestWith((s) => s.adjEbitdaMarginPct),
      latestFcf: latestWith((s) => s.fcf),
      latestFcfCurrency: latestWith((s) => (s.fcf !== undefined ? s.fcfCcy ?? s.currency : undefined)),
      latestFcfConversionPct: latestWith((s) => s.fcfConversionPct),
      latestDioDays: latestWith((s) => s.dioDays),
      latestNetDebt: latestWith((s) => s.netDebt),
      latestNetDebtCurrency: latestWith((s) => (s.netDebt !== undefined ? s.netDebtCcy ?? s.currency : undefined)),
      latestNetLeverageX: latestWith((s) => s.netLeverageX),
    },
    warnings,
  };
}

export function buildMedtechDevicesAuditMemoMarkdown(
  report: MedtechAuditReport,
  meta?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.primaryCurrency;
  const lines: string[] = [
    `# Crossfoot Institutional MedTech, Robotic Surgery & Medical Devices Audit Memo`,
    ``,
    `- **Workbook:** \`${report.sourceName}\``,
  ];
  if (meta?.clientName) lines.push(`- **Client / Target:** ${meta.clientName}`);
  if (meta?.engagementPeriod) lines.push(`- **Engagement Period:** ${meta.engagementPeriod}`);
  if (meta?.preparedBy) lines.push(`- **Prepared By:** ${meta.preparedBy}`);
  if (meta?.reviewer) lines.push(`- **Reviewer:** ${meta.reviewer}`);
  lines.push(
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail across ${m.periodCount} periods)`,
    `- **Latest Installed Base / Procedures:** ${m.latestEndInstalledBase !== undefined ? formatMedtechCount(m.latestEndInstalledBase) : "N/A"} / ${m.latestProcedures !== undefined ? formatMedtechCount(m.latestProcedures) : "N/A"}`,
    `- **Latest Revenue / Recurring Mix:** ${m.latestTotalRevenue !== undefined ? formatMedtechMoney(m.latestTotalRevenue, m.latestTotalRevenueCurrency ?? ccy) : "N/A"} / ${m.latestRecurringMixPct !== undefined ? `${(m.latestRecurringMixPct * 100).toFixed(1)}%` : "N/A"}`,
    `- **Latest Gross Margin / R&D % / EBIT Margin:** ${m.latestGrossMarginPct !== undefined ? `${(m.latestGrossMarginPct * 100).toFixed(1)}%` : "N/A"} / ${m.latestRdPctRev !== undefined ? `${(m.latestRdPctRev * 100).toFixed(1)}%` : "N/A"} / ${m.latestEbitMarginPct !== undefined ? `${(m.latestEbitMarginPct * 100).toFixed(1)}%` : "N/A"}`,
    `- **Latest DIO / Net Leverage:** ${m.latestDioDays !== undefined ? `${m.latestDioDays.toFixed(1)} days` : "N/A"} / ${m.latestNetLeverageX !== undefined ? `${m.latestNetLeverageX.toFixed(2)}x` : "N/A"}`,
    ``,
    `## Verification Findings`,
    ``,
  );
  if (report.checks.length === 0) {
    lines.push(`No MedTech, robotic surgery, or medical device schedules detected.`);
  } else {
    for (const c of report.checks) {
      const tag = c.status === "FAIL" ? "[RED]" : c.status === "WARNING" ? "[AMBER]" : "[GREEN]";
      lines.push(`- **${tag} ${c.id} — ${c.label}:** ${c.detail}`);
    }
  }
  return lines.join("\n") + "\n";
}
