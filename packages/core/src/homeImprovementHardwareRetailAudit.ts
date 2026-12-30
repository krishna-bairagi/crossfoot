/**
 * Crossfoot v11.1.0 — Commercial Engine #89:
 * Institutional Home Improvement, Building Materials Retail, Pool/Plumbing & Omnichannel Hardlines Audit Engine
 *
 * Covers global Home Improvement Majors, Pro-Contractor Hardlines & Specialty Building Materials Retailers:
 *   The Home Depot (HD), Lowe's Companies (LOW), Floor & Decor (FND), Tractor Supply (TSCO),
 *   Kingfisher plc (KGF / B&Q / Castorama), Hornbach (HBH), Bunnings / Wesfarmers (WES), Ace Hardware,
 *   Builders FirstSource (BLDR), Pool Corp (POOL), Ferguson Enterprises (FERG), SiteOne Landscape (SITE),
 *   Beacon Roofing Supply (BECN), Sherwin-Williams Paint Stores (SHW), Williams-Sonoma (WSM), RH (RH).
 *
 * Deterministic Institutional Proofs (16 Core Proofs + 2 Consecutive Multi-Period Carryforwards + 5 Peer-Tiered AMBER Watches):
 *   1. HIMP_REV_MIX_PROOF: Pro-Contractor Sales + DIY / Consumer Retail Sales (+ Installation/Services) = Total Net Sales & Pro Sales Mix %
 *   2. HIMP_COMP_DECOMP_PROOF: (1 + Comp Txn %) × (1 + Comp Ticket %) − 1 = Comp Store Sales %; AND Total Transactions × Average Ticket = Total Net Sales
 *   3. HIMP_ONLINE_MIX_PROOF: Digital / Online Sales ÷ Total Net Sales × 100 = Online Penetration % & Big-Ticket (>$1,000) / Private-Label Mix %
 *   4. HIMP_SALES_SQFT_PROOF: Annualized Net Sales ÷ Retail Selling SqFt = Sales / Retail SqFt; AND Annualized Net Sales ÷ Avg/Ending Stores = Sales / Store
 *   5. HIMP_STORE_ROLLFORWARD_PROOF: Beginning Stores + New Store Openings − Store Closures = Ending Stores
 *   6. HIMP_STORE_CARRYFORWARD_PROOF: Current Beginning Stores = Consecutive Prior Period Ending Stores (strict FY/Q/H seriesKey)
 *   7. HIMP_SQFT_ROLLFORWARD_PROOF: Beginning Selling SqFt + Added SqFt − Closed SqFt = Ending Selling SqFt
 *   8. HIMP_SQFT_CARRYFORWARD_PROOF: Current Beginning Selling SqFt = Consecutive Prior Period Ending Selling SqFt (strict FY/Q/H seriesKey)
 *   9. HIMP_GROSS_MARGIN_PROOF: Total Net Sales − Cost of Merchandise Sold = Gross Profit & Gross Margin %
 *  10. HIMP_OPEX_EBIT_PROOF: Gross Profit − SG&A − D&A (or Total OpEx) = Operating Income (EBIT), SG&A % of Sales & Operating Margin %
 *  11. HIMP_EBITDA_BRIDGE_PROOF: Operating Income + D&A (+ Non-GAAP Adjustments) = Adjusted EBITDA & Adj. EBITDA Margin %
 *  12. HIMP_INVENTORY_TURNS_PROOF: Annualized COGS ÷ Avg/Ending Merchandise Inventory = Inventory Turns (×) & DIO = 365 ÷ Turns
 *  13. HIMP_CCC_NWC_PROOF: DSO + DIO − DPO = Cash Conversion Cycle (Days) & Net Working Capital = AR + Inventory − AP
 *  14. HIMP_FCF_ROIC_PROOF: CFO − CapEx = FCF, FCF Conversion % (FCF ÷ Adj. EBITDA) & Annualized NOPAT ÷ Avg/Ending Invested Capital = ROIC %
 *  15. HIMP_NET_DEBT_PROOF: Total Debt − Cash = Net Debt
 *  16. HIMP_LEVERAGE_PROOF: Net Debt ÷ Annualized Adj. EBITDA = Net Debt / EBITDA (×)
 *
 * 5 Peer-Tiered AMBER Watches:
 *   - HIMP_WATCH_COMP_SALES: Comparable Store Sales < -2.0% (R&R / housing turnover contraction)
 *   - HIMP_WATCH_GROSS_MARGIN: Gross Margin < 31% (Home Improvement Majors) or < 26% (Pro Building Materials)
 *   - HIMP_WATCH_INV_TURNS: Inventory Turnover < 3.5× (Majors) or < 5.0× (Pro Building Materials)
 *   - HIMP_WATCH_ROIC: ROIC < 15% (below hardlines capital-return hurdle)
 *   - HIMP_WATCH_LEVERAGE: Net Debt / Adj. EBITDA > 3.0× (Majors) or > 3.5× (Pro/Specialty) OR Adj. EBITDA <= 0 with Net Debt > 0
 */

import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type HomeImpSubsector =
  | "HOME_IMP_WAREHOUSE_MAJOR"
  | "PRO_BUILDING_MATERIALS"
  | "SPECIALTY_HARDLINES_DECOR"
  | "GENERAL_HOME_IMPROVEMENT";

export type HomeImpAuditCheckKind =
  | "HIMP_REV_MIX_PROOF"
  | "HIMP_COMP_DECOMP_PROOF"
  | "HIMP_ONLINE_MIX_PROOF"
  | "HIMP_SALES_SQFT_PROOF"
  | "HIMP_STORE_ROLLFORWARD_PROOF"
  | "HIMP_STORE_CARRYFORWARD_PROOF"
  | "HIMP_SQFT_ROLLFORWARD_PROOF"
  | "HIMP_SQFT_CARRYFORWARD_PROOF"
  | "HIMP_GROSS_MARGIN_PROOF"
  | "HIMP_OPEX_EBIT_PROOF"
  | "HIMP_EBITDA_BRIDGE_PROOF"
  | "HIMP_INVENTORY_TURNS_PROOF"
  | "HIMP_CCC_NWC_PROOF"
  | "HIMP_FCF_ROIC_PROOF"
  | "HIMP_NET_DEBT_PROOF"
  | "HIMP_LEVERAGE_PROOF"
  | "HIMP_WATCH_COMP_SALES"
  | "HIMP_WATCH_GROSS_MARGIN"
  | "HIMP_WATCH_INV_TURNS"
  | "HIMP_WATCH_ROIC"
  | "HIMP_WATCH_LEVERAGE"
  | "HIMP_DOMAIN_PROOF"
  | "HIMP_EVAL_ERROR";

export interface HomeImpAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface HomeImpAuditCheck {
  id: string;
  kind: HomeImpAuditCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  sheetName: string;
  period: string;
  currency?: string;
  areaUnit?: "sf" | "sqm";
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "RATIO" | "DAYS" | "SQFT" | "COUNT" | "PER_UNIT";
  refs: HomeImpAuditRef[];
}

export interface HomeImpPeriodSchedule {
  sheetName: string;
  period: string;
  currency: string;
  areaUnit: "sf" | "sqm";
  subsector: HomeImpSubsector;
  annualizationFactor: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  seq: number;
  isYtdOrPartial: boolean;
  // Sales Mix & Omnichannel
  proSales?: number;
  diySales?: number;
  servicesInstallSales?: number;
  totalNetSales?: number;
  proMixPct?: number;
  onlineSales?: number;
  onlinePenetrationPct?: number;
  bigTicketMixPct?: number;
  // Comp Sales & Transaction / Ticket Decomposition
  customerTransactions?: number;
  avgTicket?: number;
  compTxnPct?: number;
  compTicketPct?: number;
  compSalesPct?: number;
  // Store & Selling Square Footage Rollforwards
  begStores?: number;
  storesOpened?: number;
  storesClosed?: number;
  endStores?: number;
  begSellingSqFt?: number;
  sellingSqFtAdded?: number;
  sellingSqFtClosed?: number;
  endSellingSqFt?: number;
  sellingSqFt?: number;
  salesPerSqFt?: number;
  salesPerStore?: number;
  // Margins, SG&A, EBIT & Adjusted EBITDA
  cogs?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  sgaExpense?: number;
  sgaPctOfSales?: number;
  depreciationAmort?: number;
  operatingIncome?: number;
  operatingMarginPct?: number;
  ebitdaAdjustments?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  // Inventory Turns, Working Capital & Cash Conversion Cycle
  merchandiseInventory?: number;
  inventoryTurns?: number;
  accountsReceivable?: number;
  accountsPayable?: number;
  netWorkingCapital?: number;
  dsoDays?: number;
  dioDays?: number;
  dpoDays?: number;
  cccDays?: number;
  // FCF, ROIC & Capital Structure
  operatingCashFlow?: number;
  capex?: number;
  freeCashFlow?: number;
  fcfConversionPct?: number;
  nopat?: number;
  investedCapital?: number;
  roicPct?: number;
  totalDebt?: number;
  cashAndEquivalents?: number;
  netDebt?: number;
  netDebtToEbitda?: number;
}

export interface HomeImpAuditMetrics {
  periodCount: number;
  currency: string;
  areaUnit: "sf" | "sqm";
  subsector: HomeImpSubsector;
  subsectorLabel: string;
  latestTotalNetSales?: number;
  latestCompSalesPct?: number;
  latestProMixPct?: number;
  latestOnlinePenetrationPct?: number;
  latestAvgTicket?: number;
  latestSalesPerSqFt?: number;
  latestGrossMarginPct?: number;
  latestOperatingMarginPct?: number;
  latestInventoryTurns?: number;
  latestCccDays?: number;
  latestRoicPct?: number;
  latestFreeCashFlow?: number;
  latestNetDebtToEbitda?: number;
  latestEndStores?: number;
}

export interface HomeImpAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: HomeImpAuditMetrics;
  schedule: HomeImpPeriodSchedule[];
  checks: HomeImpAuditCheck[];
  warnings: string[];
}

export interface HomeImpAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface HomeImpAuditOptions {
  materiality?: number;
  currency?: string;
}

export function formatHomeImpCurrencySymbol(ccy: string): string {
  switch ((ccy || "USD").toUpperCase()) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "CHF": return "CHF ";
    case "JPY": return "¥";
    default: return `${ccy.toUpperCase()} `;
  }
}

export function formatHomeImpSubsectorLabel(sub: HomeImpSubsector): string {
  switch (sub) {
    case "HOME_IMP_WAREHOUSE_MAJOR": return "Home Improvement Warehouse Major";
    case "PRO_BUILDING_MATERIALS": return "Pro-Contractor & Building Materials Hardlines";
    case "SPECIALTY_HARDLINES_DECOR": return "Specialty Flooring, Paint & Home Decor Retail";
    default: return "Home Improvement & Omnichannel Hardlines";
  }
}

export function formatHomeImpMoney(v: number, ccy: string): string {
  const sym = formatHomeImpCurrencySymbol(ccy);
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(2)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function fmtNum(v: number, dec = 2): string {
  return Number.isFinite(v) ? v.toFixed(dec) : "N/A";
}

function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  const s = text.replace(/\u00A0/g, " ");
  if (/(?:^|[^A-Za-z])(?:CA|C)\$(?![A-Za-z0-9])|\bCAD\b/i.test(s)) return "CAD";
  if (/(?:^|[^A-Za-z])(?:AU|A)\$(?![A-Za-z0-9])|\bAUD\b/i.test(s)) return "AUD";
  if (/(?:^|[^A-Za-z])US\$(?![A-Za-z0-9])|\bUSD\b/i.test(s)) return "USD";
  if (/\b(?:GBP|MGBP|GBPm|BGBP|GBPb|GBPbn)\b|£/.test(s)) return "GBP";
  if (/\b(?:EUR|MEUR|EURm|BEUR|EURb|EURbn)\b|€/.test(s)) return "EUR";
  if (/\b(?:CHF|MCHF|CHFm|CHFb|CHFbn)\b/i.test(s)) return "CHF";
  if (/\b(?:JPY)\b|¥/.test(s)) return "JPY";
  if (/\$/.test(s)) return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  const s = text.replace(/\u00A0/g, " ").toLowerCase();
  if (
    /\b(?:in\s+)?(?:us\$|ca\$|au\$|c\$|a\$|usd|eur|gbp|cad|aud|chf|\$|€|£)?\s*(?:billions?|bn)\b|\(\s*(?:us\$|ca\$|au\$|c\$|a\$|\$|€|£)?\s*b\s*\)|(?:us\$|ca\$|au\$|c\$|a\$|\$|€|£)\s*(?:bn|b)\b|\b(?:usdbn|eurbn|gbpbn|cadbn|audbn|beur|bgbp)\b/i.test(
      s,
    )
  ) {
    return 1e9;
  }
  if (
    /\b(?:in\s+)?(?:us\$|ca\$|au\$|c\$|a\$|usd|eur|gbp|cad|aud|chf|\$|€|£)?\s*(?:millions?|mm)\b|\(\s*(?:us\$|ca\$|au\$|c\$|a\$|\$|€|£)?\s*m\s*\)|(?:us\$|ca\$|au\$|c\$|a\$|\$|€|£)\s*(?:mm|m)\b|\b(?:usdm|eurm|gbpm|cadm|audm|meur|mgbp)\b/i.test(
      s,
    )
  ) {
    return 1e6;
  }
  if (
    /\b(?:in\s+)?(?:us\$|ca\$|au\$|c\$|a\$|usd|eur|gbp|cad|aud|chf|\$|€|£)?\s*(?:thousands?|000s)\b|(?:us\$|ca\$|au\$|c\$|a\$|\$|€|£)\s*(?:'000s?|000s?|k)\b|'000s?\b|\(\s*(?:us\$|ca\$|au\$|c\$|a\$|\$|€|£)?\s*k\s*\)/i.test(
      s,
    )
  ) {
    return 1e3;
  }
  return undefined;
}

function detectVolumeScaleFromText(text: string): number | undefined {
  const s = text.replace(/\u00A0/g, " ").toLowerCase();
  if (/\b(?:billions?|bn)\b/i.test(s)) return 1e9;
  if (
    /\b(?:millions?|mm)\b|\(\s*(?:m|mm)\s*(?:sq\.?\s*ft\.?|sf|sq\.?\s*m\.?|sqm|m2|m²|txns?|transactions?)?\s*\)|\b(?:msf|m\s*sq\.?\s*ft\.?|mm\s*sf)\b/i.test(
      s,
    )
  ) {
    return 1e6;
  }
  if (
    /\b(?:thousands?|000s)\b|'000s?\b|\(\s*k\s*(?:sq\.?\s*ft\.?|sf|sq\.?\s*m\.?|sqm|m2|m²|txns?|transactions?)?\s*\)|\b(?:ksf|k\s*sq\.?\s*ft\.?)\b/i.test(
      s,
    )
  ) {
    return 1e3;
  }
  return undefined;
}

function isErrorToken(raw: string): boolean {
  const s = raw.trim().toUpperCase();
  return /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|GETTING_DATA|ERR!)$/.test(s);
}

function parseNumericToken(raw: string, isEuLocale = false): { value: number; fromPctString: boolean; hasInlineMult?: boolean; ccy?: string } | null {
  if (!raw) return null;
  const orig = raw.replace(/\u00A0/g, " ").trim();
  if (!orig || orig === "-" || orig === "—" || orig === "–" || /^n\/?a$/i.test(orig) || isErrorToken(orig)) return null;
  const ccy = detectCurrencyFromText(orig);
  let s = orig;
  let neg = false;
  if (/^[−–-]\s*\((.*)\)$/.test(s)) {
    neg = true;
    s = s.replace(/^[−–-]\s*\((.*)\)$/, "$1").trim();
  } else if (/^\((.*)\)$/.test(s)) {
    neg = true;
    s = s.slice(1, -1).trim();
  }
  if (/^[−–-]/.test(s)) {
    neg = true;
    s = s.replace(/^[−–-]\s*/, "");
  } else if (/^\+/.test(s)) {
    s = s.replace(/^\+\s*/, "");
  }
  s = s.replace(/^(?:US\$|CA\$|AU\$|C\$|A\$|USD|EUR|GBP|CAD|AUD|CHF|JPY|\$|€|£|¥)\s*/i, "");
  if (/^[−–-]/.test(s)) {
    neg = true;
    s = s.replace(/^[−–-]\s*/, "");
  }
  const fromPctString = /%$/.test(s);
  s = s.replace(/%$/, "").trim();
  s = s.replace(/\s*(?:x|×|days?|d|turns?|stores?|sq\.?\s*ft\.?|sf|sq\.?\s*m\.?|sqm|m2|m²|(?:\/(?:sf|sq\.?\s*ft\.?|sq\.?\s*m\.?|sqm|m2|m²|store|txn|ticket))(?:\/(?:yr|year|mo(?:nth)?))?)$/i, "").trim();

  let inlineMult = 1;
  let hasInlineMult = false;
  if (/^[\d.,\s]+(?:bn|b)$/i.test(s)) {
    inlineMult = 1e9;
    hasInlineMult = true;
    s = s.replace(/(?:bn|b)$/i, "").trim();
  } else if (/^[\d.,\s]+(?:mm|m)$/i.test(s)) {
    inlineMult = 1e6;
    hasInlineMult = true;
    s = s.replace(/(?:mm|m)$/i, "").trim();
  } else if (/^[\d.,\s]+k$/i.test(s)) {
    inlineMult = 1e3;
    hasInlineMult = true;
    s = s.replace(/k$/i, "").trim();
  }

  s = s.replace(/\s+/g, "");
  if (!s) return null;

  if (isEuLocale) {
    if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(s)) s = s.replace(/\./g, "").replace(",", ".");
    else if (/^\d+,\d+$/.test(s)) {
      s = s.replace(",", ".");
    } else if (/^\d{1,3}(?:\.\d{3})+$/.test(s)) s = s.replace(/\./g, "");
  } else {
    if (/^\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(s)) s = s.replace(/,/g, "");
    else if (/^\d+,\d{1,2}$/.test(s)) s = s.replace(",", ".");
    else s = s.replace(/,/g, "");
  }

  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  const val = (neg ? -num : num) * inlineMult;
  return { value: val === 0 ? 0 : val, fromPctString, hasInlineMult, ccy };
}

type FieldKey =
  | "PRO_SALES"
  | "DIY_SALES"
  | "SERVICES_INSTALL_SALES"
  | "TOTAL_NET_SALES"
  | "PRO_MIX_PCT"
  | "ONLINE_SALES"
  | "ONLINE_PENETRATION_PCT"
  | "BIG_TICKET_MIX_PCT"
  | "CUSTOMER_TXNS"
  | "AVG_TICKET"
  | "COMP_TXN_PCT"
  | "COMP_TICKET_PCT"
  | "COMP_SALES_PCT"
  | "BEG_STORES"
  | "STORES_OPENED"
  | "STORES_CLOSED"
  | "END_STORES"
  | "BEG_SQFT"
  | "SQFT_ADDED"
  | "SQFT_CLOSED"
  | "END_SQFT"
  | "SELLING_SQFT"
  | "SALES_PER_SQFT"
  | "SALES_PER_STORE"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "SGA_EXPENSE"
  | "SGA_PCT"
  | "DA"
  | "OP_INCOME"
  | "OP_MARGIN_PCT"
  | "EBITDA_ADJ"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "INVENTORY"
  | "INV_TURNS"
  | "AR"
  | "AP"
  | "NWC"
  | "DSO_DAYS"
  | "DIO_DAYS"
  | "DPO_DAYS"
  | "CCC_DAYS"
  | "CFO"
  | "CAPEX"
  | "FCF"
  | "FCF_CONV_PCT"
  | "NOPAT"
  | "INVESTED_CAPITAL"
  | "ROIC_PCT"
  | "TOTAL_DEBT"
  | "CASH"
  | "NET_DEBT"
  | "NET_DEBT_EBITDA";

const VOLUME_OR_UNIT_KEYS = new Set<FieldKey>([
  "PRO_MIX_PCT",
  "ONLINE_PENETRATION_PCT",
  "BIG_TICKET_MIX_PCT",
  "CUSTOMER_TXNS",
  "AVG_TICKET",
  "COMP_TXN_PCT",
  "COMP_TICKET_PCT",
  "COMP_SALES_PCT",
  "BEG_STORES",
  "STORES_OPENED",
  "STORES_CLOSED",
  "END_STORES",
  "BEG_SQFT",
  "SQFT_ADDED",
  "SQFT_CLOSED",
  "END_SQFT",
  "SELLING_SQFT",
  "SALES_PER_SQFT",
  "GROSS_MARGIN_PCT",
  "SGA_PCT",
  "OP_MARGIN_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "INV_TURNS",
  "DSO_DAYS",
  "DIO_DAYS",
  "DPO_DAYS",
  "CCC_DAYS",
  "FCF_CONV_PCT",
  "ROIC_PCT",
  "NET_DEBT_EBITDA",
]);

const VOL_SCALE_KEYS = new Set<FieldKey>([
  "CUSTOMER_TXNS",
  "BEG_SQFT",
  "SQFT_ADDED",
  "SQFT_CLOSED",
  "END_SQFT",
  "SELLING_SQFT",
]);

function detectRowScaleOverride(label: string, key: FieldKey, sheetMoneyScale: number): number | undefined {
  if (VOL_SCALE_KEYS.has(key)) return detectVolumeScaleFromText(label);
  if (VOLUME_OR_UNIT_KEYS.has(key)) return undefined;
  const s = label.replace(/\u00A0/g, " ").toLowerCase();
  if (/\b(?:actual|in\s+dollars|exact)\b/i.test(s) && !/millions?|billions?|thousands?/i.test(s)) return 1;
  const explicit = detectMoneyScaleFromText(label);
  if (explicit !== undefined && explicit !== sheetMoneyScale) return explicit;
  return undefined;
}

function detectPeriodLabel(
  raw: string,
): { label: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean } | null {
  const s = raw.replace(/\u00A0/g, " ").trim();
  if (!s) return null;
  // Quarterly first so `FY25 Q1` / `Q1 FY25` / `Q1-25` aren't swallowed by FY!
  let m =
    s.match(/^Q([1-4])\s*(?:FY|CY)?[-/\s]*['’]?(\d{2,4})(?:[AEFP])?$/i) ||
    s.match(/^([1-4])Q\s*(?:FY|CY)?[-/\s]*['’]?(\d{2,4})(?:[AEFP])?$/i);
  if (m) {
    const q = Number(m[1]);
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]) : Number(m[2]);
    return { label: s, ann: 4, seq: yr * 100 + q * 3, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
  }
  m = s.match(/^(?:FY|CY)?\s*['’]?(\d{2,4})[-/\s]*Q([1-4])(?:[AEFP])?$/i);
  if (m) {
    const yr = m[1]!.length === 2 ? 2000 + Number(m[1]) : Number(m[1]);
    const q = Number(m[2]);
    return { label: s, ann: 4, seq: yr * 100 + q * 3, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
  }
  m = s.match(/^Three\s+Months?\s+Ended\s+(\w+)\s+\d{1,2},?\s*(\d{4})$/i);
  if (m) {
    const yr = Number(m[2]);
    const mo = (m[1] ?? "").toLowerCase().slice(0, 3);
    const moMap: Record<string, number> = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
    const moNum = moMap[mo] ?? 12;
    const q = Math.ceil(moNum / 3);
    return { label: s, ann: 4, seq: yr * 100 + moNum, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
  }
  m = s.match(/^(Six|Nine)\s+Months?\s+Ended\s+(\w+)\s+\d{1,2},?\s*(\d{4})$/i);
  if (m) {
    const isSix = m[1]!.toLowerCase() === "six";
    const yr = Number(m[3]);
    return {
      label: s,
      ann: isSix ? 2 : 12 / 9,
      seq: yr * 100 + (isSix ? 6 : 9),
      seriesKey: isSix ? "H" : "YTD",
      seqStep: isSix ? yr * 2 : yr * 12 + 9,
      isYtdOrPartial: true,
    };
  }
  m = s.match(/^(?:FY|CY)\s*['’]?(\d{2,4})[-/](\d{2,4})(?:[AEFP])?$/i);
  if (m) {
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]) : Number(m[2]);
    return { label: s, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = s.match(/^(?:FY|CY)\s*['’]?(\d{2,4})(?:[AEFP])?$/i);
  if (m) {
    const yr = m[1]!.length === 2 ? 2000 + Number(m[1]) : Number(m[1]);
    return { label: s, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = s.match(/^(?:Year|5[23]\s+Weeks?)\s+Ended\s+(?:\w+\s+\d{1,2},?\s*)?(\d{4})$/i);
  if (m) {
    const yr = Number(m[1]);
    return { label: s, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = s.match(/^(20\d{2}|19\d{2})(?:[AEFP])?$/);
  if (m) {
    const yr = Number(m[1]);
    return { label: s, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = s.match(/^([12])H\s*(?:FY|CY)?[-/\s]*['’]?(\d{2,4})$/i) || s.match(/^H([12])\s*(?:FY|CY)?[-/\s]*['’]?(\d{2,4})$/i);
  if (m) {
    const h = Number(m[1]);
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]) : Number(m[2]);
    return { label: s, ann: 2, seq: yr * 100 + h * 6, seriesKey: "H", seqStep: yr * 2 + (h - 1), isYtdOrPartial: true };
  }
  m = s.match(/^(9M|6M|3M|YTD)\s*(?:FY|CY)?[-/\s]*['’]?(\d{2,4})$/i);
  if (m) {
    const tag = m[1]!.toUpperCase();
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]) : Number(m[2]);
    const ann = tag === "9M" ? 12 / 9 : tag === "6M" ? 2 : tag === "3M" ? 4 : 0;
    const seqOff = tag === "9M" ? 9 : tag === "6M" ? 6 : tag === "3M" ? 3 : 45;
    const stepOff = tag === "9M" ? 9 : tag === "6M" ? 6 : tag === "3M" ? 3 : 11;
    return { label: s, ann, seq: yr * 100 + seqOff, seriesKey: "YTD", seqStep: yr * 12 + stepOff, isYtdOrPartial: true };
  }
  m = s.match(/^(?:LTM|TTM)\b/i);
  if (m) return { label: s, ann: 1, seq: 209912, seriesKey: "LTM", seqStep: 2099, isYtdOrPartial: false };
  return null;
}

interface RawCellEntry {
  value: number;
  isPercentFmt: boolean;
  fromPctString: boolean;
  hasInlineMult?: boolean;
  isSqm?: boolean;
  ccy?: string;
  rowScaleOverride?: number;
  rowIndex?: number;
  rawText: string;
  ref: HomeImpAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: HomeImpAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: HomeImpSubsector;
  rowPctUsesPoints: Map<FieldKey, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
    seqStep: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: HomeImpAuditRef }>;
  }>;
}

function classifyHomeImpRow(label: string): { key: FieldKey; priority: number; additive?: boolean; isStrongSignal?: boolean } | null {
  const low = label.replace(/\u00A0/g, " ").trim().toLowerCase();
  if (!low) return null;

  const pctOrRateExcl = /%|\b(?:change|yoy|bps|variance|prior\s+year|growth|margin|ratio|mix|share|penetration)\b/i;

  // Comp Store Sales, Comp Transactions & Comp Average Ticket (match BEFORE Total Transactions/Ticket!)
  if (/\b(?:comp(?:arable)?|same-?store)\s+(?:store\s+)?(?:customer\s+)?(?:transactions?|traffic|txns?)\b/i.test(low) && !/\$|\b(?:dollars?|amount)\b/i.test(low)) {
    return { key: "COMP_TXN_PCT", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:comp(?:arable)?|same-?store)\s+(?:store\s+)?(?:average|avg\.?)\s+ticket\b/i.test(low) && !/\$|\b(?:dollars?|amount)\b/i.test(low)) {
    return { key: "COMP_TICKET_PCT", priority: 4, isStrongSignal: true };
  }
  if (
    /\b(?:comp(?:arable)?(?:\s+store)?\s+sales|same-?store\s+sales|lfl\s+sales|like-?for-?like\s+sales)\b/i.test(low) &&
    !/\$|\b(?:dollars?|amount|transactions?|traffic|txns?|ticket|noi|revenue)\b/i.test(low)
  ) {
    return { key: "COMP_SALES_PCT", priority: 4, isStrongSignal: true };
  }

  // Transactions & Average Ticket
  if (/\b(?:average|avg\.?)\s+ticket\b/i.test(low) && !/%|\b(?:comp|growth|change|yoy|bps)\b/i.test(low)) {
    return { key: "AVG_TICKET", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:customer\s+transactions?|total\s+transactions?)\b/i.test(low) && !/%|\b(?:comp|growth|change|yoy|bps|big[- ]?ticket|over\s+\$1,?000)\b/i.test(low)) {
    return { key: "CUSTOMER_TXNS", priority: 4, isStrongSignal: true };
  }

  // Pro / DIY / Online / Big-Ticket Penetration %
  if (
    /\bpro(?:\s+contractor)?(?:\s+sales)?\s+(?:(?:as\s+(?:a\s+)?)?%|mix|share|penetration)\b/i.test(low) ||
    (/\bpro(?:\s+contractor)?\s+sales\b/i.test(low) && /%/.test(low))
  ) {
    if (!/\b(?:change|growth|yoy|bps|variance|prior\s+year)\b/i.test(low)) {
      return { key: "PRO_MIX_PCT", priority: 4, isStrongSignal: true };
    }
    return null;
  }
  if (
    /\b(?:online|digital|e-?commerce)(?:\s+sales)?\s+(?:(?:as\s+(?:a\s+)?)?%|penetration|mix|share)\b/i.test(low) ||
    (/\b(?:online|digital|e-?commerce)\s+sales\b/i.test(low) && /%/.test(low))
  ) {
    if (!/\b(?:change|growth|yoy|bps|variance|prior\s+year)\b/i.test(low)) {
      return { key: "ONLINE_PENETRATION_PCT", priority: 4, isStrongSignal: true };
    }
    return null;
  }
  if (
    /\b(?:big[- ]?ticket|transactions?\s+over\s+\$1,?000)\b/i.test(low) &&
    (/%|\b(?:mix|share|penetration|of\s+(?:sales|transactions?))\b/i.test(low)) &&
    !/\b(?:change|growth|yoy|bps|variance)\b/i.test(low)
  ) {
    return { key: "BIG_TICKET_MIX_PCT", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:online|digital|e-?commerce)\s+(?:net\s+)?sales\b/i.test(low) && !pctOrRateExcl.test(low)) {
    return { key: "ONLINE_SALES", priority: 4, isStrongSignal: true };
  }

  // Sales per Retail SqFt & Sales per Store (match BEFORE SqFt/Stores!)
  if (/\bsales\s+per\s+(?:retail\s+|selling\s+)?(?:sq\.?\s*ft\.?|square\s+foot|sf|sq\.?\s*m\.?|sqm|m2|m²)\b/i.test(low) && !/%|\b(?:change|growth|yoy|bps)\b/i.test(low)) {
    return { key: "SALES_PER_SQFT", priority: 4, isStrongSignal: true };
  }
  if (/\bsales\s+per\s+(?:average\s+)?(?:retail\s+)?store\b/i.test(low) && !/%|\b(?:change|growth|yoy|bps)\b/i.test(low)) {
    return { key: "SALES_PER_STORE", priority: 4, isStrongSignal: true };
  }

  // Retail Selling Square Footage & Store Rollforwards
  if (
    /\b(?:(?:retail|total|new\s+store|store)\s+)?(?:selling\s+)?(?:sq\.?\s*ft\.?|square\s+feet|square\s+footage|sf|sq\.?\s*m\.?|sqm|m2|m²)\b/i.test(low) &&
    /\b(?:selling|retail|store|footage|sq\.?\s*ft\.?|square\s+feet|square\s+footage|sqm|sq\.?\s*m\.?|m²)\b/i.test(low) &&
    !/%|\b(?:per|sales|rev|cost|rent|expense|change|growth|yoy)\b/i.test(low)
  ) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_SQFT", priority: 4, isStrongSignal: true };
    if (/\b(?:added|additions?|new\s+store|opened)\b/i.test(low)) return { key: "SQFT_ADDED", priority: 4, isStrongSignal: true };
    if (/\b(?:closed|closures?|disposed|removed)\b/i.test(low)) return { key: "SQFT_CLOSED", priority: 4, isStrongSignal: true };
    if (/\b(?:ending|closing|end\.?)\b/i.test(low)) return { key: "END_SQFT", priority: 4, isStrongSignal: true };
    return { key: "SELLING_SQFT", priority: 4, isStrongSignal: true };
  }
  if (
    /\b(?:stores?|warehouses?|showrooms?|branches?)\b/i.test(low) &&
    !/%|\b(?:comp|same-?store|sales|rev|per\s+store|sq\.?\s*ft\.?|square\s+feet|square\s+footage|area|footage|space|sf|sqm|m2|opex|expense|cost|capex|budget|spend|margin|change|growth|yoy)\b/i.test(low)
  ) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_STORES", priority: 4, isStrongSignal: false };
    if (/\b(?:opened|openings?|new\s+stores?|added|acquired)\b/i.test(low)) return { key: "STORES_OPENED", priority: 4, isStrongSignal: false };
    if (/\b(?:closed|closures?|disposed|divested)\b/i.test(low)) return { key: "STORES_CLOSED", priority: 4, isStrongSignal: false };
    if (/\b(?:ending|closing|end\.?|total|count|number\s+of)\b/i.test(low)) {
      return { key: "END_STORES", priority: /\b(?:ending|closing)\b/i.test(low) ? 4 : 3, isStrongSignal: false };
    }
  }

  // Cost of Goods Sold (match BEFORE Total Net Sales so "Cost of Net Sales" never hits TOTAL_NET_SALES!)
  if (/\b(?:cost\s+of\s+(?:merchandise\s+sold|net\s+sales|sales|goods\s+sold|revenues?)|\bcogs\b)\b/i.test(low) && !/%|\b(?:margin|ratio|change|growth|yoy|bps)\b/i.test(low)) {
    return { key: "COGS", priority: 4 };
  }

  // Sales Mix (Pro + DIY + Installation/Services = Total Net Sales)
  const nonRevExcl = /%|\b(?:mix|share|penetration|margin|comp|growth|change|yoy|bps|variance|opex|expense|cost|d\s*&\s*a|capex|per\s+(?:sq|sf|sqm|store))\b/i;
  const isTotalSub = /\b(?:total|subtotal)\b/i.test(low);
  if (/\b(?:pro(?:\s+contractor|\s+customer)?|commercial\s+building\s+materials|lumber\s*(?:&|and)\s*building\s+materials)\s+(?:net\s+)?(?:sales|revenues?)\b/i.test(low) && !nonRevExcl.test(low)) {
    return { key: "PRO_SALES", priority: isTotalSub ? 5 : 4, additive: !isTotalSub, isStrongSignal: true };
  }
  if (/\b(?:diy|do-?it-?yourself|consumer\s+retail|decor\s*(?:&|and)\s*hardlines|hardlines\s*(?:&|and)\s*garden)\s+(?:net\s+)?(?:sales|revenues?)\b/i.test(low) && !nonRevExcl.test(low)) {
    return { key: "DIY_SALES", priority: isTotalSub ? 5 : 4, additive: !isTotalSub, isStrongSignal: true };
  }
  if (/\b(?:installation|services?\s*(?:&|and)\s*other|other\s+hardlines)\s*(?:sales|revenues?)\b/i.test(low) && !nonRevExcl.test(low)) {
    return { key: "SERVICES_INSTALL_SALES", priority: isTotalSub ? 4 : 3, additive: !isTotalSub };
  }
  if (
    /\b(?:total\s+(?:net\s+)?(?:sales|revenues?)|consolidated\s+(?:net\s+)?(?:sales|revenues?)|net\s+sales)\b/i.test(low) &&
    !/%|\b(?:pro|diy|online|digital|comp|same-?store|per|margin|growth|change|yoy|bps|cost\s+of|cogs|returns?)\b/i.test(low)
  ) {
    return { key: "TOTAL_NET_SALES", priority: 4 };
  }

  // Gross Profit, SG&A, D&A, NOPAT, EBIT & Adj. EBITDA
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low) && /\(\s*(?:us\$|c\$|a\$|\$|€|£|usd|eur|gbp)\s*\)|\b(?:dollars?|amount)\b/i.test(low) && !/%/.test(low)) {
    return { key: "GROSS_PROFIT", priority: 4 };
  }
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) return { key: "GROSS_MARGIN_PCT", priority: 4 };
  if (/\bgross\s+profit\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy|bps)\b/i.test(low)) return { key: "GROSS_PROFIT", priority: 4 };
  if (
    /\b(?:sg&a|selling,?\s+general\s+(?:and|&)\s+administrative)\b/i.test(low) &&
    (/%|\b(?:ratio|margin)\b/i.test(low)) &&
    !/\b(?:change|yoy|bps|variance)\b/i.test(low)
  ) {
    return { key: "SGA_PCT", priority: 4 };
  }
  if (/\b(?:sg&a|selling,?\s+general\s+(?:and|&)\s+administrative)(?:\s+expenses?)?\b/i.test(low) && !/%|\b(?:ratio|margin|change|growth|yoy|bps)\b/i.test(low)) {
    return { key: "SGA_EXPENSE", priority: 4 };
  }
  if (/\b(?:operating\s+(?:income\s+)?margin|ebit\s+margin)\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) return { key: "OP_MARGIN_PCT", priority: 4 };
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\s+margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) return { key: "ADJ_EBITDA_MARGIN_PCT", priority: 4 };
  if (/\b(?:ebitda\s+adj(?:ustments?)?|non-?gaap\s+adj(?:ustments?)?)\b/i.test(low) && !/%/.test(low)) return { key: "EBITDA_ADJ", priority: 3 };
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/%|\b(?:margin|ratio|debt|leverage|adjustments?|conversion|ebitdar|change|growth|yoy|bps)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 4 : 3 };
  }
  // Match NOPAT BEFORE OP_INCOME so "After-Tax Operating Income" & "Net Operating Profit After Tax" never collide with OP_INCOME!
  if (/\b(?:nopat|net\s+operating\s+profit\s+after\s+tax|after-?tax\s+operating\s+income)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "NOPAT", priority: 4 };
  }
  if (/\b(?:operating\s+(?:income|earnings?|profit)|\bebit\b)\b/i.test(low) && !/%|\b(?:margin|cash\s+flow|cfo|after-?tax|nopat|before\s+d\s*&\s*a|change|growth|yoy|bps)\b/i.test(low)) {
    return { key: "OP_INCOME", priority: 4 };
  }
  if (/\b(?:depreciation(?:\s+(?:and|&)\s+amortization)?|d\s*&\s*a)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "DA", priority: 3 };
  }

  // Inventory Turns, Working Capital & Cash Conversion Cycle
  if (/\b(?:merchandise\s+)?inventory\s+turn(?:over|s)?\b/i.test(low) && !/%|\b(?:change|yoy|bps)\b/i.test(low)) return { key: "INV_TURNS", priority: 4 };
  if (/\b(?:days?\s+inventory\s+outstanding|\bdio\b)\b/i.test(low) && !/%|\b(?:change|yoy)\b/i.test(low)) return { key: "DIO_DAYS", priority: 4 };
  if (/\b(?:days?\s+sales\s+outstanding|\bdso\b)\b/i.test(low) && !/%|\b(?:change|yoy)\b/i.test(low)) return { key: "DSO_DAYS", priority: 4 };
  if (/\b(?:days?\s+payable\s+outstanding|\bdpo\b)\b/i.test(low) && !/%|\b(?:change|yoy)\b/i.test(low)) return { key: "DPO_DAYS", priority: 4 };
  if (/\b(?:cash\s+conversion\s+cycle|\bccc\b)\b/i.test(low) && !/%|\b(?:change|yoy)\b/i.test(low)) return { key: "CCC_DAYS", priority: 4 };
  if (/\b(?:net\s+working\s+capital|\bnwc\b)\b/i.test(low) && !/%|\b(?:margin|change\s+in|ratio|sales)\b/i.test(low)) return { key: "NWC", priority: 4 };
  if (
    /\b(?:merchandise\s+)?inventor(?:y|ies)\b/i.test(low) &&
    !/%|\b(?:turn|dio|days|change|reserve|allowance|provision|write-?down|shrink|beginning|opening|beg\.?)\b/i.test(low)
  ) {
    return { key: "INVENTORY", priority: /\b(?:ending|closing)\b/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:accounts?\s+receivable|\btrade\s+receivables?\b)\b/i.test(low) && !/%|\b(?:dso|days|turn|change\s+in|allowance|reserve|provision|beginning|opening|beg\.?)\b/i.test(low)) {
    return { key: "AR", priority: /\b(?:ending|closing)\b/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:accounts?\s+payable|\btrade\s+payables?\b)\b/i.test(low) && !/%|\b(?:dpo|days|turn|change\s+in|beginning|opening|beg\.?)\b/i.test(low)) {
    return { key: "AP", priority: /\b(?:ending|closing)\b/i.test(low) ? 5 : 4 };
  }

  // Cash Flow, ROIC & Leverage
  if (/\b(?:fcf|free\s+cash\s+flow)\s+conversion\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) return { key: "FCF_CONV_PCT", priority: 4 };
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:provided\s+by|from)\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low) && !/%|\b(?:margin|ratio|conversion|change|growth|yoy)\b/i.test(low)) {
    return { key: "CFO", priority: 4 };
  }
  if (/\b(?:capital\s+expenditures?|\bcapex\b)\b/i.test(low) && !/%|\b(?:intensity|ratio|margin|change|growth|yoy)\b/i.test(low)) return { key: "CAPEX", priority: 4 };
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/%|\b(?:conversion|ratio|margin|yield|change|growth|yoy)\b/i.test(low)) return { key: "FCF", priority: 4 };
  if (/\b(?:roic|return\s+on\s+invested\s+capital)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) return { key: "ROIC_PCT", priority: 4 };
  if (/\b(?:invested\s+capital|average\s+invested\s+capital)\b/i.test(low) && !/%|\b(?:return|roic|change|growth|yoy)\b/i.test(low)) {
    return { key: "INVESTED_CAPITAL", priority: 4 };
  }
  if (/\b(?:net\s+debt\s*(?:\/|\bto\b)\s*(?:adj(?:usted)?\.?\s+)?ebitda|net\s+leverage(?:\s+ratio)?)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "NET_DEBT_EBITDA", priority: 4 };
  }
  if (/\bnet\s+debt\b/i.test(low) && !/\/|\b(?:ebitda|to\s+ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) return { key: "NET_DEBT", priority: 4 };
  if (/\b(?:total\s+(?:consolidated\s+|adjusted\s+)?debt|gross\s+debt|total\s+borrowings?)\b/i.test(low) && !/\/|\b(?:net|ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 4 };
  }
  if (/\b(?:cash\s+(?:and|&)\s+cash\s+equivalents?|unrestricted\s+cash|ending\s+cash)\b/i.test(low) && !/%|\b(?:flow|conversion|change\s+in)\b/i.test(low)) {
    return { key: "CASH", priority: 4 };
  }

  return null;
}

const EXPLICIT_HOMEIMP_ISSUER_OR_TERM_RE =
  /\b(?:home\s+depot|lowe'?s\s+companies|lowe'?s\s+home|floor\s*(?:&|and)\s*decor|tractor\s+supply|kingfisher|b&q|castorama|hornbach|bunnings|ace\s+hardware|builders\s+firstsource|sherwin-?williams|williams-?sonoma|restoration\s+hardware|home\s+improvement|pro\s+contractor\s+sales|big[- ]?ticket\s+transactions?)\b/i;

function detectHomeImpSubsector(bannerText: string, corpus: string): HomeImpSubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[HomeImpSubsector, number]> = [
    ["HOME_IMP_WAREHOUSE_MAJOR", scoreFor(/\b(?:home\s+depot|lowe'?s|kingfisher|b&q|castorama|hornbach|bunnings|home\s+improvement|big[- ]?ticket|retail\s+selling\s+sq)\b/i)],
    ["PRO_BUILDING_MATERIALS", scoreFor(/\b(?:builders\s+firstsource|pool\s+corp|ferguson|siteone|beacon\s+roofing|pro\s+contractor|building\s+materials|lumber\s*(?:&|and)\s*building)\b/i)],
    ["SPECIALTY_HARDLINES_DECOR", scoreFor(/\b(?:floor\s*(?:&|and)\s*decor|tractor\s+supply|sherwin-?williams|williams-?sonoma|restoration\s+hardware|hardlines|flooring|paint\s+stores?)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_HOME_IMPROVEMENT";
}

function isNonHomeImpSheet(bannerText: string, corpus: string): boolean {
  const combined = `${bannerText} ${corpus}`.toLowerCase();
  const nonHimp = [
    /\b(?:grocery|supermarket|pharmacy\s+scripts?|fuel\s+gallons?|membership\s+fees?|costco|kroger|walgreens|cvs\s+health)\b/i,
    /\b(?:target\s+corp|walmart|best\s+buy|general\s+merchandise|autozone|o'?reilly|advance\s+auto|auto\s+parts|\bdifm\b)\b/i,
    /\b(?:restaurant|qsr\b|franchise\s+royalties?|mcdonald|chipotle|starbucks|domino'?s|pizza|wingstop|shake\s+shack|fast\s+casual|average\s+unit\s+volume|\bauv\b)\b/i,
    /\b(?:luxury|handbags?|leather\s+goods|lvmh|hermes|apparel|footwear|nike|lululemon)\b/i,
    /\b(?:auto\s+dealership|new\s+vehicle\s+units?|used\s+vehicle|floorplan|f&i\s+pru)\b/i,
    /\b(?:homebuilder|net\s+orders|backlog\s+units|home\s+closings|d\.?\s*r\.?\s*horton|lennar|pultegroup|toll\s+brothers)\b/i,
    /\b(?:fleet\s+oec|dollar\s+utilization|united\s+rentals|ashtead|equipment\s+rental)\b/i,
    /\b(?:wholesale\s+distribution|specialty\s+distribution|grainger|fastenal|msc\s+industrial|watsco|ferguson\s+enterprises)\b/i,
    /\b(?:self-?storage|cold-?storage|revpaf|ffo\s+per\s+share|affo\s+per\s+share|same-?store\s+noi|ebitdare)\b/i,
    /\b(?:arpu\b|postpaid|wireless\s+subscribers?|load\s+factor|delta\s+air|united\s+airlines|american\s+airlines|rasm\b|casm\b)\b/i,
    /\b(?:sawlog|pulpwood|timberland|contract\s+drilling|active\s+rig\s+days|cet1\b|naic\s+rbc|available\s+seat\s+miles|revpar\b|annual\s+recurring\s+revenue|\barr\b)\b/i,
  ].some((re) => re.test(combined));
  if (nonHimp) return true;
  if (EXPLICIT_HOMEIMP_ISSUER_OR_TERM_RE.test(combined)) return false;
  return false;
}

function normalizePct(entry: RawCellEntry, key: FieldKey, rowUsesPoints: boolean, expectedPct?: number): number {
  if (entry.isPercentFmt) return entry.value * 100;
  if (entry.fromPctString) return entry.value;
  if (expectedPct !== undefined && Number.isFinite(expectedPct)) {
    const asPoints = entry.value;
    const asDecimal = entry.value * 100;
    const errPts = Math.abs(asPoints - expectedPct);
    const errDec = Math.abs(asDecimal - expectedPct);
    if (errPts < errDec * 0.25 && errPts <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asPoints;
    if (errDec < errPts * 0.25 && errDec <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asDecimal;
  }
  if (key === "FCF_CONV_PCT" && entry.value > 0 && entry.value <= 2.5 && !rowUsesPoints) return entry.value * 100;
  if (rowUsesPoints && Math.abs(entry.value) >= 0.25) return entry.value;
  if (key === "COMP_SALES_PCT" || key === "COMP_TXN_PCT" || key === "COMP_TICKET_PCT") {
    if (!rowUsesPoints && Math.abs(entry.value) > 0 && Math.abs(entry.value) < 0.25) return entry.value * 100;
    return entry.value;
  }
  if (Math.abs(entry.value) <= 1.0) {
    return entry.value * 100;
  }
  return entry.value;
}

function normalizeMoney(entry: RawCellEntry, sheetScale: number): number {
  if (entry.hasInlineMult) return entry.value;
  const sc = entry.rowScaleOverride ?? sheetScale;
  return entry.value * sc;
}

function normalizeUnit(entry: RawCellEntry): number {
  if (entry.hasInlineMult) return entry.value;
  const sc = entry.rowScaleOverride ?? 1;
  return entry.value * sc;
}

function colIndexToLetter(col: number): string {
  let s = "";
  let n = col;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || "A";
}

function buildRowPctPointsMap(periods: Array<{ fields: Map<FieldKey, RawCellEntry> }>): Map<FieldKey, boolean> {
  const map = new Map<FieldKey, boolean>();
  const pctKeys: FieldKey[] = [
    "PRO_MIX_PCT",
    "ONLINE_PENETRATION_PCT",
    "BIG_TICKET_MIX_PCT",
    "COMP_TXN_PCT",
    "COMP_TICKET_PCT",
    "COMP_SALES_PCT",
    "GROSS_MARGIN_PCT",
    "SGA_PCT",
    "OP_MARGIN_PCT",
    "ADJ_EBITDA_MARGIN_PCT",
    "FCF_CONV_PCT",
    "ROIC_PCT",
  ];
  for (const pk of pctKeys) {
    let hasPoints = false;
    for (const pb of periods) {
      const e = pb.fields.get(pk);
      if (e && !e.isPercentFmt && !e.fromPctString && Math.abs(e.value) > (pk === "FCF_CONV_PCT" ? 3.0 : 1.0)) {
        hasPoints = true;
        break;
      }
    }
    map.set(pk, hasPoints);
  }
  return map;
}

function parseXlsxSheets(wb: XlsxWorkbookModel, overrideCurrency?: string): ParsedSheetTable[] {
  const tables: ParsedSheetTable[] = [];

  for (const sheet of wb.sheets) {
    const grid = new Map<number, Map<number, { raw: string; num?: number; isPercentFmt?: boolean; ccy?: string; addr: string; err?: boolean }>>();
    let maxRow = 0;
    let maxCol = 0;
    const allTexts: string[] = [sheet.name];
    let euHits = 0;
    let usHits = 0;

    for (const [addr, cell] of sheet.cells.entries()) {
      const col = cell.col;
      const row = cell.row;
      maxRow = Math.max(maxRow, row);
      maxCol = Math.max(maxCol, col);
      const effVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
      const rawStr = effVal !== undefined && effVal !== null ? String(effVal).trim() : "";
      if (rawStr) {
        allTexts.push(rawStr);
        if (/^\d{1,3}(?:\.\d{3})+,\d+%?$/.test(rawStr) || /^(?:[€£$]?\s*)?\d+,\d{1,2}%?$/.test(rawStr)) euHits++;
        if (/^\d{1,3}(?:,\d{3})+\.\d+%?$/.test(rawStr) || /^(?:[€£$]?\s*)?\d+\.\d{1,2}%?$/.test(rawStr)) usHits++;
      }
      if (!grid.has(row)) grid.set(row, new Map());
      grid.get(row)!.set(col, {
        raw: rawStr,
        num: typeof effVal === "number" && Number.isFinite(effVal) ? effVal : undefined,
        isPercentFmt: Boolean(cell.isPercentFmt) || (typeof cell.numFmt === "string" && cell.numFmt.includes("%")),
        ccy: detectCurrencyFromText(cell.numFmt || rawStr),
        addr,
        err:
          cell.rawType === "error" ||
          cell.staleCheckStatus === "EVAL_ERROR" ||
          (typeof effVal === "number" && !Number.isFinite(effVal)) ||
          isErrorToken(rawStr),
      });
    }

    if (maxRow === 0 || maxCol === 0) continue;

    let headerRow = -1;
    let periodCols: Array<{ col: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean }> = [];
    for (let r = 1; r <= Math.min(maxRow, 20); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const found: typeof periodCols = [];
      for (let c = 2; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (!cell?.raw) continue;
        const p = detectPeriodLabel(cell.raw);
        if (p) found.push({ col: c, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial });
      }
      if (found.length > periodCols.length) {
        periodCols = found;
        headerRow = r;
      }
    }
    if (headerRow < 0 || periodCols.length === 0) continue;

    let bannerText = sheet.name;
    for (let r = 1; r <= Math.min(maxRow, headerRow); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      for (let c = 1; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (cell?.raw) bannerText += " " + cell.raw;
      }
    }
    const corpus = allTexts.join(" | ");
    if (isNonHomeImpSheet(bannerText, corpus)) continue;

    const isEuLocale = euHits > usHits;
    const sheetScale = detectMoneyScaleFromText(bannerText) ?? 1;
    const sheetCurrency = (overrideCurrency || detectCurrencyFromText(bannerText) || "USD").toUpperCase();

    const seenPeriodCounts = new Map<string, number>();
    for (const pc of periodCols) seenPeriodCounts.set(pc.period, (seenPeriodCounts.get(pc.period) ?? 0) + 1);

    const periodBuckets = periodCols.map((pc) => ({
      col: pc.col,
      period: (seenPeriodCounts.get(pc.period) ?? 0) > 1 ? `${pc.period} (Col ${colIndexToLetter(pc.col)})` : pc.period,
      ann: pc.ann,
      seq: pc.seq,
      seriesKey: pc.seriesKey,
      seqStep: pc.seqStep,
      isYtdOrPartial: pc.isYtdOrPartial,
      fields: new Map<FieldKey, RawCellEntry>(),
      formulaErrors: [] as Array<{ label: string; raw: string; ref: HomeImpAuditRef }>,
    }));

    let currentSectionScale = sheetScale;
    let strongSignals = 0;
    const firstPeriodCol = Math.min(...periodCols.map((pc) => pc.col));

    for (let r = headerRow + 1; r <= maxRow; r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const c1 = rowMap.get(1);
      const c2 = firstPeriodCol > 2 ? rowMap.get(2) : undefined;
      let label = "";
      if (c1?.raw && !/^\d+$/.test(c1.raw)) label = c1.raw;
      else if (c2?.raw && !/^\d+$/.test(c2.raw)) label = c2.raw;
      else label = c1?.raw || c2?.raw || "";
      if (!label) continue;

      let hasAnyPeriodVal = false;
      for (const pb of periodBuckets) {
        const c = rowMap.get(pb.col);
        if (c && (c.num !== undefined || (c.raw && (parseNumericToken(c.raw, isEuLocale) !== null || c.err)))) {
          hasAnyPeriodVal = true;
          break;
        }
      }
      if (!hasAnyPeriodVal) {
        const isFootprintOrVolumeHeader =
          /\b(?:footprint|store\s+count|stores?|sq\.?\s*ft\.?|square\s+feet|square\s+footage|sqm|transactions?|traffic|headcount|units?)\b/i.test(label) &&
          !detectCurrencyFromText(label);
        if (!isFootprintOrVolumeHeader) {
          const secScale = detectMoneyScaleFromText(label);
          if (secScale !== undefined) currentSectionScale = secScale;
        }
        continue;
      }

      const cls = classifyHomeImpRow(label);
      if (!cls) continue;
      const { key, priority, additive, isStrongSignal } = cls;
      if (isStrongSignal) strongSignals++;

      const rowScaleOverride =
        detectRowScaleOverride(label, key, currentSectionScale) ??
        (!VOLUME_OR_UNIT_KEYS.has(key) && currentSectionScale !== sheetScale ? currentSectionScale : undefined);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: HomeImpAuditRef = { sheet: sheet.name, address: cell.addr, label };
        if (cell.err) {
          pb.formulaErrors.push({ label, raw: cell.raw || "#ERR!", ref });
          continue;
        }
        let val: number | undefined = cell.num;
        const isPercentFmt = Boolean(cell.isPercentFmt);
        let fromPctString = false;
        let hasInlineMult = false;
        let ccy = cell.ccy;
        if (val === undefined && cell.raw) {
          const parsed = parseNumericToken(cell.raw, isEuLocale);
          if (parsed) {
            val = parsed.value;
            fromPctString = parsed.fromPctString;
            hasInlineMult = Boolean(parsed.hasInlineMult);
            ccy = ccy || parsed.ccy;
          }
        }
        if (val === undefined || !Number.isFinite(val)) continue;
        ccy = ccy || detectCurrencyFromText(label);

        const existing = pb.fields.get(key);
        const nextEntry: RawCellEntry = {
          value: val,
          isPercentFmt,
          fromPctString,
          hasInlineMult,
          isSqm: /\b(?:sqm|sq\.?\s*m\.?|m2|square\s+met(?:re|er)s?)\b|m²/i.test(label) || /\/(?:sqm|sq\.?\s*m\.?|m2|m²)/i.test(cell.raw || ""),
          ccy,
          rowScaleOverride,
          rowIndex: r,
          rawText: cell.raw || String(val),
          ref,
          priority,
          additive,
          sourceRefs: [ref],
        };
        if (!existing) pb.fields.set(key, nextEntry);
        else if (priority > existing.priority) pb.fields.set(key, nextEntry);
        else if (priority === existing.priority && additive && existing.additive) {
          const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? sheetScale);
          const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? sheetScale);
          existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
          existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
        }
      }
    }

    const hasExplicitTitle = EXPLICIT_HOMEIMP_ISSUER_OR_TERM_RE.test(bannerText);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: sheetCurrency,
      moneyScale: sheetScale,
      subsector: detectHomeImpSubsector(bannerText, corpus),
      rowPctUsesPoints: buildRowPctPointsMap(periods),
      periods,
    });
  }

  return tables;
}

function parsePdfFallback(pdfDoc: PdfExtractionResult, overrideCurrency?: string): ParsedSheetTable[] {
  const bannerParts: string[] = [];
  const allParts: string[] = [];
  for (const t of pdfDoc.tables) {
    if (t.title) { bannerParts.push(t.title); allParts.push(t.title); }
    if (t.bannerText) { bannerParts.push(t.bannerText); allParts.push(t.bannerText); }
    for (const h of t.headers) if (h) allParts.push(h);
    for (const r of t.rows) {
      allParts.push(r.label);
      for (const c of r.cells) if (c.rawText) allParts.push(c.rawText);
    }
  }
  const bannerText = bannerParts.join("\n");
  const fullText = allParts.join("\n");
  if (!fullText || isNonHomeImpSheet(bannerText, fullText)) return [];
  if (!EXPLICIT_HOMEIMP_ISSUER_OR_TERM_RE.test(fullText)) return [];

  const moneyScale = detectMoneyScaleFromText(bannerText) ?? detectMoneyScaleFromText(fullText) ?? 1;
  const currency = (overrideCurrency || detectCurrencyFromText(bannerText) || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, { period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean; fields: Map<FieldKey, RawCellEntry>; formulaErrors: Array<{ label: string; raw: string; ref: HomeImpAuditRef }> }>();
  let strongSignals = 0;

  for (const tbl of pdfDoc.tables) {
    const tblBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    const tblScale = detectMoneyScaleFromText(tblBanner) ?? moneyScale;
    const detectedCols: Array<{ idx: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean }> = [];
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const p = detectPeriodLabel(tbl.headers[hi]!);
      if (p) detectedCols.push({ idx: hi, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial });
    }
    const headerOffset = tbl.headers.length > 0 && detectedCols.length > 0 && !detectPeriodLabel(tbl.headers[0]!) ? 1 : 0;

    for (let ri = 0; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      const cls = classifyHomeImpRow(row.label);
      if (!cls || row.cells.length === 0) continue;
      if (cls.isStrongSignal) strongSignals++;
      const rowScaleOverride =
        detectRowScaleOverride(row.label, cls.key, tblScale) ??
        (!VOLUME_OR_UNIT_KEYS.has(cls.key) && tblScale !== moneyScale ? tblScale : undefined);

      const targets =
        detectedCols.length > 0
          ? detectedCols
              .map((dc) => ({ dc, cellIdx: dc.idx - headerOffset }))
              .filter((x) => x.cellIdx >= 0 && x.cellIdx < row.cells.length)
          : [{ dc: { idx: 0, period: "Reported Period", ann: 1, seq: 202550, seriesKey: "FY" as const, seqStep: 2025, isYtdOrPartial: false }, cellIdx: row.cells.length - 1 }];

      for (const { dc, cellIdx } of targets) {
        const cell = row.cells[cellIdx]!;
        const cellText = cell.rawText ?? "";
        if (!cellText) continue;
        const ref: HomeImpAuditRef = { sheet: `PDF_P${tbl.page}`, address: `R${ri + 1}C${cellIdx + 1}`, label: row.label };
        if (!periodMap.has(dc.period)) {
          periodMap.set(dc.period, { period: dc.period, ann: dc.ann, seq: dc.seq, seriesKey: dc.seriesKey, seqStep: dc.seqStep, isYtdOrPartial: dc.isYtdOrPartial, fields: new Map(), formulaErrors: [] });
        }
        const pb = periodMap.get(dc.period)!;
        if (isErrorToken(cellText)) {
          pb.formulaErrors.push({ label: row.label, raw: cellText, ref });
          continue;
        }
        const parsed = parseNumericToken(cellText, pdfDoc.detectedLocale === "EU");
        if (!parsed) continue;
        const existing = pb.fields.get(cls.key);
        const nextEntry: RawCellEntry = {
          value: parsed.value,
          isPercentFmt: false,
          fromPctString: parsed.fromPctString,
          hasInlineMult: Boolean(parsed.hasInlineMult),
          isSqm: /\b(?:sqm|sq\.?\s*m\.?|m2|square\s+met(?:re|er)s?)\b|m²/i.test(row.label),
          ccy: parsed.ccy || detectCurrencyFromText(row.label),
          rowScaleOverride,
          rowIndex: ri + 1,
          rawText: cellText,
          ref,
          priority: cls.priority,
          additive: cls.additive,
          sourceRefs: [ref],
        };
        if (!existing) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority > existing.priority) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority === existing.priority && cls.additive && existing.additive) {
          const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? moneyScale);
          const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? moneyScale);
          existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
          existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
        }
      }
    }
  }

  const periods = [...periodMap.values()].sort((a, b) => a.seq - b.seq);
  if (periods.length === 0 || strongSignals < 2) return [];

  return [
    {
      sheetName: "PDF_HomeImp_Schedule",
      bannerText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectHomeImpSubsector(bannerText, fullText),
      rowPctUsesPoints: buildRowPctPointsMap(periods),
      periods,
    },
  ];
}

export function runHomeImprovementHardlinesAudit(
  input: HomeImpAuditInput,
  opts?: HomeImpAuditOptions,
): HomeImpAuditReport {
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "home_improvement_schedule.xlsx";
  const evaluatedAtIso = new Date().toISOString();
  const warnings: string[] = [];

  let tables: ParsedSheetTable[] = [];
  if (input.xlsxModel) tables = parseXlsxSheets(input.xlsxModel, opts?.currency);
  if (tables.length === 0 && input.pdfDoc) tables = parsePdfFallback(input.pdfDoc, opts?.currency);

  if (tables.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        periodCount: 0,
        currency: (opts?.currency || "USD").toUpperCase(),
        areaUnit: "sf",
        subsector: "GENERAL_HOME_IMPROVEMENT",
        subsectorLabel: formatHomeImpSubsectorLabel("GENERAL_HOME_IMPROVEMENT"),
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const explicitMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const checks: HomeImpAuditCheck[] = [];
  const schedule: HomeImpPeriodSchedule[] = [];
  let checkIdx = 1;
  const nextId = () => `HIMP-${checkIdx++}`;

  const moneyTol = (scale: number, mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat !== undefined) return Math.max(explicitMat, fpFloor);
    return Math.max(scale * 0.5, Math.abs(mag) * 0.005, 1.0);
  };
  const pctTol = (): number => (explicitMat === 0 ? 1e-4 : 0.15);
  const ratioTol = (): number => (explicitMat === 0 ? 1e-4 : 0.05);
  const daysTol = (): number => (explicitMat === 0 ? 1e-3 : 0.5);
  const perUnitTol = (mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat === 0) return fpFloor;
    return Math.max(Math.abs(mag) * 0.005, 0.5);
  };
  const storeCountTol = (): number => (explicitMat === 0 ? 1e-6 : 0.5);
  const sqftTol = (mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat === 0) return fpFloor;
    return Math.max(Math.abs(mag) * 0.002, 0.5);
  };
  const salesPerStoreTol = (mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat !== undefined) return Math.max(explicitMat, fpFloor);
    return Math.max(Math.abs(mag) * 0.005, 1.0);
  };

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const sym = formatHomeImpCurrencySymbol(ccy);
    const pushCheck = (chk: Omit<HomeImpAuditCheck, "id" | "currency">) => {
      checks.push({ id: nextId(), currency: ccy, ...chk });
    };

    const distinctCcys = new Set<string>([ccy]);
    for (const pb of tbl.periods) {
      for (const e of pb.fields.values()) if (e.ccy) distinctCcys.add(e.ccy.toUpperCase());
    }
    if (distinctCcys.size > 1) {
      warnings.push(`${tbl.sheetName}: Mixed currency tokens detected (${[...distinctCcys].join(", ")}); verify FX translation consistency.`);
    }

    const sortedPeriods = [...tbl.periods].sort((a, b) => a.seq - b.seq);
    const periodSchedulesForTable: Array<{
      ann: number;
      seq: number;
      seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
      seqStep: number;
      sched: HomeImpPeriodSchedule;
      begStoreRef?: HomeImpAuditRef;
      endStoreRef?: HomeImpAuditRef;
      begSqFtRef?: HomeImpAuditRef;
      endSqFtRef?: HomeImpAuditRef;
    }> = [];

    for (const pb of sortedPeriods) {
      const f = pb.fields;
      const refsOf = (...keys: FieldKey[]): HomeImpAuditRef[] => {
        const out: HomeImpAuditRef[] = [];
        for (const k of keys) {
          const e = f.get(k);
          if (e) out.push(...(e.sourceRefs ?? [e.ref]));
        }
        return out;
      };
      const getM = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        return e ? normalizeMoney(e, tbl.moneyScale) : undefined;
      };
      const getU = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        return e ? normalizeUnit(e) : undefined;
      };
      const getP = (k: FieldKey, expPct?: number): number | undefined => {
        const e = f.get(k);
        return e ? normalizePct(e, k, tbl.rowPctUsesPoints.get(k) ?? false, expPct) : undefined;
      };

      for (const fe of pb.formulaErrors) {
        pushCheck({
          kind: "HIMP_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Formula Error in ${fe.label}`,
          detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluated to ${fe.raw}.`,
          refs: [fe.ref],
        });
      }

      const areaUnit: "sf" | "sqm" =
        f.get("SELLING_SQFT")?.isSqm ||
        f.get("END_SQFT")?.isSqm ||
        f.get("BEG_SQFT")?.isSqm ||
        f.get("SALES_PER_SQFT")?.isSqm ||
        /\b(?:sqm|sq\.?\s*m\.?|square\s+met(?:re|er)s?)\b|m²/i.test(tbl.bannerText)
          ? "sqm"
          : "sf";
      const pushPerCheck = (chk: Omit<HomeImpAuditCheck, "id" | "currency" | "areaUnit">) => {
        pushCheck({ areaUnit, ...chk });
      };
      if (pb.ann === 0) {
        warnings.push(`${tbl.sheetName} (${pb.period}): Unquantified YTD period has unknown elapsed months; skipping annualization-dependent Sales/SqFt, Turns, ROIC & Leverage proofs.`);
      }

      const proSales = getM("PRO_SALES");
      const diySales = getM("DIY_SALES");
      const servicesInstallSales = getM("SERVICES_INSTALL_SALES");
      const totalNetSales = getM("TOTAL_NET_SALES");
      const onlineSales = getM("ONLINE_SALES");

      const customerTransactions = getU("CUSTOMER_TXNS");
      const avgTicket = getU("AVG_TICKET");

      const begStores = getU("BEG_STORES");
      const storesOpened = getU("STORES_OPENED");
      const storesClosed = getU("STORES_CLOSED");
      const endStores = getU("END_STORES");

      const begSellingSqFt = getU("BEG_SQFT");
      const sellingSqFtAdded = getU("SQFT_ADDED");
      const sellingSqFtClosed = getU("SQFT_CLOSED");
      const endSellingSqFt = getU("END_SQFT");
      const sellingSqFt = getU("SELLING_SQFT") ?? endSellingSqFt;
      const salesPerSqFt = getU("SALES_PER_SQFT");
      const salesPerStore = getM("SALES_PER_STORE");

      const cogs = getM("COGS");
      const grossProfit = getM("GROSS_PROFIT");
      const sgaExpense = getM("SGA_EXPENSE");
      const depreciationAmort = getM("DA");
      const operatingIncome = getM("OP_INCOME");
      const ebitdaAdjustments = getM("EBITDA_ADJ");
      const adjEbitda = getM("ADJ_EBITDA");

      const merchandiseInventory = getM("INVENTORY");
      const inventoryTurns = getU("INV_TURNS");
      const accountsReceivable = getM("AR");
      const accountsPayable = getM("AP");
      const netWorkingCapital = getM("NWC");
      const dsoDays = getU("DSO_DAYS");
      const dioDays = getU("DIO_DAYS");
      const dpoDays = getU("DPO_DAYS");
      const cccDays = getU("CCC_DAYS");

      const operatingCashFlow = getM("CFO");
      const capex = getM("CAPEX");
      const freeCashFlow = getM("FCF");
      const nopat = getM("NOPAT");
      const investedCapital = getM("INVESTED_CAPITAL");
      const totalDebt = getM("TOTAL_DEBT");
      const cashAndEquivalents = getM("CASH");
      const netDebt = getM("NET_DEBT");
      const netDebtToEbitda = getU("NET_DEBT_EBITDA");

      // Strict non-negative physical/retail domain guards with explicit units (closures may be reported negative e.g. (2) or positive 2!)
      const nonNegPairs: Array<[FieldKey, string, number | undefined, HomeImpAuditCheck["unit"]]> = [
        ["TOTAL_NET_SALES", "Total Net Sales", totalNetSales, "MONEY"],
        ["PRO_SALES", "Pro Contractor Sales", proSales, "MONEY"],
        ["DIY_SALES", "DIY Sales", diySales, "MONEY"],
        ["ONLINE_SALES", "Online Sales", onlineSales, "MONEY"],
        ["CUSTOMER_TXNS", "Customer Transactions", customerTransactions, "COUNT"],
        ["AVG_TICKET", "Average Ticket", avgTicket, "PER_UNIT"],
        ["BEG_STORES", "Beginning Store Count", begStores, "COUNT"],
        ["STORES_OPENED", "Stores Opened", storesOpened, "COUNT"],
        ["END_STORES", "Ending Store Count", endStores, "COUNT"],
        ["BEG_SQFT", "Beginning Selling SqFt", begSellingSqFt, "SQFT"],
        ["SQFT_ADDED", "Selling SqFt Added", sellingSqFtAdded, "SQFT"],
        ["END_SQFT", "Ending Selling SqFt", endSellingSqFt, "SQFT"],
        ["SELLING_SQFT", "Retail Selling SqFt", sellingSqFt, "SQFT"],
        ["SALES_PER_SQFT", "Sales per Retail Area", salesPerSqFt, "PER_UNIT"],
        ["SALES_PER_STORE", "Sales per Store", salesPerStore, "MONEY"],
        ["INVENTORY", "Merchandise Inventory", merchandiseInventory, "MONEY"],
        ["INV_TURNS", "Inventory Turnover", inventoryTurns, "RATIO"],
        ["AR", "Accounts Receivable", accountsReceivable, "MONEY"],
        ["DSO_DAYS", "Days Sales Outstanding (DSO)", dsoDays, "DAYS"],
        ["DIO_DAYS", "Days Inventory Outstanding (DIO)", dioDays, "DAYS"],
        ["CASH", "Cash & Cash Equivalents", cashAndEquivalents, "MONEY"],
        ["TOTAL_DEBT", "Total Debt", totalDebt, "MONEY"],
      ];
      for (const [k, nm, v, unit] of nonNegPairs) {
        if (v !== undefined && v < 0) {
          pushPerCheck({
            kind: "HIMP_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Negative ${nm}`,
            detail: `${nm} cannot be negative (reported ${fmtNum(v, 2)}).`,
            expectedValue: 0,
            actualValue: v,
            variance: v,
            unit,
            refs: refsOf(k),
          });
        }
      }

      // Disambiguate percentages
      const expProMix = proSales !== undefined && totalNetSales && totalNetSales > 0 ? (proSales / totalNetSales) * 100 : undefined;
      const proMixPct = getP("PRO_MIX_PCT", expProMix);
      const expOnlinePen = onlineSales !== undefined && totalNetSales && totalNetSales > 0 ? (onlineSales / totalNetSales) * 100 : undefined;
      const onlinePenetrationPct = getP("ONLINE_PENETRATION_PCT", expOnlinePen);
      const bigTicketMixPct = getP("BIG_TICKET_MIX_PCT");

      const compTxnPct = getP("COMP_TXN_PCT");
      const compTicketPct = getP("COMP_TICKET_PCT");
      const expCompSales =
        compTxnPct !== undefined && compTicketPct !== undefined
          ? ((1 + compTxnPct / 100) * (1 + compTicketPct / 100) - 1) * 100
          : undefined;
      const compSalesPct = getP("COMP_SALES_PCT", expCompSales);

      const expGmPct = grossProfit !== undefined && totalNetSales && totalNetSales > 0 ? (grossProfit / totalNetSales) * 100 : undefined;
      const grossMarginPct = getP("GROSS_MARGIN_PCT", expGmPct);
      const expSgaPct = sgaExpense !== undefined && totalNetSales && totalNetSales > 0 ? (Math.abs(sgaExpense) / totalNetSales) * 100 : undefined;
      const sgaPctOfSales = getP("SGA_PCT", expSgaPct);
      const expOpMargin = operatingIncome !== undefined && totalNetSales && totalNetSales > 0 ? (operatingIncome / totalNetSales) * 100 : undefined;
      const operatingMarginPct = getP("OP_MARGIN_PCT", expOpMargin);
      const expEbitdaMargin = adjEbitda !== undefined && totalNetSales && totalNetSales > 0 ? (adjEbitda / totalNetSales) * 100 : undefined;
      const adjEbitdaMarginPct = getP("ADJ_EBITDA_MARGIN_PCT", expEbitdaMargin);
      const expFcfConv = freeCashFlow !== undefined && adjEbitda && adjEbitda > 0 ? (freeCashFlow / adjEbitda) * 100 : undefined;
      const fcfConversionPct = getP("FCF_CONV_PCT", expFcfConv);

      const prevPeriod = periodSchedulesForTable.find((p) => p.seriesKey === pb.seriesKey && p.seqStep === pb.seqStep - 1);
      const avgIc = investedCapital !== undefined && prevPeriod?.sched.investedCapital !== undefined ? (prevPeriod.sched.investedCapital + investedCapital) / 2 : undefined;
      const expRoicEnd = pb.ann > 0 && nopat !== undefined && investedCapital && investedCapital > 0 ? ((nopat * pb.ann) / investedCapital) * 100 : undefined;
      const expRoicAvg = pb.ann > 0 && nopat !== undefined && avgIc && avgIc > 0 ? ((nopat * pb.ann) / avgIc) * 100 : undefined;
      const roicPct = getP("ROIC_PCT", expRoicEnd ?? expRoicAvg);

      // Percentage range domain guards ([0, 100] shares; Gross Margin <= 100%; Comps >= -100%)
      const boundedSharePairs: Array<[FieldKey, string, number | undefined]> = [
        ["PRO_MIX_PCT", "Pro Sales Mix %", proMixPct],
        ["ONLINE_PENETRATION_PCT", "Online Penetration %", onlinePenetrationPct],
        ["BIG_TICKET_MIX_PCT", "Big-Ticket Mix %", bigTicketMixPct],
      ];
      for (const [k, nm, v] of boundedSharePairs) {
        if (v !== undefined && (v < 0 || v > 100)) {
          pushPerCheck({
            kind: "HIMP_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Out-of-Range ${nm}`,
            detail: `${nm} must lie in [0%, 100%] (reported ${fmtNum(v, 2)}%).`,
            expectedValue: v < 0 ? 0 : 100,
            actualValue: v,
            variance: v - (v < 0 ? 0 : 100),
            unit: "PCT",
            refs: refsOf(k),
          });
        }
      }
      if (grossMarginPct !== undefined && grossMarginPct > 100) {
        pushPerCheck({
          kind: "HIMP_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Gross Margin > 100%`,
          detail: `Gross Margin cannot exceed 100% (reported ${fmtNum(grossMarginPct, 2)}%).`,
          expectedValue: 100,
          actualValue: grossMarginPct,
          variance: grossMarginPct - 100,
          unit: "PCT",
          refs: refsOf("GROSS_MARGIN_PCT"),
        });
      }
      const compFloorPairs: Array<[FieldKey, string, number | undefined]> = [
        ["COMP_SALES_PCT", "Comparable Store Sales %", compSalesPct],
        ["COMP_TXN_PCT", "Comparable Store Transactions %", compTxnPct],
        ["COMP_TICKET_PCT", "Comparable Average Ticket %", compTicketPct],
      ];
      for (const [k, nm, v] of compFloorPairs) {
        if (v !== undefined && v < -100) {
          pushPerCheck({
            kind: "HIMP_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Impossible ${nm} < -100%`,
            detail: `${nm} cannot be below -100% (reported ${fmtNum(v, 2)}%).`,
            expectedValue: -100,
            actualValue: v,
            variance: v + 100,
            unit: "PCT",
            refs: refsOf(k),
          });
        }
      }

      // 1. HIMP_REV_MIX_PROOF (require >= 2 DISTINCT channel buckets so 2 Pro sub-lines without DIY never false-fail!)
      const revKeys: FieldKey[] = ["PRO_SALES", "DIY_SALES", "SERVICES_INSTALL_SALES"];
      const distinctRevBuckets = revKeys.filter((k) => f.has(k)).length;
      if (totalNetSales !== undefined && distinctRevBuckets >= 2) {
        const expRev = (proSales ?? 0) + (diySales ?? 0) + (servicesInstallSales ?? 0);
        const diff = totalNetSales - expRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalNetSales), Math.abs(expRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HIMP_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Pro / DIY Sales Channel Mix Cross-Foot`,
          detail: ok
            ? `Channel sales sum to ${formatHomeImpMoney(expRev, ccy)}, matching Total Net Sales ${formatHomeImpMoney(totalNetSales, ccy)}.`
            : `Channel sales sum to ${formatHomeImpMoney(expRev, ccy)} vs Total Net Sales ${formatHomeImpMoney(totalNetSales, ccy)} (variance ${formatHomeImpMoney(diff, ccy)}).`,
          expectedValue: expRev,
          actualValue: totalNetSales,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("PRO_SALES", "DIY_SALES", "SERVICES_INSTALL_SALES", "TOTAL_NET_SALES"),
        });
      }
      if (proSales !== undefined && totalNetSales && totalNetSales > 0 && proMixPct !== undefined) {
        const expPm = (proSales / totalNetSales) * 100;
        const diff = proMixPct - expPm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HIMP_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Pro-Contractor Sales Mix % Proof`,
          detail: ok
            ? `Pro Sales Mix ${fmtNum(proMixPct, 1)}% ties to Pro Sales ÷ Total Net Sales (${fmtNum(expPm, 1)}%).`
            : `Reported Pro Mix ${fmtNum(proMixPct, 1)}% differs from implied ${fmtNum(expPm, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expPm,
          actualValue: proMixPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("PRO_SALES", "TOTAL_NET_SALES", "PRO_MIX_PCT"),
        });
      }

      // 2. HIMP_COMP_DECOMP_PROOF: Comp Sales Multiplicative Decomposition + Transactions × Avg Ticket = Total Net Sales
      if (expCompSales !== undefined && compSalesPct !== undefined) {
        const diff = compSalesPct - expCompSales;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HIMP_COMP_DECOMP_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Comparable Store Sales Decomposition (Txn × Ticket)`,
          detail: ok
            ? `Comp Sales ${fmtNum(compSalesPct, 2)}% ties to (1 + ${fmtNum(compTxnPct!, 2)}%) × (1 + ${fmtNum(compTicketPct!, 2)}%) − 1 = ${fmtNum(expCompSales, 2)}%.`
            : `Reported Comp Sales ${fmtNum(compSalesPct, 2)}% differs from implied ${fmtNum(expCompSales, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expCompSales,
          actualValue: compSalesPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("COMP_TXN_PCT", "COMP_TICKET_PCT", "COMP_SALES_PCT"),
        });
      }
      if (customerTransactions !== undefined && customerTransactions > 0 && avgTicket !== undefined && totalNetSales !== undefined) {
        const expTxnSales = customerTransactions * avgTicket;
        const diff = totalNetSales - expTxnSales;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalNetSales), Math.abs(expTxnSales)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HIMP_COMP_DECOMP_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Customer Transactions × Average Ticket = Total Net Sales`,
          detail: ok
            ? `${fmtNum(customerTransactions / 1e6, 1)}M txns × ${sym}${fmtNum(avgTicket, 2)} = ${formatHomeImpMoney(expTxnSales, ccy)}, tying Total Net Sales.`
            : `Transactions × Avg Ticket (${formatHomeImpMoney(expTxnSales, ccy)}) differs from Total Net Sales (${formatHomeImpMoney(totalNetSales, ccy)}, variance ${formatHomeImpMoney(diff, ccy)}).`,
          expectedValue: expTxnSales,
          actualValue: totalNetSales,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CUSTOMER_TXNS", "AVG_TICKET", "TOTAL_NET_SALES"),
        });
      }

      // 3. HIMP_ONLINE_MIX_PROOF
      if (onlineSales !== undefined && totalNetSales && totalNetSales > 0 && onlinePenetrationPct !== undefined) {
        const expOnl = (onlineSales / totalNetSales) * 100;
        const diff = onlinePenetrationPct - expOnl;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HIMP_ONLINE_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Online / Digital Sales Penetration % Proof`,
          detail: ok
            ? `Online Penetration ${fmtNum(onlinePenetrationPct, 1)}% matches Online Sales ÷ Total Net Sales (${fmtNum(expOnl, 1)}%).`
            : `Reported Online Penetration ${fmtNum(onlinePenetrationPct, 1)}% differs from implied ${fmtNum(expOnl, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expOnl,
          actualValue: onlinePenetrationPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ONLINE_SALES", "TOTAL_NET_SALES", "ONLINE_PENETRATION_PCT"),
        });
      }

      // 4. HIMP_SALES_SQFT_PROOF (check both average (Beg+End)/2 and ending/single selling area!)
      const avgSqFt = begSellingSqFt !== undefined && endSellingSqFt !== undefined ? (begSellingSqFt + endSellingSqFt) / 2 : sellingSqFt;
      if (pb.ann > 0 && totalNetSales !== undefined && sellingSqFt && sellingSqFt > 0 && salesPerSqFt !== undefined) {
        const expSpsfEnd = (totalNetSales * pb.ann) / sellingSqFt;
        const expSpsfAvg = avgSqFt && avgSqFt > 0 ? (totalNetSales * pb.ann) / avgSqFt : expSpsfEnd;
        const bestSpsf = Math.abs(salesPerSqFt - expSpsfAvg) <= Math.abs(salesPerSqFt - expSpsfEnd) ? expSpsfAvg : expSpsfEnd;
        const diff = salesPerSqFt - bestSpsf;
        const ok = Math.abs(diff) <= perUnitTol(Math.max(salesPerSqFt, bestSpsf));
        pushPerCheck({
          kind: "HIMP_SALES_SQFT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Annualized Sales per Retail ${areaUnit.toUpperCase()} Proof`,
          detail: ok
            ? `Sales/${areaUnit} ${sym}${fmtNum(salesPerSqFt, 2)} ties to Annualized Net Sales ÷ Selling Area (${sym}${fmtNum(bestSpsf, 2)}).`
            : `Reported Sales/${areaUnit} ${sym}${fmtNum(salesPerSqFt, 2)} differs from implied ${sym}${fmtNum(bestSpsf, 2)} (variance ${sym}${fmtNum(diff, 2)}).`,
          expectedValue: bestSpsf,
          actualValue: salesPerSqFt,
          variance: diff,
          unit: "PER_UNIT",
          refs: refsOf("TOTAL_NET_SALES", "BEG_SQFT", "SELLING_SQFT", "END_SQFT", "SALES_PER_SQFT"),
        });
      }
      const avgStores = begStores !== undefined && endStores !== undefined ? (begStores + endStores) / 2 : endStores;
      if (pb.ann > 0 && totalNetSales !== undefined && avgStores && avgStores > 0 && salesPerStore !== undefined) {
        const expSpStAvg = (totalNetSales * pb.ann) / avgStores;
        const expSpStEnd = endStores && endStores > 0 ? (totalNetSales * pb.ann) / endStores : expSpStAvg;
        const bestExp = Math.abs(salesPerStore - expSpStAvg) <= Math.abs(salesPerStore - expSpStEnd) ? expSpStAvg : expSpStEnd;
        const diff = salesPerStore - bestExp;
        const tol = salesPerStoreTol(Math.max(Math.abs(salesPerStore), Math.abs(bestExp)));
        const ok = Math.abs(diff) <= tol;
        pushPerCheck({
          kind: "HIMP_SALES_SQFT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Annualized Sales per Store Proof`,
          detail: ok
            ? `Sales/Store ${formatHomeImpMoney(salesPerStore, ccy)} ties to Annualized Net Sales ÷ Store Count (${formatHomeImpMoney(bestExp, ccy)}).`
            : `Reported Sales/Store ${formatHomeImpMoney(salesPerStore, ccy)} differs from implied ${formatHomeImpMoney(bestExp, ccy)} (variance ${formatHomeImpMoney(diff, ccy)}).`,
          expectedValue: bestExp,
          actualValue: salesPerStore,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_NET_SALES", "BEG_STORES", "END_STORES", "SALES_PER_STORE"),
        });
      }

      // 5. HIMP_STORE_ROLLFORWARD_PROOF
      if (begStores !== undefined && endStores !== undefined && (storesOpened !== undefined || storesClosed !== undefined)) {
        const expEndSt = begStores + (storesOpened ?? 0) - Math.abs(storesClosed ?? 0);
        const diff = endStores - expEndSt;
        const ok = Math.abs(diff) <= storeCountTol();
        pushPerCheck({
          kind: "HIMP_STORE_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Retail Store Count Rollforward`,
          detail: ok
            ? `Beginning (${fmtNum(begStores, 0)}) + Opened (${fmtNum(storesOpened ?? 0, 0)}) − Closed (${fmtNum(Math.abs(storesClosed ?? 0), 0)}) = Ending (${fmtNum(endStores, 0)}).`
            : `Implied Ending Stores (${fmtNum(expEndSt, 0)}) differs from reported (${fmtNum(endStores, 0)}) by ${fmtNum(diff, 1)}.`,
          expectedValue: expEndSt,
          actualValue: endStores,
          variance: diff,
          unit: "COUNT",
          refs: refsOf("BEG_STORES", "STORES_OPENED", "STORES_CLOSED", "END_STORES"),
        });
      }

      // 7. HIMP_SQFT_ROLLFORWARD_PROOF
      if (begSellingSqFt !== undefined && endSellingSqFt !== undefined && (sellingSqFtAdded !== undefined || sellingSqFtClosed !== undefined)) {
        const expEndSq = begSellingSqFt + (sellingSqFtAdded ?? 0) - Math.abs(sellingSqFtClosed ?? 0);
        const diff = endSellingSqFt - expEndSq;
        const ok = Math.abs(diff) <= sqftTol(Math.max(endSellingSqFt, expEndSq));
        pushPerCheck({
          kind: "HIMP_SQFT_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Retail Selling Square Footage Rollforward`,
          detail: ok
            ? `Beginning (${fmtNum(begSellingSqFt / 1e6, 2)}M ${areaUnit}) + Added (${fmtNum((sellingSqFtAdded ?? 0) / 1e6, 2)}M) − Closed (${fmtNum(Math.abs(sellingSqFtClosed ?? 0) / 1e6, 2)}M) = Ending (${fmtNum(endSellingSqFt / 1e6, 2)}M ${areaUnit}).`
            : `Implied Ending Selling Area (${fmtNum(expEndSq / 1e6, 2)}M ${areaUnit}) differs from reported (${fmtNum(endSellingSqFt / 1e6, 2)}M ${areaUnit}).`,
          expectedValue: expEndSq,
          actualValue: endSellingSqFt,
          variance: diff,
          unit: "SQFT",
          refs: refsOf("BEG_SQFT", "SQFT_ADDED", "SQFT_CLOSED", "END_SQFT"),
        });
      }

      // 9. HIMP_GROSS_MARGIN_PROOF
      if (totalNetSales !== undefined && cogs !== undefined && grossProfit !== undefined) {
        const expGp = totalNetSales - Math.abs(cogs);
        const diff = grossProfit - expGp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(grossProfit), Math.abs(expGp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HIMP_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Profit Cross-Foot`,
          detail: ok
            ? `Gross Profit ${formatHomeImpMoney(grossProfit, ccy)} ties to Total Net Sales − Cost of Merchandise Sold (${formatHomeImpMoney(expGp, ccy)}).`
            : `Reported Gross Profit ${formatHomeImpMoney(grossProfit, ccy)} differs from implied ${formatHomeImpMoney(expGp, ccy)} (variance ${formatHomeImpMoney(diff, ccy)}).`,
          expectedValue: expGp,
          actualValue: grossProfit,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_NET_SALES", "COGS", "GROSS_PROFIT"),
        });
      }
      if (grossProfit !== undefined && totalNetSales && totalNetSales > 0 && grossMarginPct !== undefined) {
        const expGm = (grossProfit / totalNetSales) * 100;
        const diff = grossMarginPct - expGm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HIMP_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Margin % Proof`,
          detail: ok
            ? `Gross Margin ${fmtNum(grossMarginPct, 2)}% matches Gross Profit ÷ Net Sales (${fmtNum(expGm, 2)}%).`
            : `Reported Gross Margin ${fmtNum(grossMarginPct, 2)}% differs from implied ${fmtNum(expGm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expGm,
          actualValue: grossMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("GROSS_PROFIT", "TOTAL_NET_SALES", "GROSS_MARGIN_PCT"),
        });
      }

      // 10. HIMP_OPEX_EBIT_PROOF
      if (grossProfit !== undefined && sgaExpense !== undefined && operatingIncome !== undefined) {
        const expEbitWithDa = grossProfit - Math.abs(sgaExpense) - Math.abs(depreciationAmort ?? 0);
        const expEbitNoDa = grossProfit - Math.abs(sgaExpense);
        const bestExp =
          depreciationAmort !== undefined && Math.abs(operatingIncome - expEbitWithDa) <= Math.abs(operatingIncome - expEbitNoDa)
            ? expEbitWithDa
            : expEbitNoDa;
        const diff = operatingIncome - bestExp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(operatingIncome), Math.abs(bestExp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HIMP_OPEX_EBIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Operating Income (EBIT) Bridge`,
          detail: ok
            ? `Operating Income ${formatHomeImpMoney(operatingIncome, ccy)} ties to Gross Profit − SG&A${bestExp === expEbitWithDa && depreciationAmort ? " − D&A" : ""} (${formatHomeImpMoney(bestExp, ccy)}).`
            : `Reported Operating Income ${formatHomeImpMoney(operatingIncome, ccy)} differs from bridge ${formatHomeImpMoney(bestExp, ccy)} (variance ${formatHomeImpMoney(diff, ccy)}).`,
          expectedValue: bestExp,
          actualValue: operatingIncome,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("GROSS_PROFIT", "SGA_EXPENSE", "DA", "OP_INCOME"),
        });
      }
      if (sgaExpense !== undefined && totalNetSales && totalNetSales > 0 && sgaPctOfSales !== undefined) {
        const expSp = (Math.abs(sgaExpense) / totalNetSales) * 100;
        const diff = sgaPctOfSales - expSp;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HIMP_OPEX_EBIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: SG&A % of Net Sales Proof`,
          detail: ok
            ? `SG&A % of Sales ${fmtNum(sgaPctOfSales, 2)}% matches SG&A ÷ Net Sales (${fmtNum(expSp, 2)}%).`
            : `Reported SG&A % ${fmtNum(sgaPctOfSales, 2)}% differs from implied ${fmtNum(expSp, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expSp,
          actualValue: sgaPctOfSales,
          variance: diff,
          unit: "PCT",
          refs: refsOf("SGA_EXPENSE", "TOTAL_NET_SALES", "SGA_PCT"),
        });
      }
      if (operatingIncome !== undefined && totalNetSales && totalNetSales > 0 && operatingMarginPct !== undefined) {
        const expOm = (operatingIncome / totalNetSales) * 100;
        const diff = operatingMarginPct - expOm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HIMP_OPEX_EBIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Operating (EBIT) Margin % Proof`,
          detail: ok
            ? `Operating Margin ${fmtNum(operatingMarginPct, 2)}% matches EBIT ÷ Net Sales (${fmtNum(expOm, 2)}%).`
            : `Reported Operating Margin ${fmtNum(operatingMarginPct, 2)}% differs from implied ${fmtNum(expOm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expOm,
          actualValue: operatingMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("OP_INCOME", "TOTAL_NET_SALES", "OP_MARGIN_PCT"),
        });
      }

      // 11. HIMP_EBITDA_BRIDGE_PROOF
      if (operatingIncome !== undefined && adjEbitda !== undefined && (depreciationAmort !== undefined || ebitdaAdjustments !== undefined)) {
        const expEb = operatingIncome + Math.abs(depreciationAmort ?? 0) + (ebitdaAdjustments ?? 0);
        const diff = adjEbitda - expEb;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(adjEbitda), Math.abs(expEb)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HIMP_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Bridge (EBIT + D&A + Adj)`,
          detail: ok
            ? `Adjusted EBITDA ${formatHomeImpMoney(adjEbitda, ccy)} ties to EBIT + D&A${ebitdaAdjustments ? " + Adj" : ""} (${formatHomeImpMoney(expEb, ccy)}).`
            : `Reported Adjusted EBITDA ${formatHomeImpMoney(adjEbitda, ccy)} differs from bridge ${formatHomeImpMoney(expEb, ccy)} (variance ${formatHomeImpMoney(diff, ccy)}).`,
          expectedValue: expEb,
          actualValue: adjEbitda,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("OP_INCOME", "DA", "EBITDA_ADJ", "ADJ_EBITDA"),
        });
      }
      if (adjEbitda !== undefined && totalNetSales && totalNetSales > 0 && adjEbitdaMarginPct !== undefined) {
        const expEm = (adjEbitda / totalNetSales) * 100;
        const diff = adjEbitdaMarginPct - expEm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HIMP_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Margin % Proof`,
          detail: ok
            ? `Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% matches Adj. EBITDA ÷ Net Sales (${fmtNum(expEm, 2)}%).`
            : `Reported Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% differs from implied ${fmtNum(expEm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expEm,
          actualValue: adjEbitdaMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA", "TOTAL_NET_SALES", "ADJ_EBITDA_MARGIN_PCT"),
        });
      }

      // 12. HIMP_INVENTORY_TURNS_PROOF
      const avgInv = merchandiseInventory !== undefined && prevPeriod?.sched.merchandiseInventory !== undefined ? (prevPeriod.sched.merchandiseInventory + merchandiseInventory) / 2 : undefined;
      if (pb.ann > 0 && cogs !== undefined && merchandiseInventory && merchandiseInventory > 0 && inventoryTurns !== undefined) {
        const expTurnsEnd = (Math.abs(cogs) * pb.ann) / merchandiseInventory;
        const expTurnsAvg = avgInv && avgInv > 0 ? (Math.abs(cogs) * pb.ann) / avgInv : undefined;
        const chosenExp = expTurnsAvg !== undefined && Math.abs(inventoryTurns - expTurnsAvg) < Math.abs(inventoryTurns - expTurnsEnd) ? expTurnsAvg : expTurnsEnd;
        const diff = inventoryTurns - chosenExp;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "HIMP_INVENTORY_TURNS_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Merchandise Inventory Turnover (×) Proof`,
          detail: ok
            ? `Inventory Turnover ${fmtNum(inventoryTurns, 2)}× ties to Annualized COGS ÷ Merchandise Inventory (${fmtNum(chosenExp, 2)}×).`
            : `Reported Inventory Turnover ${fmtNum(inventoryTurns, 2)}× differs from implied ${fmtNum(chosenExp, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: chosenExp,
          actualValue: inventoryTurns,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("COGS", "INVENTORY", "INV_TURNS"),
        });
      }
      if (inventoryTurns && inventoryTurns > 0 && dioDays !== undefined) {
        const expDio = 365 / inventoryTurns;
        const diff = dioDays - expDio;
        const ok = Math.abs(diff) <= daysTol();
        pushCheck({
          kind: "HIMP_INVENTORY_TURNS_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Days Inventory Outstanding (DIO = 365 ÷ Turns) Proof`,
          detail: ok
            ? `DIO ${fmtNum(dioDays, 1)} days ties to 365 ÷ Inventory Turns (${fmtNum(expDio, 1)} days).`
            : `Reported DIO ${fmtNum(dioDays, 1)} days differs from implied ${fmtNum(expDio, 1)} days (variance ${fmtNum(diff, 1)} days).`,
          expectedValue: expDio,
          actualValue: dioDays,
          variance: diff,
          unit: "DAYS",
          refs: refsOf("INV_TURNS", "DIO_DAYS"),
        });
      }

      // 13. HIMP_CCC_NWC_PROOF (normalize DPO via Math.abs consistent with Math.abs(AP)!)
      if (dsoDays !== undefined && dioDays !== undefined && dpoDays !== undefined && cccDays !== undefined) {
        const absDpo = Math.abs(dpoDays);
        const expCcc = dsoDays + dioDays - absDpo;
        const diff = cccDays - expCcc;
        const ok = Math.abs(diff) <= daysTol();
        pushCheck({
          kind: "HIMP_CCC_NWC_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Cash Conversion Cycle (DSO + DIO − DPO) Proof`,
          detail: ok
            ? `Cash Conversion Cycle ${fmtNum(cccDays, 1)} days ties to DSO (${fmtNum(dsoDays, 1)}) + DIO (${fmtNum(dioDays, 1)}) − DPO (${fmtNum(absDpo, 1)}) = ${fmtNum(expCcc, 1)} days.`
            : `Reported CCC ${fmtNum(cccDays, 1)} days differs from implied ${fmtNum(expCcc, 1)} days (variance ${fmtNum(diff, 1)} days).`,
          expectedValue: expCcc,
          actualValue: cccDays,
          variance: diff,
          unit: "DAYS",
          refs: refsOf("DSO_DAYS", "DIO_DAYS", "DPO_DAYS", "CCC_DAYS"),
        });
      }
      if (accountsReceivable !== undefined && merchandiseInventory !== undefined && accountsPayable !== undefined && netWorkingCapital !== undefined) {
        const expNwc = accountsReceivable + merchandiseInventory - Math.abs(accountsPayable);
        const diff = netWorkingCapital - expNwc;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netWorkingCapital), Math.abs(expNwc)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HIMP_CCC_NWC_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Working Capital (AR + Inventory − AP) Cross-Foot`,
          detail: ok
            ? `Net Working Capital ${formatHomeImpMoney(netWorkingCapital, ccy)} ties to AR + Inventory − AP (${formatHomeImpMoney(expNwc, ccy)}).`
            : `Reported NWC ${formatHomeImpMoney(netWorkingCapital, ccy)} differs from AR + Inv − AP (${formatHomeImpMoney(expNwc, ccy)}, variance ${formatHomeImpMoney(diff, ccy)}).`,
          expectedValue: expNwc,
          actualValue: netWorkingCapital,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("AR", "INVENTORY", "AP", "NWC"),
        });
      }

      // 14. HIMP_FCF_ROIC_PROOF
      if (operatingCashFlow !== undefined && capex !== undefined && freeCashFlow !== undefined) {
        const expFcf = operatingCashFlow - Math.abs(capex);
        const diff = freeCashFlow - expFcf;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(freeCashFlow), Math.abs(expFcf)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HIMP_FCF_ROIC_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Free Cash Flow (CFO − CapEx) Bridge`,
          detail: ok
            ? `Free Cash Flow ${formatHomeImpMoney(freeCashFlow, ccy)} ties to CFO − CapEx (${formatHomeImpMoney(expFcf, ccy)}).`
            : `Reported FCF ${formatHomeImpMoney(freeCashFlow, ccy)} differs from CFO − CapEx (${formatHomeImpMoney(expFcf, ccy)}, variance ${formatHomeImpMoney(diff, ccy)}).`,
          expectedValue: expFcf,
          actualValue: freeCashFlow,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CFO", "CAPEX", "FCF"),
        });
      }
      if (freeCashFlow !== undefined && adjEbitda && adjEbitda > 0 && fcfConversionPct !== undefined) {
        const expFc = (freeCashFlow / adjEbitda) * 100;
        const diff = fcfConversionPct - expFc;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HIMP_FCF_ROIC_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: FCF / Adj. EBITDA Conversion % Proof`,
          detail: ok
            ? `FCF Conversion ${fmtNum(fcfConversionPct, 1)}% matches FCF ÷ Adj. EBITDA (${fmtNum(expFc, 1)}%).`
            : `Reported FCF Conversion ${fmtNum(fcfConversionPct, 1)}% differs from implied ${fmtNum(expFc, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expFc,
          actualValue: fcfConversionPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("FCF", "ADJ_EBITDA", "FCF_CONV_PCT"),
        });
      }
      if (pb.ann > 0 && nopat !== undefined && roicPct !== undefined && (expRoicEnd !== undefined || expRoicAvg !== undefined)) {
        const chosenRoic =
          expRoicEnd !== undefined && expRoicAvg !== undefined
            ? Math.abs(roicPct - expRoicAvg) < Math.abs(roicPct - expRoicEnd)
              ? expRoicAvg
              : expRoicEnd
            : (expRoicEnd ?? expRoicAvg!);
        const diff = roicPct - chosenRoic;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "HIMP_FCF_ROIC_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Return on Invested Capital (ROIC %) Proof`,
          detail: ok
            ? `ROIC ${fmtNum(roicPct, 1)}% ties to Annualized NOPAT ÷ Invested Capital (${fmtNum(chosenRoic, 1)}%).`
            : `Reported ROIC ${fmtNum(roicPct, 1)}% differs from implied ${fmtNum(chosenRoic, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: chosenRoic,
          actualValue: roicPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("NOPAT", "INVESTED_CAPITAL", "ROIC_PCT"),
        });
      }

      // 15. HIMP_NET_DEBT_PROOF
      if (totalDebt !== undefined && cashAndEquivalents !== undefined && netDebt !== undefined) {
        const expNd = totalDebt - cashAndEquivalents;
        const diff = netDebt - expNd;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netDebt), Math.abs(expNd)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "HIMP_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt Cross-Foot`,
          detail: ok
            ? `Net Debt ${formatHomeImpMoney(netDebt, ccy)} ties to Total Debt − Cash (${formatHomeImpMoney(expNd, ccy)}).`
            : `Reported Net Debt ${formatHomeImpMoney(netDebt, ccy)} differs from Total Debt − Cash (${formatHomeImpMoney(expNd, ccy)}, variance ${formatHomeImpMoney(diff, ccy)}).`,
          expectedValue: expNd,
          actualValue: netDebt,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_DEBT", "CASH", "NET_DEBT"),
        });
      }

      // 16. HIMP_LEVERAGE_PROOF
      const effNetDebt = netDebt ?? (totalDebt !== undefined && cashAndEquivalents !== undefined ? totalDebt - cashAndEquivalents : undefined);
      if (pb.ann > 0 && effNetDebt !== undefined && adjEbitda && adjEbitda > 0 && netDebtToEbitda !== undefined) {
        const expLev = effNetDebt / (adjEbitda * pb.ann);
        const diff = netDebtToEbitda - expLev;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "HIMP_LEVERAGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt / Adjusted EBITDA Proof`,
          detail: ok
            ? `Net Leverage ${fmtNum(netDebtToEbitda, 2)}× ties to Net Debt ÷ Annualized Adj. EBITDA (${fmtNum(expLev, 2)}×).`
            : `Reported Net Leverage ${fmtNum(netDebtToEbitda, 2)}× differs from implied ${fmtNum(expLev, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expLev,
          actualValue: netDebtToEbitda,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("NET_DEBT", "TOTAL_DEBT", "CASH", "ADJ_EBITDA", "NET_DEBT_EBITDA"),
        });
      }

      // ── 5 Peer-Tiered AMBER Watches ──
      const effComp = compSalesPct ?? expCompSales;
      if (effComp !== undefined && effComp < -2.0) {
        pushCheck({
          kind: "HIMP_WATCH_COMP_SALES",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Negative Comparable Store Sales Watch (${fmtNum(effComp, 2)}% < -2.0%)`,
          detail: `Comparable Store Sales of ${fmtNum(effComp, 2)}% signals contraction in repair-and-remodel demand or lumber deflation pressure.`,
          expectedValue: -2.0,
          actualValue: effComp,
          variance: effComp - -2.0,
          unit: "PCT",
          refs: refsOf("COMP_SALES_PCT", "COMP_TXN_PCT", "COMP_TICKET_PCT"),
        });
      }

      const effGm = grossMarginPct ?? expGmPct;
      const gmFloor = tbl.subsector === "PRO_BUILDING_MATERIALS" ? 26 : 31;
      if (effGm !== undefined && effGm < gmFloor) {
        pushCheck({
          kind: "HIMP_WATCH_GROSS_MARGIN",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Compressed Gross Margin Watch (${fmtNum(effGm, 1)}% < ${gmFloor}%)`,
          detail: `Gross Margin of ${fmtNum(effGm, 1)}% sits below the ${gmFloor}% benchmark for ${formatHomeImpSubsectorLabel(tbl.subsector)} — monitor shrink, promotional mix & supply-chain costs.`,
          expectedValue: gmFloor,
          actualValue: effGm,
          variance: effGm - gmFloor,
          unit: "PCT",
          refs: refsOf("GROSS_MARGIN_PCT", "GROSS_PROFIT", "TOTAL_NET_SALES"),
        });
      }

      const effTurns = inventoryTurns ?? (pb.ann > 0 && cogs !== undefined && merchandiseInventory && merchandiseInventory > 0 ? (Math.abs(cogs) * pb.ann) / merchandiseInventory : undefined);
      const turnsFloor = tbl.subsector === "PRO_BUILDING_MATERIALS" ? 5.0 : 3.5;
      if (effTurns !== undefined && effTurns < turnsFloor) {
        pushCheck({
          kind: "HIMP_WATCH_INV_TURNS",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Slow Inventory Turnover Watch (${fmtNum(effTurns, 2)}× < ${fmtNum(turnsFloor, 1)}×)`,
          detail: `Inventory Turnover of ${fmtNum(effTurns, 2)}× sits below the ${fmtNum(turnsFloor, 1)}× floor for ${formatHomeImpSubsectorLabel(tbl.subsector)} — elevated working-capital lockup and markdown risk.`,
          expectedValue: turnsFloor,
          actualValue: effTurns,
          variance: effTurns - turnsFloor,
          unit: "RATIO",
          refs: refsOf("INV_TURNS", "INVENTORY", "COGS"),
        });
      }

      const effRoic = roicPct ?? expRoicEnd ?? expRoicAvg;
      if (effRoic !== undefined && effRoic < 15) {
        pushCheck({
          kind: "HIMP_WATCH_ROIC",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Sub-15% ROIC Capital Efficiency Watch (${fmtNum(effRoic, 1)}% < 15%)`,
          detail: `ROIC of ${fmtNum(effRoic, 1)}% trails the 15% institutional hardlines capital-return hurdle.`,
          expectedValue: 15,
          actualValue: effRoic,
          variance: effRoic - 15,
          unit: "PCT",
          refs: refsOf("ROIC_PCT", "NOPAT", "INVESTED_CAPITAL"),
        });
      }

      const effLev = netDebtToEbitda ?? (pb.ann > 0 && effNetDebt !== undefined && adjEbitda && adjEbitda > 0 ? effNetDebt / (adjEbitda * pb.ann) : undefined);
      const levCap = tbl.subsector === "HOME_IMP_WAREHOUSE_MAJOR" ? 3.0 : 3.5;
      if (adjEbitda !== undefined && adjEbitda <= 0 && effNetDebt !== undefined && effNetDebt > 0) {
        pushCheck({
          kind: "HIMP_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Distressed Leverage Watch (Non-Positive Adj. EBITDA)`,
          detail: `Net Debt (${formatHomeImpMoney(effNetDebt, ccy)}) against non-positive Adj. EBITDA (${formatHomeImpMoney(adjEbitda, ccy)}) flags severe leverage stress.`,
          expectedValue: 0,
          actualValue: adjEbitda,
          variance: adjEbitda,
          unit: "MONEY",
          refs: refsOf("NET_DEBT", "TOTAL_DEBT", "ADJ_EBITDA", "NET_DEBT_EBITDA"),
        });
      } else if (effLev !== undefined && effLev > levCap) {
        pushCheck({
          kind: "HIMP_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Net Debt / EBITDA Watch (${fmtNum(effLev, 2)}× > ${fmtNum(levCap, 1)}×)`,
          detail: `Net Leverage of ${fmtNum(effLev, 2)}× exceeds the ${fmtNum(levCap, 1)}× guardrail for ${formatHomeImpSubsectorLabel(tbl.subsector)}.`,
          expectedValue: levCap,
          actualValue: effLev,
          variance: effLev - levCap,
          unit: "RATIO",
          refs: refsOf("NET_DEBT_EBITDA", "NET_DEBT", "TOTAL_DEBT", "ADJ_EBITDA"),
        });
      }

      const sched: HomeImpPeriodSchedule = {
        sheetName: tbl.sheetName,
        period: pb.period,
        currency: ccy,
        areaUnit,
        subsector: tbl.subsector,
        annualizationFactor: pb.ann,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        seq: pb.seq,
        isYtdOrPartial: pb.isYtdOrPartial,
        proSales,
        diySales,
        servicesInstallSales,
        totalNetSales,
        proMixPct: proMixPct ?? expProMix,
        onlineSales,
        onlinePenetrationPct: onlinePenetrationPct ?? expOnlinePen,
        bigTicketMixPct,
        customerTransactions,
        avgTicket,
        compTxnPct,
        compTicketPct,
        compSalesPct: effComp,
        begStores,
        storesOpened,
        storesClosed,
        endStores,
        begSellingSqFt,
        sellingSqFtAdded,
        sellingSqFtClosed,
        endSellingSqFt,
        sellingSqFt,
        salesPerSqFt,
        salesPerStore,
        cogs,
        grossProfit,
        grossMarginPct: effGm,
        sgaExpense,
        sgaPctOfSales: sgaPctOfSales ?? expSgaPct,
        depreciationAmort,
        operatingIncome,
        operatingMarginPct: operatingMarginPct ?? expOpMargin,
        ebitdaAdjustments,
        adjEbitda,
        adjEbitdaMarginPct: adjEbitdaMarginPct ?? expEbitdaMargin,
        merchandiseInventory,
        inventoryTurns: effTurns,
        accountsReceivable,
        accountsPayable,
        netWorkingCapital,
        dsoDays,
        dioDays,
        dpoDays,
        cccDays,
        operatingCashFlow,
        capex,
        freeCashFlow,
        fcfConversionPct: fcfConversionPct ?? expFcfConv,
        nopat,
        investedCapital,
        roicPct: effRoic,
        totalDebt,
        cashAndEquivalents,
        netDebt: effNetDebt,
        netDebtToEbitda: effLev,
      };
      schedule.push(sched);
      periodSchedulesForTable.push({
        ann: pb.ann,
        seq: pb.seq,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        sched,
        begStoreRef: f.get("BEG_STORES")?.ref,
        endStoreRef: f.get("END_STORES")?.ref,
        begSqFtRef: f.get("BEG_SQFT")?.ref,
        endSqFtRef: f.get("END_SQFT")?.ref,
      });
    }

    // 6 & 8: Strict consecutive series-grouped Carryforwards (FY/Q/H only)
    for (const sk of ["FY", "Q", "H"] as const) {
      const group = periodSchedulesForTable.filter((p) => p.seriesKey === sk).sort((a, b) => a.seqStep - b.seqStep);
      for (let i = 1; i < group.length; i++) {
        const prev = group[i - 1]!;
        const curr = group[i]!;
        if (curr.seqStep - prev.seqStep !== 1) continue;
        if (prev.sched.endStores !== undefined && curr.sched.begStores !== undefined) {
          const diff = curr.sched.begStores - prev.sched.endStores;
          const ok = Math.abs(diff) <= storeCountTol();
          pushCheck({
            kind: "HIMP_STORE_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            areaUnit: curr.sched.areaUnit,
            title: `${curr.sched.period}: Store Count Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Stores (${fmtNum(curr.sched.begStores, 0)}) matches ${prev.sched.period} Ending Stores (${fmtNum(prev.sched.endStores, 0)}).`
              : `${curr.sched.period} Beginning Stores (${fmtNum(curr.sched.begStores, 0)}) breaks from ${prev.sched.period} Ending Stores (${fmtNum(prev.sched.endStores, 0)}, variance ${fmtNum(diff, 1)}).`,
            expectedValue: prev.sched.endStores,
            actualValue: curr.sched.begStores,
            variance: diff,
            unit: "COUNT",
            refs: [prev.endStoreRef, curr.begStoreRef].filter((r): r is HomeImpAuditRef => Boolean(r)),
          });
        }
        if (prev.sched.endSellingSqFt !== undefined && curr.sched.begSellingSqFt !== undefined) {
          const diff = curr.sched.begSellingSqFt - prev.sched.endSellingSqFt;
          const ok = Math.abs(diff) <= sqftTol(Math.max(curr.sched.begSellingSqFt, prev.sched.endSellingSqFt));
          const au = curr.sched.areaUnit;
          pushCheck({
            kind: "HIMP_SQFT_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            areaUnit: au,
            title: `${curr.sched.period}: Selling Area Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Selling Area (${fmtNum(curr.sched.begSellingSqFt / 1e6, 2)}M ${au}) matches ${prev.sched.period} Ending (${fmtNum(prev.sched.endSellingSqFt / 1e6, 2)}M ${au}).`
              : `${curr.sched.period} Beginning Selling Area (${fmtNum(curr.sched.begSellingSqFt / 1e6, 2)}M ${au}) breaks from ${prev.sched.period} Ending (${fmtNum(prev.sched.endSellingSqFt / 1e6, 2)}M ${au}).`,
            expectedValue: prev.sched.endSellingSqFt,
            actualValue: curr.sched.begSellingSqFt,
            variance: diff,
            unit: "SQFT",
            refs: [prev.endSqFtRef, curr.begSqFtRef].filter((r): r is HomeImpAuditRef => Boolean(r)),
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: HomeImpAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const globalSorted = [...schedule].sort((a, b) => a.seq - b.seq);
  const latestEntry = globalSorted[globalSorted.length - 1];
  const primarySub = latestEntry?.subsector ?? tables[0]!.subsector;
  const primaryCcy = latestEntry?.currency ?? tables[0]!.currency;
  const primaryAreaUnit: "sf" | "sqm" = latestEntry?.areaUnit ?? "sf";
  const latestVal = <K extends keyof HomeImpPeriodSchedule>(
    k: K,
    sameCcyOnly = false,
    sameAreaUnitOnly = false,
  ): HomeImpPeriodSchedule[K] | undefined => {
    for (let i = globalSorted.length - 1; i >= 0; i--) {
      const s = globalSorted[i]!;
      if (sameCcyOnly && s.currency !== primaryCcy) continue;
      if (sameAreaUnitOnly && s.areaUnit !== primaryAreaUnit) continue;
      if (s[k] !== undefined) return s[k];
    }
    return undefined;
  };

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      periodCount: schedule.length,
      currency: primaryCcy,
      areaUnit: primaryAreaUnit,
      subsector: primarySub,
      subsectorLabel: formatHomeImpSubsectorLabel(primarySub),
      latestTotalNetSales: latestVal("totalNetSales", true),
      latestCompSalesPct: latestVal("compSalesPct"),
      latestProMixPct: latestVal("proMixPct"),
      latestOnlinePenetrationPct: latestVal("onlinePenetrationPct"),
      latestAvgTicket: latestVal("avgTicket", true),
      latestSalesPerSqFt: latestVal("salesPerSqFt", true, true),
      latestGrossMarginPct: latestVal("grossMarginPct"),
      latestOperatingMarginPct: latestVal("operatingMarginPct"),
      latestInventoryTurns: latestVal("inventoryTurns"),
      latestCccDays: latestVal("cccDays"),
      latestRoicPct: latestVal("roicPct"),
      latestFreeCashFlow: latestVal("freeCashFlow", true),
      latestNetDebtToEbitda: latestVal("netDebtToEbitda"),
      latestEndStores: latestVal("endStores"),
    },
    schedule,
    checks,
    warnings,
  };
}

function mdCell(text: string): string {
  return text
    .replace(/\r\n?|\n/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/`/g, "\\`")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

export function renderHomeImprovementAuditMarkdown(report: HomeImpAuditReport, meta?: EngagementMetadata): string {
  const ccy = report.metrics.currency;
  const sym = formatHomeImpCurrencySymbol(ccy);
  const au = report.metrics.areaUnit ?? "sf";
  const lines: string[] = [
    `# Crossfoot Home Improvement, Building Materials Retail & Omnichannel Hardlines Audit Memo`,
    ``,
    `- **Source:** \`${mdCell(report.sourceName)}\``,
  ];
  if (meta?.clientName) lines.push(`- **Client / Target:** ${mdCell(meta.clientName)}`);
  if (meta?.engagementPeriod) lines.push(`- **Engagement Period:** ${mdCell(meta.engagementPeriod)}`);
  if (meta?.preparedBy) lines.push(`- **Prepared By:** ${mdCell(meta.preparedBy)}`);
  if (meta?.reviewer) lines.push(`- **Reviewer:** ${mdCell(meta.reviewer)}`);
  lines.push(
    `- **Subsector:** ${mdCell(report.metrics.subsectorLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail across ${report.metrics.periodCount} periods)`,
    ``,
    `## Key Headline Metrics`,
  );
  if (report.metrics.latestTotalNetSales !== undefined) lines.push(`- **Total Net Sales:** ${formatHomeImpMoney(report.metrics.latestTotalNetSales, ccy)}`);
  if (report.metrics.latestCompSalesPct !== undefined) lines.push(`- **Comparable Store Sales:** ${report.metrics.latestCompSalesPct.toFixed(2)}%`);
  if (report.metrics.latestProMixPct !== undefined) lines.push(`- **Pro Sales Mix:** ${report.metrics.latestProMixPct.toFixed(1)}%`);
  if (report.metrics.latestAvgTicket !== undefined) lines.push(`- **Average Ticket:** ${sym}${report.metrics.latestAvgTicket.toFixed(2)}`);
  if (report.metrics.latestSalesPerSqFt !== undefined) lines.push(`- **Sales / Retail ${au.toUpperCase()}:** ${sym}${report.metrics.latestSalesPerSqFt.toFixed(2)}/${au}`);
  if (report.metrics.latestGrossMarginPct !== undefined) lines.push(`- **Gross Margin:** ${report.metrics.latestGrossMarginPct.toFixed(2)}%`);
  if (report.metrics.latestInventoryTurns !== undefined) lines.push(`- **Inventory Turnover:** ${report.metrics.latestInventoryTurns.toFixed(2)}×`);
  if (report.metrics.latestRoicPct !== undefined) lines.push(`- **ROIC:** ${report.metrics.latestRoicPct.toFixed(1)}%`);
  if (report.metrics.latestNetDebtToEbitda !== undefined) lines.push(`- **Net Debt / Adj. EBITDA:** ${report.metrics.latestNetDebtToEbitda.toFixed(2)}×`);

  lines.push(``, `## Verification Checks`, `| ID | Period | Status | Check | Detail |`, `| --- | --- | --- | --- | --- |`);
  for (const c of report.checks) {
    lines.push(`| ${mdCell(c.id)} | ${mdCell(c.period)} | **${c.status}** | ${mdCell(c.title)} | ${mdCell(c.detail)} |`);
  }
  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings`);
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
  }
  return lines.join("\n") + "\n";
}
