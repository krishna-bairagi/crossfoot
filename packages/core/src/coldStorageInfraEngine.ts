/**
 * Crossfoot Institutional Cold-Storage, Automated Logistics & Refrigerated Warehouse
 * CMBS / Infrastructure Audit Engine (v20.9.0 — Enterprise Super-Engine #84)
 *
 * Audits institutional temperature-controlled logistics, blast-freeze & automated
 * high-bay cold-storage CMBS / infrastructure financings (Lineage Logistics, Americold,
 * NewCold, Emergent Cold, Constellation Cold, Nichirei Logistics):
 *  - Pallet Position Rollforward, Physical & Economic Occupancy (>= 82% target; < 70% fail)
 *    & Annual Throughput Turns
 *  - Storage Rent (Occupied/Economic Pallets × Monthly Rent/Pallet × 12) + Handling &
 *    Warehouse Services + Transportation/Value-Added Revenue Tie & Sticky Storage Share (>= 40%)
 *  - Refrigeration Power Intensity (kWh/pallet-yr), Power/Utility Cost Ratio,
 *    Operating Expense Bridge (Power + Warehouse Labor + Facility Maint + Tax/Insurance),
 *    NOI Margin (>= 35%) & Maintenance CapEx to AFFO Bridge
 *  - Appraised Cold-Storage Valuation (Cap Rate & Value/Pallet), LTV (<= 65% target; > 75% fail)
 *    & Debt Yield (>= 9.5% target; < 8.0% fail)
 *  - CMBS / Infrastructure DSCR (>= 1.45x target; Cash-Trap < 1.35x; Default < 1.20x)
 *  - Customer Contract WALT (>= 3.0 yrs), Fixed-Commitment Share (>= 50%) & DSRA (>= 6 mos)
 *  - Food-Processor & Grocer Tenant Credit Quality (IG >= 60%), Subsidiary-Normalized
 *    Single-Tenant Concentration (<= 15% target; > 25% cap) & Blast/Deep-Freeze Mix
 *  - Fail-closed Formula Error, Stale Cache & Non-Negativity Integrity Gates
 *
 * Zero network calls. Strictly deterministic. Supports XLSX/XLSM/CSV/TSV & PDF.
 */

import { parseFinancialNumber } from "./decimal.ts";
import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export type ColdStorageCheckStatus = "PASS" | "WATCH" | "FAIL";
export type ColdStorageOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface ColdStorageCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface ColdStorageTenantRow {
  tenant: string;
  tenantGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  palletPositions?: number;
  monthlyRentPerPallet?: number;
  sharePct?: number;
  refs: ColdStorageCellRef[];
  palletRef?: ColdStorageCellRef;
  rentRef?: ColdStorageCellRef;
  shareRef?: ColdStorageCellRef;
}

export interface ColdStorageCheck {
  id: string;
  category: string;
  title: string;
  status: ColdStorageCheckStatus;
  expected?: string;
  actual?: string;
  detail: string;
  refs: ColdStorageCellRef[];
}

export interface ColdStorageMetrics {
  totalPalletPositions?: number;
  occupiedPallets?: number;
  vacantPallets?: number;
  physicalOccupancyPct?: number;
  economicOccupancyPct?: number;
  annualThroughputTurns?: number;
  avgMonthlyRentPerPallet?: number;
  storageRevenue?: number;
  handlingServicesRevenue?: number;
  transportationRevenue?: number;
  totalRevenue?: number;
  storageRevenueSharePct?: number;
  refrigerationPowerCost?: number;
  warehouseLaborExpense?: number;
  facilityMaintExpense?: number;
  propertyTaxInsuranceExpense?: number;
  totalOperatingExpenses?: number;
  noi?: number;
  noiMarginPct?: number;
  maintenanceCapex?: number;
  affo?: number;
  powerIntensityKwhPerPallet?: number;
  powerCostToRevPct?: number;
  appraisedValue?: number;
  impliedCapRatePct?: number;
  valuePerPallet?: number;
  totalDebt?: number;
  ltvPct?: number;
  debtYieldPct?: number;
  annualDebtService?: number;
  dscr?: number;
  dsraBalance?: number;
  dsraMonths?: number;
  contractWaltYrs?: number;
  fixedCommitmentPct?: number;
  igTenantSharePct?: number;
  maxTenantSharePct?: number;
  maxTenantName?: string;
  coldStorageScore: number;
  coldStorageGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface ColdStorageAuditOptions {
  /** Minimum economic occupancy % (default 82.0%; fail < 70.0%) */
  minOccupancyPct?: number;
  /** Minimum sticky storage revenue share % (default 40.0%; fail < 25.0%) */
  minStorageSharePct?: number;
  /** Minimum NOI margin % (default 35.0%; fail < 22.0%) */
  minNoiMarginPct?: number;
  /** Maximum refrigeration power cost / revenue % (default 18.0%; fail > 25.0%) */
  maxPowerCostPct?: number;
  /** Maximum power intensity kWh/pallet-yr (default 450; fail > 700) */
  maxPowerKwhPallet?: number;
  /** Maximum CMBS / Infrastructure LTV % (default 65.0%; fail > 75.0%) */
  maxLtvPct?: number;
  /** Minimum Debt Yield % (default 9.5%; fail < 8.0%) */
  minDebtYieldPct?: number;
  /** Minimum DSCR (default 1.45x; cash-trap watch < 1.35x; fail < 1.20x) */
  minDscr?: number;
  /** Minimum DSRA months (default 6.0; fail < 3.0) */
  minDsraMonths?: number;
  /** Minimum customer contract WALT in years (default 3.0; fail < 1.5) */
  minWaltYrs?: number;
  /** Minimum fixed-commitment / take-or-pay storage share % (default 50.0%; fail < 30.0%) */
  minFixedCommitPct?: number;
  /** Minimum Investment-Grade tenant share % (default 60.0%; fail < 35.0%) */
  minIgTenantPct?: number;
  /** Maximum single-tenant concentration % (default 15.0%; fail > 25.0%) */
  maxTenantConcPct?: number;
  /** Materiality tolerance in workbook currency (default 10000; 0 = exact) */
  materialityAbs?: number;
  /** Override currency code */
  currency?: string;
}

export interface ColdStorageAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceKind: "XLSX" | "PDF";
  currency: string;
  periodLabel: string;
  overallStatus: ColdStorageOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: ColdStorageMetrics;
  tenants: ColdStorageTenantRow[];
  checks: ColdStorageCheck[];
  warnings: string[];
  summary: string;
}

interface ExtractedMetric {
  value: number;
  ref: ColdStorageCellRef;
  label: string;
  raw?: string;
}

type MetricKey =
  | "totalPalletPositions"
  | "occupiedPallets"
  | "vacantPallets"
  | "physicalOccupancyPct"
  | "economicOccupancyPct"
  | "annualThroughputTurns"
  | "avgMonthlyRentPerPallet"
  | "storageRevenue"
  | "handlingServicesRevenue"
  | "transportationRevenue"
  | "totalRevenue"
  | "storageRevenueSharePct"
  | "refrigerationPowerCost"
  | "warehouseLaborExpense"
  | "facilityMaintExpense"
  | "propertyTaxInsuranceExpense"
  | "totalOperatingExpenses"
  | "noi"
  | "noiMarginPct"
  | "maintenanceCapex"
  | "affo"
  | "powerIntensityKwhPerPallet"
  | "totalPowerKwh"
  | "powerCostToRevPct"
  | "appraisedValue"
  | "impliedCapRatePct"
  | "valuePerPallet"
  | "totalDebt"
  | "ltvPct"
  | "debtYieldPct"
  | "annualDebtService"
  | "dscr"
  | "dsraBalance"
  | "dsraMonths"
  | "contractWaltYrs"
  | "fixedCommitmentPct";

const CURRENCY_SYM: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  CAD: "C$",
  AUD: "A$",
  CHF: "CHF ",
  JPY: "¥",
  KRW: "₩",
  SGD: "S$",
  HKD: "HK$",
  INR: "₹",
  CNY: "CN¥",
  MXN: "MX$",
  BRL: "R$",
  ZAR: "R",
  NZD: "NZ$",
  SEK: "SEK ",
  NOK: "NOK ",
  DKK: "DKK ",
  TWD: "NT$",
  PLN: "PLN ",
};

function ccySymbol(ccy: string): string {
  return CURRENCY_SYM[ccy.toUpperCase()] ?? `${ccy} `;
}

function fmtMoney(v: number | undefined, ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = ccySymbol(ccy);
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  const zeroDec = ccy === "JPY" || ccy === "KRW";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${abs.toLocaleString("en-US", { maximumFractionDigits: zeroDec ? 0 : 1 })}`;
  return `${sign}${sym}${abs.toFixed(zeroDec ? 0 : 2)}`;
}

function fmtPallets(v: number | undefined): string {
  return v !== undefined && Number.isFinite(v) ? `${Math.round(v).toLocaleString("en-US")} pallets` : "—";
}

function fmtPct(v: number | undefined, dec = 1): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(dec)}%` : "—";
}

function fmtMult(v: number | undefined, dec = 2): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(dec)}x` : "—";
}

function cleanText(raw: string): string {
  return raw
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

function mdCell(v: string | number | undefined, escapePipes = false): string {
  const s = cleanText(String(v ?? "—"));
  return escapePipes ? s.replace(/\|/g, "\\|") : s;
}

function isWorkbook(src: XlsxWorkbookModel | PdfExtractionResult): src is XlsxWorkbookModel {
  return "sheets" in src && Array.isArray((src as XlsxWorkbookModel).sheets);
}

const COLD_ANCHOR_RE =
  /(?<![a-z0-9])(?:cold[\s_-]*storage|cold[\s_-]*chain|refrigerated[\s_-]+(?:warehouse|logistics|storage|facility|distribution)|temperature[\s_-]?controlled[\s_-]+(?:warehouse|logistics|storage|facility)|blast[\s_-]*freez(?:e|er|ing)|deep[\s_-]*freeze[\s_-]+warehouse|ammonia[\s_-]+refrigeration|lineage[\s_-]+logistics|americold|newcold|emergent[\s_-]+cold|constellation[\s_-]+cold|automated[\s_-]+cold[\s_-]+bay)(?![a-z0-9])/i;

const NEGATED_COLD_RE =
  /(?<![a-z0-9])(?:(?:not\s+(?:a\s+)?|non[-\s]?|no\s+|zero\s+|without\s+|excludes?\s+|does\s+not\s+(?:own|include|contain|have)\s+)(?:cold[\s_-]*storage|cold[\s_-]*chain|refrigerated[\s_-]+(?:warehouse|logistics|storage|facility)|temperature[\s_-]?controlled(?:[\s_-]+(?:warehouse|logistics|storage|facility))?|blast[\s_-]*freez(?:e|er|ing)|deep[\s_-]*freeze[\s_-]+warehouse|ammonia[\s_-]+refrigeration)(?:\s+(?:facilities?|assets?|chambers?|portfolio|cmbs|reit|exposure|warehouse))?(?:(?:,\s*(?:or|and)\s+|\s*,\s*|\s+(?:or|and)\s+)(?:cold[\s_-]*storage|cold[\s_-]*chain|refrigerated[\s_-]+(?:warehouse|logistics|storage|facility)|temperature[\s_-]?controlled(?:[\s_-]+(?:warehouse|logistics|storage|facility))?|blast[\s_-]*freez(?:e|er|ing)|deep[\s_-]*freeze[\s_-]+warehouse|ammonia[\s_-]+refrigeration)(?:\s+(?:facilities?|assets?|chambers?|portfolio|cmbs|reit|exposure|warehouse))?)*)(?![a-z0-9])/i;

const COLD_SHEET_RE =
  /(?<![a-z0-9])(?:cold[\s_]*storage|cold[\s_]*chain|refrigerat\w*|warehouse|pallet\w*|facility|tenants?|customers?|noi|affo|cmbs|debt|valuation|summary|model|input|assumption|dashboard|overview)(?![a-z0-9])/i;

const UNRELATED_SHEET_RE =
  /(?<![a-z0-9])(?:railcar\w*|rolling[\s_]*stock|desal\w*|swro|iwp|dac|45q|carbon[\s_]*removal|saf|biorefinery|geothermal|egs|cpace|solar|ftth|fiber|rmbs|mortgage|nuclear|smr|offshore[\s_]*wind|lng|lithium|aviation|telecom|bess|semiconductor|clearing|continuation|stadium|eca|settlement|music|litigation|msr|timber|cat[\s_]*bond|student|credit[\s_]*card|franchise|crypto|auto[\s_]*abs|gpu|pharma|shipping)(?![a-z0-9])/i;

const EXCEL_ERR_RE =
  /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|UNKNOWN!|ERROR!|CYCLE!)$/i;

const COLD_DOMAIN_KEYS = new Set<MetricKey>([
  "totalPalletPositions",
  "occupiedPallets",
  "vacantPallets",
  "physicalOccupancyPct",
  "economicOccupancyPct",
  "annualThroughputTurns",
  "avgMonthlyRentPerPallet",
  "storageRevenue",
  "handlingServicesRevenue",
  "storageRevenueSharePct",
  "refrigerationPowerCost",
  "warehouseLaborExpense",
  "powerIntensityKwhPerPallet",
  "powerCostToRevPct",
  "valuePerPallet",
  "fixedCommitmentPct",
]);

function detectCurrencyFromText(text: string): string | undefined {
  const localeMatch = text.match(/\[\$([^-\]]*)(?:-([^\]]+))?\]/);
  if (localeMatch) {
    const sym = (localeMatch[1] ?? "").trim();
    const lcid = (localeMatch[2] ?? "").trim().toUpperCase();
    if (/^(?:USD|US\$|\$)$/i.test(sym) || (sym === "" && (lcid === "409" || lcid === "0409" || lcid === "EN-US"))) return "USD";
    if (/^¥$/.test(sym) && (lcid === "804" || lcid === "0804" || lcid === "ZH-CN")) return "CNY";
    if (/^kr$/i.test(sym)) {
      if (lcid === "41D" || lcid === "041D") return "SEK";
      if (lcid === "414" || lcid === "0414" || lcid === "814") return "NOK";
      if (lcid === "406" || lcid === "0406") return "DKK";
    }
    if (/^z[lł]$/i.test(sym) || lcid === "415" || lcid === "0415") return "PLN";
    if (/^R$/i.test(sym)) return "ZAR";
  }
  const probe = localeMatch && localeMatch[1]?.trim() ? localeMatch[1]! : text;
  if (/\bEUR\b|€/i.test(probe)) return "EUR";
  if (/\bGBP\b|£/i.test(probe)) return "GBP";
  if (/\bCAD\b|C\$/i.test(probe)) return "CAD";
  if (/\bAUD\b|A\$/i.test(probe)) return "AUD";
  if (/\bNZD\b|NZ\$/i.test(probe)) return "NZD";
  if (/\bSGD\b|S\$/i.test(probe)) return "SGD";
  if (/\bHKD\b|HK\$/i.test(probe)) return "HKD";
  if (/\bMXN\b|MX\$/i.test(probe)) return "MXN";
  if (/\bBRL\b|R\$/i.test(probe)) return "BRL";
  if (/\bTWD\b|NT\$/i.test(probe)) return "TWD";
  if (/\bINR\b|₹/i.test(probe)) return "INR";
  if (/\bKRW\b|₩/i.test(probe)) return "KRW";
  if (/\bCNY\b|CN¥/i.test(probe)) return "CNY";
  if (/\bJPY\b|¥/i.test(probe)) return "JPY";
  if (/\bCHF\b/i.test(probe)) return "CHF";
  if (/\bSEK\b/i.test(probe)) return "SEK";
  if (/\bNOK\b/i.test(probe)) return "NOK";
  if (/\bDKK\b/i.test(probe)) return "DKK";
  if (/\bPLN\b|z[lł]/i.test(probe)) return "PLN";
  if (/\bZAR\b/i.test(probe)) return "ZAR";
  const cleanedForUsd = text.replace(/\[\$[^\]]*\]/g, "");
  if (/\b(?:USD|US\$)\b|\$/i.test(cleanedForUsd)) return "USD";
  return undefined;
}

function detectScaleFromHeader(text: string): number {
  const rawLow = text.toLowerCase();
  // Strip physical-unit phrases (e.g. "2.5 million pallets") without discarding monetary scale in same header
  const s = rawLow.replace(/\b\d+(?:\.\d+)?\s*(?:millions?|billions?|thousands?)\s+(?:pallets?|cubic\s+feet|cu\.?\s*ft|sq\.?\s*ft|sf|tons?|tonnes?|pounds?|lbs|cases?|shipments?|kwh|mwh)\b/g, " ");
  // Reject prose sentences (e.g. "invested in USD millions of upgrades") unless parenthesized scale marker exists
  const isProse = /\b(?:invested|saves?|saving|spent|costing|generated|worth|exceeds?|upgraded?|of\s+(?:upgrades?|savings?|capex|investments?))\b/.test(s);
  const ccyPat = "(?:usd|eur|gbp|cad|aud|nzd|sgd|hkd|mxn|brl|inr|krw|cny|jpy|chf|zar|sek|nok|dkk|twd|pln|us\\$|c\\$|a\\$|nz\\$|s\\$|hk\\$|mx\\$|r\\$|nt\\$|cn¥|\\$|€|£|¥|₹|₩)";
  if (new RegExp(`\\(\\s*(?:${ccyPat}?\\s*(?:in\\s+)?(?:billions?|bn)|${ccyPat}\\s*b)\\s*\\)`).test(s)) return 1e9;
  if (new RegExp(`\\(\\s*(?:${ccyPat}?\\s*(?:in\\s+)?(?:millions?|mm|mn)|${ccyPat}\\s*m)\\s*\\)`).test(s)) return 1e6;
  if (new RegExp(`\\(\\s*(?:${ccyPat}?\\s*(?:in\\s+)?(?:thousands?|'000|000s)|${ccyPat}\\s*(?:k|'000|000s))\\s*\\)`).test(s)) return 1e3;
  if (isProse) return 1;
  if (new RegExp(`(?:^|[\\s(\\[])(?:in\\s+${ccyPat}?\\s*(?:billions?|bn)|${ccyPat}\\s*(?:in\\s+)?(?:billions?|bn|b))(?:$|[\\s)\\],;:])`).test(s)) return 1e9;
  if (new RegExp(`(?:^|[\\s(\\[])(?:in\\s+${ccyPat}?\\s*(?:millions?|mm|mn)|${ccyPat}\\s*(?:in\\s+)?(?:millions?|mm|mn|m))(?:$|[\\s)\\],;:])`).test(s)) return 1e6;
  if (new RegExp(`(?:^|[\\s(\\[])(?:in\\s+${ccyPat}?\\s*(?:thousands?|'000|000s)|${ccyPat}\\s*(?:in\\s+)?(?:thousands?|k|'000|000s))(?:$|[\\s)\\],;:])`).test(s)) return 1e3;
  return 1;
}

function isUnitMetricKey(key: MetricKey): boolean {
  return (
    key === "totalPalletPositions" ||
    key === "occupiedPallets" ||
    key === "vacantPallets" ||
    key === "physicalOccupancyPct" ||
    key === "economicOccupancyPct" ||
    key === "annualThroughputTurns" ||
    key === "avgMonthlyRentPerPallet" ||
    key === "storageRevenueSharePct" ||
    key === "noiMarginPct" ||
    key === "powerIntensityKwhPerPallet" ||
    key === "totalPowerKwh" ||
    key === "powerCostToRevPct" ||
    key === "impliedCapRatePct" ||
    key === "valuePerPallet" ||
    key === "ltvPct" ||
    key === "debtYieldPct" ||
    key === "dscr" ||
    key === "dsraMonths" ||
    key === "contractWaltYrs" ||
    key === "fixedCommitmentPct"
  );
}

function isPctMetricKey(key: MetricKey): boolean {
  return (
    key === "physicalOccupancyPct" ||
    key === "economicOccupancyPct" ||
    key === "storageRevenueSharePct" ||
    key === "noiMarginPct" ||
    key === "powerCostToRevPct" ||
    key === "impliedCapRatePct" ||
    key === "ltvPct" ||
    key === "debtYieldPct" ||
    key === "fixedCommitmentPct"
  );
}

function normalizePctValue(val: number, excelPctFmt?: string | boolean, raw?: string): number {
  if (raw && raw.includes("%")) return val;
  if (typeof excelPctFmt === "string" && /"[^"]*%[^"]*"/.test(excelPctFmt)) return val;
  let hasExcelPct = false;
  if (typeof excelPctFmt === "boolean") {
    hasExcelPct = excelPctFmt;
  } else if (typeof excelPctFmt === "string") {
    const unquoted = excelPctFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
    hasExcelPct = unquoted.includes("%");
  }
  if (hasExcelPct) return val * 100;
  if (Math.abs(val) > 0 && Math.abs(val) <= 1.0) return val * 100;
  return val;
}

function parseFlexibleNumber(raw: string, bannerScale = 1): number | undefined {
  const s = cleanText(raw);
  if (!s || s === "-" || s === "—" || s === "–" || /^n\/?a$/i.test(s)) return undefined;
  const stripped = s
    .replace(/^(?:(?:US|MX|HK|NZ|NT|CN)\$|[ACSR]\$|CN¥|\b(?:USD|EUR|GBP|CAD|AUD|NZD|SGD|HKD|MXN|BRL|INR|KRW|CNY|JPY|CHF|ZAR|SEK|NOK|DKK|TWD|PLN)\b|R\s+|[₪₩₹$€£¥])\s*/i, "")
    .replace(/\s*(?:pallet\s*positions?|pallets?|(?:k|m)wh\s*\/\s*pallet(?:\s*[-/]\s*yr)?|(?:k|m)wh|turns?(?:\s*\/\s*yr)?|\s*\/\s*pallet\s*\/\s*(?:mo(?:nth)?|yr|year)|\s*\/\s*pallet|\s*\/\s*(?:mo(?:nth)?|yr|year)|yrs?|years?|mos?|months?|x)\s*$/i, "")
    .replace(/(\d)\s*mn\b/gi, "$1MM")
    .replace(/(\d)\s*millions?\b/gi, "$1MM")
    .replace(/(\d)\s*billions?\b/gi, "$1B")
    .replace(/(\d)\s*thousands?\b/gi, "$1K")
    .trim();
  const parsed = parseFinancialNumber(stripped, {
    bannerScale: BigInt(Math.round(bannerScale)),
  });
  if (parsed) return Number(parsed.valueMicro) / 1_000_000;
  const numMatch = stripped.match(/^([+-]?\d[\d,]*(?:\.\d+)?)$/);
  if (numMatch) {
    const n = Number(numMatch[1]!.replace(/,/g, ""));
    return Number.isFinite(n) ? n * bannerScale : undefined;
  }
  return undefined;
}

function classifyMetricLabel(rawLabel: string): MetricKey | undefined {
  const l = cleanText(rawLabel).toLowerCase();
  if (!l || l.length < 2) return undefined;

  if (
    /\b(?:sensitivity|downside\s+case|upside\s+case|stress\s+case|covenant|trigger\s+(?:level|threshold)|target\b|minimum\s+.*required|maximum\s+.*allowed|benchmark|peer\s+avg|industry\s+avg|prior\s+year|illustrative|example)\b/.test(
      l,
    )
  ) {
    return undefined;
  }

  // Pallet Positions, Occupancy & Throughput Turns
  if (/\b(?:total)\s*(?:cold\s+storage\s+|warehouse\s+)?(?:pallet\s+positions?|pallets?)\b/.test(l) && !/\b(?:value|revenue|rent|cost|expense|kwh|%|pct|share|turns?)\b/.test(l)) {
    return "totalPalletPositions";
  }
  if (/\b(?:occupied|active|billed|economic)\s*(?:pallet\s+positions?|pallets?)\b/.test(l) && !/\b(?:value|revenue|rent|%|pct|share|rate|occupancy)\b/.test(l)) {
    return "occupiedPallets";
  }
  if (/\b(?:vacant|available|empty|unoccupied)\s*(?:pallet\s+positions?|pallets?)\b/.test(l) && !/\b(?:%|pct|rate|cost|expense)\b/.test(l)) {
    return "vacantPallets";
  }
  if (/\b(?:economic)\s*(?:pallet\s+)?(?:occupancy|utilization)\b/.test(l) && !/\b(?:cost|expense|fee)\b/.test(l)) {
    return "economicOccupancyPct";
  }
  if (/\b(?:physical\s+)?(?:pallet\s+)?(?:occupancy|utilization)\b/.test(l) && !/\b(?:economic|cost|expense|fee)\b/.test(l)) {
    return "physicalOccupancyPct";
  }
  if (/\b(?:annual\s+)?(?:pallet\s+|inventory\s+)?(?:throughput\s+turns?|pallet\s+turns?|turnover\s+rate)\b/.test(l)) {
    return "annualThroughputTurns";
  }

  // Rent, Storage/Handling/Transport Revenue & Storage Share
  if (/\b(?:storage)\b.*\b(?:revenue\s+)?(?:share|mix|%|pct|percent)\b/.test(l)) {
    return "storageRevenueSharePct";
  }
  if (
    /\b(?:rent|rental\s+rate|storage\s+rate)\b/.test(l) &&
    /(?:\/\s*pallet|per\s+pallet|\/\s*mo(?:nth)?|\/\s*yr|\bmonthly\b|\bannual\b|\bavg\b|\baverage\b|\bweighted\s+avg\b)/.test(l) &&
    !/\b(?:total|portfolio|revenue|revenues|spread|escalation|growth|change|%|pct)\b/.test(l)
  ) {
    return "avgMonthlyRentPerPallet";
  }
  const notRevRate = /\b(?:%|pct|margin|share|mix|growth|change|yoy|cagr|per\s+pallet|\/\s*pallet)\b/;
  if (
    (/\b(?:total)\s*(?:cold\s+storage\s+|warehouse\s+|facility\s+|annual\s+)?(?:revenue|revenues)\b/.test(l) ||
      /^(?:cold\s+storage|storage\s+(?:&|and)\s+handling)\s*(?:revenue|revenues)\b/.test(l)) &&
    !notRevRate.test(l)
  ) {
    return "totalRevenue";
  }
  if (/\b(?:storage(?:\s+rent(?:al)?)?|rent\s*(?:&|and)\s*storage|warehouse\s+storage)\s*(?:revenue|revenues|income)\b/.test(l) && !/\bcold\s+storage\s+revenue\b/.test(l) && !notRevRate.test(l)) {
    return "storageRevenue";
  }
  if (/\b(?:handling|warehouse\s+services|blast\s+freez\w*|inbound\s*\/?\s*outbound|value[-\s]?added)\b.*\b(?:revenue|revenues|income)\b/.test(l) && !/\bstorage\s+(?:&|and)\s+handling\b/.test(l) && !notRevRate.test(l)) {
    return "handlingServicesRevenue";
  }
  if (/\b(?:transportation|managed\s+freight|distribution|ancillary)\b.*\b(?:revenue|revenues|income)\b/.test(l) && !notRevRate.test(l)) {
    return "transportationRevenue";
  }

  // Power Intensity, Utility Ratio, OpEx, NOI & AFFO
  if (/\b(?:power|energy|electricity|refrigeration)\b.*\b(?:intensity|(?:k|m)wh\s*\/\s*pallet|(?:k|m)wh\s+per\s+pallet)\b/.test(l)) {
    return "powerIntensityKwhPerPallet";
  }
  if (/\b(?:total\s+)?(?:power|energy|electricity|refrigeration)\s*(?:consumption|usage|load)\b.*(?:kwh|mwh)?/.test(l) && !/\b(?:cost|expense|spend|%|pct|ratio|intensity|\/\s*pallet)\b/.test(l)) {
    return "totalPowerKwh";
  }
  if (/\b(?:power|utility|electricity|refrigeration)\b.*(?:%|\b(?:to[-\s]?rev|ratio|share|pct|of\s+rev)\b)/.test(l)) {
    return "powerCostToRevPct";
  }
  if (/\b(?:noi|net\s+operating\s+income)\b.*(?:%|\b(?:margin|ratio|pct)\b)/.test(l)) {
    return "noiMarginPct";
  }
  if (/\b(?:facility\s+maint\w*|repairs?\s*(?:&|and)\s*maint\w*|refrigeration\s+maint\w*|r&m)\b.*\b(?:cost|expense|spend)\b/.test(l) && !/\b(?:%|pct|capex|capital|per\s+pallet|\/\s*pallet)\b/.test(l)) {
    return "facilityMaintExpense";
  }
  if (/\b(?:refrigeration|power|electricity|utility|utilities)\b.*\b(?:cost|expense|spend)\b/.test(l) && !/\b(?:maint\w*|repair|r&m|%|pct|ratio|intensity|(?:k|m)wh|per\s+pallet|\/\s*pallet)\b/.test(l)) {
    return "refrigerationPowerCost";
  }
  if (/\b(?:warehouse\s+labor|direct\s+labor|labor|payroll|staffing)\b.*\b(?:cost|expense|spend)\b/.test(l) && !/\b(?:%|pct|ratio|per\s+pallet|\/\s*pallet)\b/.test(l)) {
    return "warehouseLaborExpense";
  }
  if (/\b(?:property\s+tax|real\s+estate\s+tax|insurance|tax\s*(?:&|and)\s*insurance)\b.*\b(?:cost|expense|spend)\b/.test(l) && !/\b(?:%|pct|per\s+pallet|\/\s*pallet)\b/.test(l)) {
    return "propertyTaxInsuranceExpense";
  }
  if (/\b(?:total)\s*(?:warehouse\s+|facility\s+|property\s+)?(?:operating\s+)?(?:expenses?|opex|costs?)\b/.test(l) && !/\b(?:%|pct|margin|ratio|per\s+pallet|\/\s*pallet)\b/.test(l)) {
    return "totalOperatingExpenses";
  }
  if (/\b(?:maintenance\s+capex|recurring\s+capex|sustaining\s+capex|maint\.?\s*capex)\b/.test(l) && !/\b(?:%|pct|ratio|of\s+rev)\b/.test(l)) {
    return "maintenanceCapex";
  }
  if (/\b(?:affo|adjusted\s+funds\s+from\s+operations|cash\s+flow\s+after\s+maint\w*\s+capex|ncf\s+after\s+capex)\b/.test(l) && !/\b(?:%|pct|margin|per\s+share|multiple)\b/.test(l)) {
    return "affo";
  }
  if (/\b(?:net\s+operating\s+income|\bnoi\b|warehouse\s+noi|ebitda)\b/.test(l) && !/\b(?:%|pct|margin|ratio|multiple|cap\s+rate|yield|per\s+pallet|\/\s*pallet)\b/.test(l)) {
    return "noi";
  }

  // Valuation, Cap Rate, LTV, Debt Yield & Debt (ratios BEFORE balances!)
  if (/\b(?:implied\s+|going[-\s]?in\s+|appraisal\s+)?(?:cap\s+rate|capitalization\s+rate)\b/.test(l)) {
    return "impliedCapRatePct";
  }
  if (/\b(?:value|valuation|appraised\s+value)\s*(?:per\s+pallet|\/\s*pallet)\b/.test(l)) {
    return "valuePerPallet";
  }
  if (/\b(?:cmbs\s+|total\s+|senior\s+|loan\s+)?(?:ltv|loan[-\s]to[-\s]value)\b/.test(l)) {
    return "ltvPct";
  }
  if (/\b(?:debt\s+yield|\bdy\b)\b/.test(l) && !/\b(?:bond|coupon|treasury)\b/.test(l)) {
    return "debtYieldPct";
  }
  if (/\b(?:appraised\s+(?:property\s+|facility\s+|portfolio\s+)?value|as[-\s]?is\s+appraised\s+value|cold\s+storage\s+valuation|collateral\s+valuation)\b/.test(l) && !/\b(?:%|pct|per\s+pallet|\/\s*pallet|ltv|cap\s+rate)\b/.test(l)) {
    return "appraisedValue";
  }
  const notDebtBal = /(?:\b(?:ltv|yield|coupon|spread|rate|pct|service|coverage|dscr|ratio|reserve|maturity|tenor|walt)\b|%)/;
  if (/\b(?:total\s+)?(?:cmbs\s+|mortgage\s+|facility\s+|senior\s+)?(?:debt|loan\s+balance|loan\s+amount|principal\s+balance)\b/.test(l) && !notDebtBal.test(l)) {
    return "totalDebt";
  }

  // DSCR, DSRA, Contract WALT & Fixed Commitment
  if (/\b(?:annual\s+)?(?:total\s+)?(?:debt\s+service|scheduled\s+principal\s*(?:&|and|\+)\s*interest)\b/.test(l) && !/\b(?:coverage|ratio|dscr|reserve)\b/.test(l)) {
    return "annualDebtService";
  }
  if (/\b(?:cmbs\s+|noi\s+|property\s+|min(?:imum)?\s+)?(?:dscr|debt\s+service\s+coverage\s+ratio)\b/.test(l)) {
    return "dscr";
  }
  if (/\b(?:dsra|debt\s+service\s+reserve|liquidity\s+reserve)\b.*\b(?:months?|mos?|runway)\b/.test(l) && !/\bratio\b/.test(l)) {
    return "dsraMonths";
  }
  if (
    (/\b(?:dsra|debt\s+service\s+reserve)\b.*\b(?:balance|funded|amount|cash|account)\b/.test(l) || /^dsra$/i.test(l)) &&
    !/(?:\b(?:pct|months?|mos?|coverage|runway)\b|%)/.test(l)
  ) {
    return "dsraBalance";
  }
  if (/\b(?:fixed[\s_-]?commitment|take[\s_-]?or[\s_-]?pay|contracted\s+storage)\b.*(?:%|\b(?:share|mix|pct|percent|ratio)\b)/.test(l)) {
    return "fixedCommitmentPct";
  }
  if (/\b(?:customer\s+|contract\s+|lease\s+|remaining\s+)?(?:walt|weighted\s+avg\s+(?:remaining\s+)?(?:contract|lease)\s+term|weighted\s+average\s+(?:contract|lease)\s+term)\b/.test(l)) {
    return "contractWaltYrs";
  }

  return undefined;
}

const IG_RATINGS = new Set([
  "AAA", "AA+", "AA", "AA-", "A+", "A", "A-", "BBB+", "BBB", "BBB-",
  "AA1", "AA2", "AA3", "A1", "A2", "A3", "BAA1", "BAA2", "BAA3",
  "A-1+", "A-1", "P-1", "F1+", "F1",
]);

const HY_RATINGS = new Set([
  "BB+", "BB", "BB-", "B+", "B", "B-", "CCC+", "CCC", "CCC-", "CC", "C", "D", "SD", "RD",
  "BA1", "BA2", "BA3", "B1", "B2", "B3", "CAA1", "CAA2", "CAA3", "CA",
]);

function parseCreditRating(raw: string): { rating?: string; isIg?: boolean } {
  const clean = cleanText(raw);
  if (!clean || /^(?:—|-|n\/?a|nr|unrated|not\s*rated|tbd)$/i.test(clean)) return {};
  if (/\b(?:phase|bay|zone|chamber|room|dock|unit|site|class|series|tranche|tier|stage|block|grade)\s+[a-z]\d?\b/i.test(clean)) {
    return {};
  }
  const tokens = clean.split(/[\s/,;()]+/).filter(Boolean);
  for (let ti = 0; ti < tokens.length; ti++) {
    const tok = tokens[ti]!;
    const up = tok.toUpperCase();
    if (
      (up === "A" || up === "C" || up === "D") &&
      tokens.length > 1 &&
      ti > 0 &&
      !/\b(?:s&p|fitch|moody|dbrs|kbra|rating|stable|positive|negative|watch|developing|default|outlook|sovereign)\b/i.test(clean)
    ) {
      continue;
    }
    if (IG_RATINGS.has(up)) return { rating: tok, isIg: true };
    if (HY_RATINGS.has(up)) return { rating: tok, isIg: false };
  }
  return {};
}

function normalizeTenantGroup(name: string): string {
  const ascii = cleanText(name)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase();
  if (/\btyson\b/.test(ascii)) return "tyson";
  if (/\bnestle\b/.test(ascii)) return "nestle";
  if (/\bkraft\b|\bheinz\b/.test(ascii)) return "kraft heinz";
  if (/\bconagra\b/.test(ascii)) return "conagra";
  if (/\bwalmart\b|\bsam\s*'?s\s+club\b/.test(ascii)) return "walmart";
  if (/\bkroger\b/.test(ascii)) return "kroger";
  if (/\bsysco\b/.test(ascii)) return "sysco";
  if (/\bus\s+foods\b/.test(ascii)) return "us foods";
  if (/\bunilever\b/.test(ascii)) return "unilever";
  if (/\bmccain\b/.test(ascii)) return "mccain";
  if (/\bjbs\b|\bpilgrim'?s\b/.test(ascii)) return "jbs";
  if (/\bcostco\b/.test(ascii)) return "costco";
  if (/\baldi\b/.test(ascii)) return "aldi";

  const strippedLegal = ascii
    .replace(/\b(?:inc\.?|corp\.?|corporation|llc|ltd\.?|limited|plc|company|co\.?|lp|holdings?|group|north\s+america|usa|us|europe)\b/g, " ")
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
  const strippedGeneric = strippedLegal
    .replace(/\b(?:foods?|brands?|distribution|logistics|fresh|frozen|stores?|supermarkets?)\b/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  const AMBIGUOUS_PREFIX = /^(?:united|global|american|national|premier|pacific|atlantic|central|first|general|standard|advanced|integrated|quality|prime|apex|summit|metro|regional)$/;
  if (strippedGeneric && !AMBIGUOUS_PREFIX.test(strippedGeneric)) return strippedGeneric;
  return strippedLegal || ascii;
}

function isSummaryRowLabel(text: string): boolean {
  return /^(?:total|subtotal|sub-total|grand\s+total|weighted\s+avg|weighted\s+average|average|avg|portfolio\s+total|all\s+tenants|top\s+\d+\s+(?:tenants|customers))\b/i.test(
    cleanText(text),
  );
}

function cellVal(cell: XlsxCellModel | undefined): number | string | boolean | null | undefined {
  if (!cell) return undefined;
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

interface ParsedColdStorageSource {
  hasAnchor: boolean;
  negatedAnchor: boolean;
  currency: string;
  periodLabel: string;
  metrics: Partial<Record<MetricKey, ExtractedMetric>>;
  tenants: ColdStorageTenantRow[];
  relevantSheets: Set<string>;
  formulaErrors: Array<{ sheet: string; address: string; code: string }>;
  staleFormulaCells: Array<{ sheet: string; address: string }>;
  unmappedExpenseLabels: string[];
  warnings: string[];
}

function parseWorkbookColdStorage(wb: XlsxWorkbookModel, opts?: ColdStorageAuditOptions): ParsedColdStorageSource {
  const metrics: Partial<Record<MetricKey, ExtractedMetric>> = {};
  const tenants: ColdStorageTenantRow[] = [];
  const relevantSheets = new Set<string>();
  const formulaErrors: Array<{ sheet: string; address: string; code: string }> = [];
  const staleFormulaCells: Array<{ sheet: string; address: string }> = [];
  const unmappedExpenseLabels: string[] = [];
  const warnings: string[] = [];

  let hasAnchor = false;
  let negatedAnchor = false;
  let detectedCcy: string | undefined = opts?.currency?.toUpperCase();
  let periodLabel = "FY2026";

  for (const sheet of wb.sheets) {
    const isUnrelated = UNRELATED_SHEET_RE.test(sheet.name);
    let sheetAnchored = false;
    let sheetNegated = false;
    for (const cell of sheet.cells.values()) {
      const cv = cellVal(cell);
      const s = typeof cv === "string" ? cv : "";
      if (s) {
        const hasNeg = NEGATED_COLD_RE.test(s);
        if (hasNeg) sheetNegated = true;
        const stripped = hasNeg ? s.replace(new RegExp(NEGATED_COLD_RE.source, "gi"), " ") : s;
        if (COLD_ANCHOR_RE.test(stripped)) {
          hasAnchor = true;
          sheetAnchored = true;
        }
        if (!detectedCcy) detectedCcy = detectCurrencyFromText(s);
        const pm = s.match(/\b((?:FY|CY)\s*20\d{2}|Q[1-4]\s*20\d{2}|20\d{2}-\d)\b/i);
        if (pm) periodLabel = pm[1]!.replace(/\s+/g, "");
      }
      if (!detectedCcy && cell.numFmt) detectedCcy = detectCurrencyFromText(cell.numFmt);
    }
    if (COLD_ANCHOR_RE.test(sheet.name) && !isUnrelated) {
      hasAnchor = true;
      sheetAnchored = true;
    }
    if (sheetNegated && !isUnrelated) negatedAnchor = true;
    if (!isUnrelated && (sheetAnchored || COLD_SHEET_RE.test(sheet.name))) {
      relevantSheets.add(sheet.name);
    }
  }
  if (relevantSheets.size === 0 && hasAnchor) {
    for (const s of wb.sheets) {
      if (!UNRELATED_SHEET_RE.test(s.name)) relevantSheets.add(s.name);
    }
  }

  const ccy = detectedCcy ?? "USD";

  for (const sheet of wb.sheets) {
    if (!relevantSheets.has(sheet.name)) continue;

    const rowsMap = new Map<number, XlsxCellModel[]>();
    let sheetScale = 1;
    for (const cell of sheet.cells.values()) {
      const list = rowsMap.get(cell.row) ?? [];
      list.push(cell);
      rowsMap.set(cell.row, list);

      const errVal =
        typeof cell.evaluatedValue === "string" && EXCEL_ERR_RE.test(cell.evaluatedValue)
          ? cell.evaluatedValue
          : typeof cell.cachedValue === "string" && EXCEL_ERR_RE.test(cell.cachedValue)
            ? cell.cachedValue
            : undefined;
      if (errVal) {
        formulaErrors.push({ sheet: sheet.name, address: cell.address, code: errVal });
      } else if (cell.staleCheckStatus === "EVAL_ERROR") {
        formulaErrors.push({ sheet: sheet.name, address: cell.address, code: "#ERROR!" });
      } else if (cell.staleCheckStatus === "STALE_CACHE") {
        staleFormulaCells.push({ sheet: sheet.name, address: cell.address });
      }
    }

    const sortedRows = [...rowsMap.keys()].sort((a, b) => a - b);
    // Banner-only sheetScale detection (rows <= 6 without KPI numeric values; calendar years 1990..2099 allowed)
    for (const r of sortedRows) {
      if (r > 6) break;
      const rCells = rowsMap.get(r) ?? [];
      if (rCells.some((c) => {
        const v = cellVal(c);
        return typeof v === "number" && !(Number.isInteger(v) && v >= 1990 && v <= 2099);
      })) continue;
      for (const c of rCells) {
        const cv = cellVal(c);
        if (typeof cv !== "string" || classifyMetricLabel(cv) !== undefined) continue;
        const sc = detectScaleFromHeader(cv);
        if (sc > 1) sheetScale = sc;
      }
    }

    // Detect Cold-Storage Tenant Schedule
    let hdrRow = -1;
    let colTenant = -1, colRating = -1, colPallets = -1, colRent = -1, colShare = -1;
    for (const r of sortedRows) {
      const cells = (rowsMap.get(r) ?? []).sort((a, b) => a.col - b.col);
      let cT = -1, cR = -1, cP = -1, cM = -1, cS = -1;
      for (const c of cells) {
        const cv = cellVal(c);
        if (typeof cv !== "string") continue;
        const t = cleanText(cv).toLowerCase();
        if (cT < 0 && /\b(?:tenant|customer|food\s+processor|grocer|shipper|client|account)\b/.test(t) && !/\b(?:concentration|mix|share|walt|count)\b/.test(t)) {
          cT = c.col;
        } else if (cR < 0 && /\b(?:rating|credit\s+rating|s&p|moody|fitch)\b/.test(t)) {
          cR = c.col;
        } else if (cP < 0 && /\b(?:pallets?|positions?|slots?|capacity)\b/.test(t) && !/\b(?:rate|rent|price|\$|€|£|share|%|type|zone|temp\w*|commodity|class|category|value)\b/.test(t)) {
          cP = c.col;
        } else if (cM < 0 && /\b(?:rate|rent|monthly|\/\s*pallet|\/\s*mo)\b/.test(t)) {
          cM = c.col;
        } else if (cS < 0 && /\b(?:share|weight|%|pct|percent|mix|rev\s*%)\b/.test(t)) {
          cS = c.col;
        }
      }
      const distinctCols = new Set([cT, cR, cP, cM, cS].filter((x) => x >= 0));
      if (cT >= 0 && distinctCols.size >= 2) {
        const hasNum = cells.some((c) => {
          const cv = cellVal(c);
          return typeof cv === "number" || (typeof cv === "string" && /^\$?\d[\d.,]*\s*(?:%|x|pallets?|yrs?|mos?)?$/i.test(cleanText(cv)));
        });
        if (!hasNum) {
          hdrRow = r;
          colTenant = cT; colRating = cR; colPallets = cP; colRent = cM; colShare = cS;
          break;
        }
      }
    }

    const tenantRowsSet = new Set<number>();
    const sheetTenants: ColdStorageTenantRow[] = [];
    if (hdrRow >= 0) {
      tenantRowsSet.add(hdrRow);
      for (const r of sortedRows) {
        if (r <= hdrRow) continue;
        const cells = rowsMap.get(r) ?? [];
        const tCell = cells.find((c) => c.col === colTenant);
        const tVal = cellVal(tCell);
        const tName = typeof tVal === "string" ? cleanText(tVal) : "";
        if (!tName) {
          if (sheetTenants.length > 0) break;
          continue;
        }
        if (sheetTenants.length > 0 && classifyMetricLabel(tName) !== undefined) break;
        if (isSummaryRowLabel(tName)) {
          tenantRowsSet.add(r);
          break;
        }

        const rCell = colRating >= 0 ? cells.find((c) => c.col === colRating) : undefined;
        const pCell = colPallets >= 0 ? cells.find((c) => c.col === colPallets) : undefined;
        const mCell = colRent >= 0 ? cells.find((c) => c.col === colRent) : undefined;
        const sCell = colShare >= 0 ? cells.find((c) => c.col === colShare) : undefined;

        const getNum = (c?: XlsxCellModel): number | undefined => {
          const v = cellVal(c);
          if (typeof v === "number" && Number.isFinite(v)) return v;
          if (typeof v === "string") return parseFlexibleNumber(v, 1);
          return undefined;
        };

        const palletPositions = getNum(pCell);
        const monthlyRentPerPallet = getNum(mCell);
        const rawSh = getNum(sCell);
        const sStr = cellVal(sCell);
        const sharePct = rawSh !== undefined ? normalizePctValue(rawSh, sCell?.isPercentFmt ? true : sCell?.numFmt, typeof sStr === "string" ? sStr : undefined) : undefined;
        const rVal = cellVal(rCell);
        const { rating, isIg } = parseCreditRating(typeof rVal === "string" ? rVal : "");

        if (palletPositions === undefined && sharePct === undefined && monthlyRentPerPallet === undefined && !rating) {
          if (sheetTenants.length > 0) break;
          continue;
        }
        tenantRowsSet.add(r);
        const refs: ColdStorageCellRef[] = [];
        for (const rc of [tCell, rCell, pCell, mCell, sCell]) {
          if (rc) refs.push({ sheet: sheet.name, address: rc.address, label: tName });
        }
        sheetTenants.push({
          tenant: tName,
          tenantGroup: normalizeTenantGroup(tName),
          creditRating: rating,
          isInvestmentGrade: isIg,
          palletPositions,
          monthlyRentPerPallet,
          sharePct,
          refs,
          palletRef: pCell ? { sheet: sheet.name, address: pCell.address, label: tName } : undefined,
          rentRef: mCell ? { sheet: sheet.name, address: mCell.address, label: tName } : undefined,
          shareRef: sCell ? { sheet: sheet.name, address: sCell.address, label: tName } : undefined,
        });
      }
    }
    if (sheetTenants.length > 0) {
      const richness = (rows: ColdStorageTenantRow[]) =>
        rows.reduce((acc, o) => acc + 2 + (o.creditRating ? 1 : 0) + (o.palletPositions !== undefined ? 1 : 0) + (o.monthlyRentPerPallet !== undefined ? 1 : 0), 0);
      if (tenants.length === 0 || richness(sheetTenants) > richness(tenants)) {
        tenants.length = 0;
        tenants.push(...sheetTenants);
      }
    }

    // Extract KPI rows (side-by-side safe)
    for (const r of sortedRows) {
      if (tenantRowsSet.has(r)) continue;
      const cells = (rowsMap.get(r) ?? []).sort((a, b) => a.col - b.col);
      for (let i = 0; i < cells.length; i++) {
        const labelCell = cells[i]!;
        const lv = cellVal(labelCell);
        if (typeof lv !== "string") continue;
        const label = cleanText(lv);
        const key = classifyMetricLabel(label);

        let valCell: XlsxCellModel | undefined;
        let valIdx = -1;
        let numVal: number | undefined;
        let rawValStr: string | undefined;
        for (let j = i + 1; j < cells.length; j++) {
          const cand = cells[j]!;
          const ev = cellVal(cand);
          if (typeof ev === "number" && Number.isFinite(ev)) {
            valCell = cand;
            valIdx = j;
            numVal = ev;
            break;
          }
          if (typeof ev === "string") {
            const cleanedEv = cleanText(ev);
            if (
              !cleanedEv ||
              /^\(?(?:(?:usd|eur|gbp|cad|aud|nzd|sgd|hkd|mxn|brl|inr|krw|cny|jpy|chf|zar|sek|nok|dkk|twd|pln|us\$|c\$|a\$|nz\$|s\$|hk\$|mx\$|r\$|nt\$|cn¥|[$€£¥₹₩])(?:\s*(?:m|mm|mn|k|b|\/pallet|\/pallet\/mo|\/pallet\/yr|\/mo|\/yr))?|pallets?|positions?|(?:k|m)wh\/pallet(?:[-/\s]*yr)?|(?:k|m)wh|turns?(?:\/yr)?|%|pct|x|yrs?|years?|mos?|months?)\)?$/i.test(
                cleanedEv,
              )
            ) {
              continue;
            }
            const parsedN = parseFlexibleNumber(cleanedEv, 1);
            if (parsedN !== undefined) {
              valCell = cand;
              valIdx = j;
              numVal = parsedN;
              rawValStr = cleanedEv;
              break;
            }
            break;
          }
        }

        if (!key) {
          if (
            valCell &&
            numVal !== undefined &&
            numVal > 0 &&
            /\b(?:g&a|admin(?:istrative)?|management\s+fee|security|supplies|software|wms|other\s+operating\s+expense)\b/i.test(label)
          ) {
            unmappedExpenseLabels.push(label);
          }
          continue;
        }
        if (!valCell || numVal === undefined) continue;

        const unitCell = cells.find((c) => {
          const uv = cellVal(c);
          return c.col > labelCell.col && c.col < valCell!.col && typeof uv === "string" && cleanText(uv).length <= 28;
        });
        const unitVal = cellVal(unitCell);
        const unitContext = `${label} ${typeof unitVal === "string" ? unitVal : ""} ${rawValStr ?? ""}`;

        let finalVal = numVal;
        if (key === "powerIntensityKwhPerPallet" && /\bmwh\b/i.test(unitContext)) {
          finalVal = finalVal * 1000;
        } else if (key === "totalPowerKwh" && /\bmwh\b/i.test(unitContext)) {
          finalVal = finalVal * 1000;
        } else if (key === "contractWaltYrs" && /\b(?:mos?|months?)\b/i.test(unitContext) && !/\b(?:yrs?|years?)\b/i.test(unitContext)) {
          finalVal = finalVal / 12;
        } else if (key === "avgMonthlyRentPerPallet" && (/\b(?:annual|yearly)\b|\/\s*(?:yr|year)\b/i.test(unitContext)) && !/\bmonthly\b|\/\s*mo/i.test(unitContext)) {
          finalVal = finalVal / 12;
        }
        if (isPctMetricKey(key)) {
          finalVal = normalizePctValue(finalVal, valCell.isPercentFmt ? true : valCell.numFmt, rawValStr);
        } else if (!isUnitMetricKey(key)) {
          const rowScale = detectScaleFromHeader(unitContext);
          const hasInlineSuffix = Boolean(
            valCell.inlineSuffixScaled ||
              (rawValStr && /(?:\d)\s*(?:mm|mn|millions?|billions?|thousands?|[kmbt])\b/i.test(rawValStr)),
          );
          if (!hasInlineSuffix) {
            const effScale = rowScale > 1 ? rowScale : sheetScale;
            finalVal = finalVal * effScale;
          }
        } else if (key === "valuePerPallet") {
          const rowScale = detectScaleFromHeader(unitContext);
          const hasInlineSuffix = Boolean(
            valCell.inlineSuffixScaled ||
              (rawValStr && /(?:\d)\s*(?:mm|mn|millions?|billions?|thousands?|[kmbt])\b/i.test(rawValStr)),
          );
          if (!hasInlineSuffix && rowScale > 1) finalVal = finalVal * rowScale;
        }

        if (!metrics[key]) {
          metrics[key] = {
            value: finalVal,
            ref: { sheet: sheet.name, address: valCell.address, label },
            label,
            raw: rawValStr,
          };
        }
        if (valIdx > i) i = valIdx;
      }
    }
  }

  return {
    hasAnchor,
    negatedAnchor,
    currency: ccy,
    periodLabel,
    metrics,
    tenants,
    relevantSheets,
    formulaErrors,
    staleFormulaCells,
    unmappedExpenseLabels,
    warnings,
  };
}

function parsePdfColdStorage(pdf: PdfExtractionResult, opts?: ColdStorageAuditOptions): ParsedColdStorageSource {
  const metrics: Partial<Record<MetricKey, ExtractedMetric>> = {};
  const tenants: ColdStorageTenantRow[] = [];
  const warnings: string[] = [];

  let hasAnchor = false;
  let negatedAnchor = false;
  let detectedCcy: string | undefined = opts?.currency?.toUpperCase();
  let periodLabel = "FY2026";

  for (const tbl of pdf.tables) {
    const hdrText = `${tbl.title ?? ""} ${tbl.bannerText ?? ""} ${tbl.headers.join(" ")} ${tbl.rows.map((r) => `${r.label} ${r.cells.map((c) => c.rawText).join(" ")}`).join(" ")}`;
    const hasNeg = NEGATED_COLD_RE.test(hdrText);
    if (hasNeg) negatedAnchor = true;
    const stripped = hasNeg ? hdrText.replace(new RegExp(NEGATED_COLD_RE.source, "gi"), " ") : hdrText;
    if (COLD_ANCHOR_RE.test(stripped)) hasAnchor = true;
    if (!detectedCcy) detectedCcy = detectCurrencyFromText(hdrText);
    const pm = hdrText.match(/\b((?:FY|CY)\s*20\d{2}|Q[1-4]\s*20\d{2}|20\d{2}-\d)\b/i);
    if (pm) periodLabel = pm[1]!.replace(/\s+/g, "");

    const tblScale = Math.max(1, Number(tbl.bannerScale || 1n), detectScaleFromHeader(`${tbl.title ?? ""} ${tbl.bannerText ?? ""}`));

    let colRating = -1, colPallets = -1, colRent = -1, colShare = -1;
    let isTenantTable = /\b(?:tenant|customer|top\s+\d+\s+(?:tenants|customers))\b/i.test(tbl.title ?? "");
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const t = cleanText(tbl.headers[hi] ?? "").toLowerCase();
      if (/\b(?:tenant|customer|food\s+processor|grocer|shipper)\b/.test(t) && !/\b(?:concentration|mix|share|walt)\b/.test(t)) {
        isTenantTable = true;
      } else if (colRating < 0 && /\b(?:rating|credit\s+rating)\b/.test(t)) {
        colRating = hi;
      } else if (colPallets < 0 && /\b(?:pallets?|positions?|slots?)\b/.test(t) && !/\b(?:rate|rent|\$|€|£|share|%|type|zone|temp\w*|commodity|class|category|value)\b/.test(t)) {
        colPallets = hi;
      } else if (colRent < 0 && /\b(?:rate|rent|monthly|\/\s*pallet)\b/.test(t)) {
        colRent = hi;
      } else if (colShare < 0 && /\b(?:share|weight|%|pct|mix)\b/.test(t)) {
        colShare = hi;
      }
    }

    let kpiStartRow = 0;
    if (isTenantTable && (colPallets >= 0 || colRent >= 0 || colShare >= 0 || colRating >= 0)) {
      const hasLeadingLabelHeader =
        tbl.headers.length > 0 && /\b(?:tenant|customer|food\s+processor|grocer|shipper)\b/i.test(tbl.headers[0] ?? "");
      const tableTenants: ColdStorageTenantRow[] = [];
      let brokeAtKpi = -1;
      for (let ri = 0; ri < tbl.rows.length; ri++) {
        const row = tbl.rows[ri]!;
        const tText = cleanText(row.label ?? "");
        if (!tText || isSummaryRowLabel(tText) || row.isTotal || row.isSubtotal) continue;
        if (tableTenants.length > 0 && classifyMetricLabel(tText) !== undefined) {
          brokeAtKpi = ri;
          break;
        }
        const oneBasedCells =
          hasLeadingLabelHeader &&
          row.cells.length > 0 &&
          Math.min(...row.cells.map((c) => c.colIndex)) >= 1 &&
          Math.max(...row.cells.map((c) => c.colIndex)) <= tbl.headers.length - 1;
        const findCell = (hdrIdx: number): string => {
          if (hdrIdx < 0) return "";
          const hdrName = cleanText(tbl.headers[hdrIdx] ?? "").toLowerCase();
          if (hdrName) {
            const byHdr = row.cells.find((c) => cleanText(c.colHeader ?? "").toLowerCase() === hdrName);
            if (byHdr) return byHdr.rawText;
          }
          const targetIdx = oneBasedCells ? hdrIdx : hasLeadingLabelHeader && hdrIdx > 0 ? hdrIdx - 1 : hdrIdx;
          const byIdx = row.cells.find((c) => c.colIndex === targetIdx);
          if (byIdx) return byIdx.rawText;
          const posIdx = hasLeadingLabelHeader && hdrIdx > 0 ? hdrIdx - 1 : hdrIdx;
          return row.cells[posIdx]?.rawText ?? "";
        };
        const rText = findCell(colRating);
        const pText = findCell(colPallets);
        const mText = findCell(colRent);
        const sText = findCell(colShare);
        const palletPositions = parseFlexibleNumber(pText, 1);
        const monthlyRentPerPallet = parseFlexibleNumber(mText, 1);
        const rawSh = parseFlexibleNumber(sText, 1);
        const sharePct = rawSh !== undefined ? normalizePctValue(rawSh, undefined, sText) : undefined;
        const { rating, isIg } = parseCreditRating(rText);
        if (palletPositions === undefined && sharePct === undefined && monthlyRentPerPallet === undefined && !rating) continue;
        const rowRef = { sheet: `PDF p.${tbl.page}`, address: `R${ri + 1}`, label: tText };
        tableTenants.push({
          tenant: tText,
          tenantGroup: normalizeTenantGroup(tText),
          creditRating: rating,
          isInvestmentGrade: isIg,
          palletPositions,
          monthlyRentPerPallet,
          sharePct,
          refs: [rowRef],
          palletRef: rowRef,
          rentRef: rowRef,
          shareRef: rowRef,
        });
      }
      if (tableTenants.length > 0) {
        const richness = (rows: ColdStorageTenantRow[]) =>
          rows.reduce((acc, o) => acc + 2 + (o.creditRating ? 1 : 0) + (o.palletPositions !== undefined ? 1 : 0) + (o.monthlyRentPerPallet !== undefined ? 1 : 0), 0);
        if (tenants.length === 0 || richness(tableTenants) > richness(tenants)) {
          tenants.length = 0;
          tenants.push(...tableTenants);
        }
      }
      if (brokeAtKpi < 0) continue;
      kpiStartRow = brokeAtKpi;
    }

    for (let ri = kpiStartRow; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      const label = cleanText(row.label || "");
      const key = classifyMetricLabel(label);
      if (!key || metrics[key]) continue;
      for (let ci = 0; ci < row.cells.length; ci++) {
        const cell = row.cells[ci]!;
        const cellText = cleanText(cell.rawText);
        let finalVal = Number(cell.parsed.valueMicro) / 1_000_000;
        if (isPctMetricKey(key)) {
          finalVal = normalizePctValue(finalVal, undefined, cellText);
        } else if (isUnitMetricKey(key)) {
          if (cell.scaleSource === "banner" && cell.parsed.scaleMultiplier > 1n) {
            finalVal = Number(cell.parsed.displayedValueMicro) / 1_000_000;
          }
        } else if (cell.scaleSource === "none" && tblScale > 1) {
          finalVal = finalVal * tblScale;
        }
        metrics[key] = {
          value: finalVal,
          ref: { sheet: `PDF p.${tbl.page}`, address: `R${ri + 1}C${ci + 1}`, label },
          label,
          raw: cellText,
        };
        break;
      }
    }
  }

  for (const nc of pdf.narrativeClaims) {
    const ctxText = `${nc.label} ${nc.contextSnippet}`;
    const hasNeg = NEGATED_COLD_RE.test(ctxText);
    if (hasNeg) negatedAnchor = true;
    const stripped = hasNeg ? ctxText.replace(new RegExp(NEGATED_COLD_RE.source, "gi"), " ") : ctxText;
    if (COLD_ANCHOR_RE.test(stripped)) hasAnchor = true;
    const key = classifyMetricLabel(nc.label);
    if (!key || metrics[key]) continue;
    let finalVal = Number(nc.parsed.valueMicro) / 1_000_000;
    if (isPctMetricKey(key)) {
      finalVal = normalizePctValue(finalVal, undefined, nc.parsed.raw);
    } else if (isUnitMetricKey(key) && nc.parsed.scaleMultiplier > 1n) {
      finalVal = Number(nc.parsed.displayedValueMicro) / 1_000_000;
    }
    metrics[key] = {
      value: finalVal,
      ref: { sheet: `PDF p.${nc.page}`, address: "NARR", label: nc.label },
      label: nc.label,
      raw: nc.parsed.raw,
    };
  }

  return {
    hasAnchor,
    negatedAnchor,
    currency: detectedCcy ?? "USD",
    periodLabel,
    metrics,
    tenants,
    relevantSheets: new Set(["PDF"]),
    formulaErrors: [],
    staleFormulaCells: [],
    unmappedExpenseLabels: [],
    warnings,
  };
}

export function auditColdStorageInfra(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts?: ColdStorageAuditOptions,
): ColdStorageAuditReport {
  const isPdf = !isWorkbook(source);
  const parsed = isPdf ? parsePdfColdStorage(source, opts) : parseWorkbookColdStorage(source, opts);
  const m = parsed.metrics;
  const ccy = parsed.currency;
  const isUsd = ccy === "USD";
  const warnings: string[] = [...parsed.warnings];

  const domainHitCount = [...COLD_DOMAIN_KEYS].filter((k) => m[k] !== undefined).length;
  if (!parsed.hasAnchor || (domainHitCount === 0 && parsed.tenants.length === 0)) {
    return {
      engineVersion: CROSSFOOT_VERSION,
      sourceName: source.fileName,
      sourceKind: isPdf ? "PDF" : "XLSX",
      currency: ccy,
      periodLabel: parsed.periodLabel,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      watchCount: 0,
      failCount: 0,
      metrics: { coldStorageScore: 0, coldStorageGrade: "F" },
      tenants: [],
      checks: [],
      warnings: [
        parsed.negatedAnchor && !parsed.hasAnchor
          ? "Document explicitly indicates non-cold-storage / non-refrigerated assets; Cold-Storage Infrastructure audit skipped."
          : "No Cold-Storage / Refrigerated Warehouse CMBS or Infrastructure anchor & domain metrics detected.",
      ],
      summary: "INCOMPLETE — No Cold-Storage Infrastructure schedule detected.",
    };
  }

  const minOccPct = opts?.minOccupancyPct ?? 82.0;
  const failOccPct = Math.min(minOccPct, Math.max(40.0, minOccPct - 12.0));
  const minStorageSharePct = opts?.minStorageSharePct ?? 40.0;
  const failStorageSharePct = Math.min(minStorageSharePct, Math.max(15.0, minStorageSharePct - 15.0));
  const minNoiMarginPct = opts?.minNoiMarginPct ?? 35.0;
  const failNoiMarginPct = Math.min(minNoiMarginPct, Math.max(10.0, minNoiMarginPct - 13.0));
  const maxPowerPct = opts?.maxPowerCostPct ?? 18.0;
  const failPowerPct = Math.max(maxPowerPct, Math.min(45.0, maxPowerPct + 7.0));
  const maxPowerKwh = opts?.maxPowerKwhPallet ?? 450;
  const failPowerKwh = maxPowerKwh + 250;
  const maxLtvPct = opts?.maxLtvPct ?? 65.0;
  const failLtvPct = Math.max(maxLtvPct, Math.min(92.0, maxLtvPct + 10.0));
  const minDyPct = opts?.minDebtYieldPct ?? 9.5;
  const failDyPct = Math.min(minDyPct, Math.max(4.0, minDyPct - 1.5));
  const minDscr = opts?.minDscr ?? 1.45;
  const watchTrapDscr = Math.min(minDscr, 1.35);
  const failDscr = Math.min(minDscr, Math.max(1.0, Math.min(minDscr - 0.25, 1.2)));
  const minDsraMos = opts?.minDsraMonths ?? 6.0;
  const failDsraMos = Math.min(minDsraMos, Math.max(1.0, minDsraMos - 3.0));
  const minWaltYrs = opts?.minWaltYrs ?? 3.0;
  const failWaltYrs = Math.min(minWaltYrs, Math.max(0.5, minWaltYrs - 1.5));
  const minFixedPct = opts?.minFixedCommitPct ?? 50.0;
  const failFixedPct = Math.min(minFixedPct, Math.max(15.0, minFixedPct - 20.0));
  const minIgPct = opts?.minIgTenantPct ?? 60.0;
  const failIgPct = Math.min(minIgPct, Math.max(15.0, minIgPct - 25.0));
  const maxTenantConc = opts?.maxTenantConcPct ?? 15.0;
  const failTenantConc = Math.max(maxTenantConc, Math.min(50.0, maxTenantConc + 10.0));

  const baseMat = opts?.materialityAbs ?? 10_000;
  const moneyTol = (refVal: number): number => (baseMat === 0 ? 1e-4 : Math.max(baseMat, Math.abs(refVal) * 0.01));

  const checks: ColdStorageCheck[] = [];

  // COLD-ERR
  if (parsed.formulaErrors.length > 0 || parsed.staleFormulaCells.length > 0) {
    const errRefs = parsed.formulaErrors.slice(0, 6).map((e) => ({ sheet: e.sheet, address: e.address, label: e.code }));
    const staleRefs = parsed.staleFormulaCells.slice(0, 6).map((e) => ({ sheet: e.sheet, address: e.address, label: "Stale Cache" }));
    checks.push({
      id: "COLD-ERR",
      category: "Formula & Integrity Gate",
      title: "Cold-Storage Workbook Formula Error & Stale Cache Gate",
      status: parsed.formulaErrors.length > 0 ? "FAIL" : "WATCH",
      expected: "0 formula errors & 0 stale cached formulas",
      actual: `${parsed.formulaErrors.length} error(s), ${parsed.staleFormulaCells.length} stale`,
      detail:
        parsed.formulaErrors.length > 0
          ? `Found ${parsed.formulaErrors.length} formula error(s) in cold-storage sheets: ${parsed.formulaErrors.slice(0, 4).map((e) => `${e.sheet}!${e.address} (${e.code})`).join(", ")}.`
          : `Found ${parsed.staleFormulaCells.length} stale cached formula cell(s) in cold-storage sheets.`,
      refs: [...errRefs, ...staleRefs].slice(0, 6),
    });
  }

  // COLD-NEG
  const negViolations: Array<{ label: string; value: number; ref: ColdStorageCellRef }> = [];
  const mustBeNonNeg: MetricKey[] = [
    "totalPalletPositions",
    "occupiedPallets",
    "vacantPallets",
    "physicalOccupancyPct",
    "economicOccupancyPct",
    "annualThroughputTurns",
    "avgMonthlyRentPerPallet",
    "storageRevenue",
    "handlingServicesRevenue",
    "transportationRevenue",
    "totalRevenue",
    "storageRevenueSharePct",
    "refrigerationPowerCost",
    "warehouseLaborExpense",
    "facilityMaintExpense",
    "propertyTaxInsuranceExpense",
    "totalOperatingExpenses",
    "maintenanceCapex",
    "powerIntensityKwhPerPallet",
    "totalPowerKwh",
    "powerCostToRevPct",
    "appraisedValue",
    "impliedCapRatePct",
    "valuePerPallet",
    "totalDebt",
    "ltvPct",
    "debtYieldPct",
    "annualDebtService",
    "dsraBalance",
    "dsraMonths",
    "contractWaltYrs",
    "fixedCommitmentPct",
  ];
  for (const k of mustBeNonNeg) {
    const ext = m[k];
    if (ext && ext.value < 0) negViolations.push({ label: ext.label, value: ext.value, ref: ext.ref });
  }
  for (const o of parsed.tenants) {
    const baseRef = o.refs[0] ?? { sheet: "Tenants", address: "A1", label: o.tenant };
    if (o.palletPositions !== undefined && o.palletPositions < 0) negViolations.push({ label: `${o.tenant} Pallets`, value: o.palletPositions, ref: o.palletRef ?? baseRef });
    if (o.monthlyRentPerPallet !== undefined && o.monthlyRentPerPallet < 0) negViolations.push({ label: `${o.tenant} Monthly Rent`, value: o.monthlyRentPerPallet, ref: o.rentRef ?? baseRef });
    if (o.sharePct !== undefined && o.sharePct < 0) negViolations.push({ label: `${o.tenant} Share (%)`, value: o.sharePct, ref: o.shareRef ?? baseRef });
  }
  if (negViolations.length > 0) {
    checks.push({
      id: "COLD-NEG",
      category: "Formula & Integrity Gate",
      title: "Cold-Storage Non-Negativity Integrity Gate",
      status: "FAIL",
      expected: "All pallet, occupancy, revenue, power, OpEx, valuation, debt & reserve metrics >= 0",
      actual: `${negViolations.length} negative metric(s)`,
      detail: `Impossible negative values detected: ${negViolations.slice(0, 4).map((v) => `${v.label} = ${v.value}`).join("; ")}.`,
      refs: negViolations.slice(0, 6).map((v) => v.ref),
    });
  }

  const totalPallets = m.totalPalletPositions?.value;
  const occPallets = m.occupiedPallets?.value;
  const vacPallets = m.vacantPallets?.value;
  const computedPhysOcc =
    totalPallets !== undefined && totalPallets > 0 && occPallets !== undefined ? (occPallets / totalPallets) * 100 : undefined;
  const effPhysOcc = m.physicalOccupancyPct?.value ?? computedPhysOcc;
  const effEconOcc = m.economicOccupancyPct?.value ?? effPhysOcc;
  const effBilledPallets =
    totalPallets !== undefined && effEconOcc !== undefined
      ? (totalPallets * effEconOcc) / 100
      : occPallets;

  // COLD-01A: Pallet Capacity Rollforward, Physical & Economic Occupancy & Throughput Turns
  if (totalPallets !== undefined || effPhysOcc !== undefined || effEconOcc !== undefined || m.annualThroughputTurns !== undefined) {
    const refs = [
      m.totalPalletPositions?.ref,
      m.occupiedPallets?.ref,
      m.vacantPallets?.ref,
      m.physicalOccupancyPct?.ref,
      m.economicOccupancyPct?.ref,
      m.annualThroughputTurns?.ref,
    ].filter((x): x is ColdStorageCellRef => Boolean(x));
    const issues: string[] = [];
    let status: ColdStorageCheckStatus = "PASS";

    if (totalPallets !== undefined && totalPallets <= 0) {
      status = "FAIL";
      issues.push("Total pallet positions must be > 0");
    }
    if (totalPallets !== undefined && occPallets !== undefined && occPallets > totalPallets + 1e-6) {
      status = "FAIL";
      issues.push(`Occupied pallets (${fmtPallets(occPallets)}) exceed total positions (${fmtPallets(totalPallets)})`);
    }
    if (totalPallets !== undefined && occPallets !== undefined && vacPallets !== undefined) {
      if (Math.abs(occPallets + vacPallets - totalPallets) > Math.max(5, totalPallets * 0.005)) {
        status = "FAIL";
        issues.push(`Occupied (${fmtPallets(occPallets)}) + Vacant (${fmtPallets(vacPallets)}) ≠ Total Pallets (${fmtPallets(totalPallets)})`);
      }
    }
    if (computedPhysOcc !== undefined && m.physicalOccupancyPct !== undefined && Math.abs(m.physicalOccupancyPct.value - computedPhysOcc) > 1.0) {
      status = "FAIL";
      issues.push(`Reported physical occupancy (${fmtPct(m.physicalOccupancyPct.value, 1)}) ≠ Occupied / Total (${fmtPct(computedPhysOcc, 1)})`);
    }
    if (effPhysOcc !== undefined && m.economicOccupancyPct !== undefined && m.economicOccupancyPct.value + 0.5 < effPhysOcc) {
      if (status === "PASS") status = "WATCH";
      issues.push(`Economic occupancy (${fmtPct(m.economicOccupancyPct.value, 1)}) below physical occupancy (${fmtPct(effPhysOcc, 1)}) — verify unbilled pallet leakage`);
    }
    if (effEconOcc !== undefined) {
      if (effEconOcc > 105.0 || effEconOcc < failOccPct) {
        status = "FAIL";
        issues.push(`Economic occupancy (${fmtPct(effEconOcc, 1)}) breaches cold-storage floor (${failOccPct.toFixed(0)}%–105%)`);
      } else if (effEconOcc < minOccPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Economic occupancy (${fmtPct(effEconOcc, 1)}) below institutional benchmark ${fmtPct(minOccPct, 1)}`);
      }
    }
    if (m.annualThroughputTurns !== undefined && (m.annualThroughputTurns.value < 2.0 || m.annualThroughputTurns.value > 60.0)) {
      if (status === "PASS") status = "WATCH";
      issues.push(`Annual throughput turns (${m.annualThroughputTurns.value.toFixed(1)}x) outside typical 2x–60x cold-chain band`);
    }

    checks.push({
      id: "COLD-01A",
      category: "Pallet Occupancy, Throughput & Storage Revenue Tie",
      title: "Pallet Position Rollforward, Physical/Economic Occupancy & Throughput",
      status,
      expected: `Econ Occ >= ${fmtPct(minOccPct, 1)} · Occupied + Vacant = Total Pallets`,
      actual: `${fmtPallets(totalPallets)} · Phys ${fmtPct(effPhysOcc, 1)} · Econ ${fmtPct(effEconOcc, 1)} · Turns ${fmtMult(m.annualThroughputTurns?.value, 1)}`,
      detail:
        issues.length === 0
          ? `Pallet capacity (${fmtPallets(totalPallets)}, ${fmtPct(effEconOcc, 1)} economic occupancy) reconciles cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // COLD-01B: Storage Rent, Handling/Services Revenue Tie & Sticky Storage Share
  const monthlyRent = m.avgMonthlyRentPerPallet?.value;
  const computedStorageRev =
    effBilledPallets !== undefined && monthlyRent !== undefined ? effBilledPallets * monthlyRent * 12 : undefined;
  const effStorageRev = m.storageRevenue?.value ?? computedStorageRev;
  const handlingRev = m.handlingServicesRevenue?.value;
  const transportRev = m.transportationRevenue?.value ?? 0;
  const computedTotalRev =
    effStorageRev !== undefined && handlingRev !== undefined ? effStorageRev + handlingRev + transportRev : undefined;
  const effTotalRev = m.totalRevenue?.value ?? computedTotalRev;
  const computedStorageShare =
    effStorageRev !== undefined && effTotalRev !== undefined && effTotalRev > 0 ? (effStorageRev / effTotalRev) * 100 : undefined;
  const effStorageShare = m.storageRevenueSharePct?.value ?? computedStorageShare;

  if (effStorageRev !== undefined || effTotalRev !== undefined || effStorageShare !== undefined) {
    const refs = [
      m.avgMonthlyRentPerPallet?.ref,
      m.storageRevenue?.ref,
      m.handlingServicesRevenue?.ref,
      m.transportationRevenue?.ref,
      m.totalRevenue?.ref,
      m.storageRevenueSharePct?.ref,
    ].filter((x): x is ColdStorageCellRef => Boolean(x));
    const issues: string[] = [];
    let status: ColdStorageCheckStatus = "PASS";

    if (computedStorageRev !== undefined && m.storageRevenue !== undefined) {
      const altPhysStorage = occPallets !== undefined && monthlyRent !== undefined ? occPallets * monthlyRent * 12 : undefined;
      const matchesEcon = Math.abs(m.storageRevenue.value - computedStorageRev) <= moneyTol(computedStorageRev);
      const matchesPhys = altPhysStorage !== undefined && Math.abs(m.storageRevenue.value - altPhysStorage) <= moneyTol(altPhysStorage);
      if (!matchesEcon && !matchesPhys) {
        status = "FAIL";
        issues.push(`Storage Revenue (${fmtMoney(m.storageRevenue.value, ccy)}) ≠ Billed Pallets × Monthly Rent × 12 (${fmtMoney(computedStorageRev, ccy)})`);
      }
    }
    if (computedTotalRev !== undefined && m.totalRevenue !== undefined) {
      if (Math.abs(m.totalRevenue.value - computedTotalRev) > moneyTol(computedTotalRev)) {
        status = "FAIL";
        issues.push(`Total Revenue (${fmtMoney(m.totalRevenue.value, ccy)}) ≠ Storage + Handling + Transport (${fmtMoney(computedTotalRev, ccy)})`);
      }
    }
    if (computedStorageShare !== undefined && m.storageRevenueSharePct !== undefined && Math.abs(m.storageRevenueSharePct.value - computedStorageShare) > 1.0) {
      status = "FAIL";
      issues.push(`Reported Storage Share (${fmtPct(m.storageRevenueSharePct.value, 1)}) ≠ Storage / Total Rev (${fmtPct(computedStorageShare, 1)})`);
    }
    if (effStorageRev !== undefined && effTotalRev !== undefined && effStorageRev > effTotalRev + moneyTol(effTotalRev)) {
      status = "FAIL";
      issues.push(`Storage Revenue (${fmtMoney(effStorageRev, ccy)}) exceeds Total Revenue (${fmtMoney(effTotalRev, ccy)})`);
    }
    if (effStorageShare !== undefined) {
      if (effStorageShare > 100.5) {
        status = "FAIL";
        issues.push(`Storage revenue share (${fmtPct(effStorageShare, 1)}) exceeds 100.0%`);
      } else if (effStorageShare < failStorageSharePct) {
        status = "FAIL";
        issues.push(`Storage revenue share (${fmtPct(effStorageShare, 1)}) below infrastructure floor ${fmtPct(failStorageSharePct, 1)}`);
      } else if (effStorageShare < minStorageSharePct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Storage revenue share (${fmtPct(effStorageShare, 1)}) below ${fmtPct(minStorageSharePct, 1)} sticky-rent target`);
      }
    }

    checks.push({
      id: "COLD-01B",
      category: "Pallet Occupancy, Throughput & Storage Revenue Tie",
      title: "Storage Rent, Handling Services Revenue Tie & Sticky Storage Mix",
      status,
      expected: `Total Rev = Storage + Handling + Transport · Storage Share >= ${fmtPct(minStorageSharePct, 1)}`,
      actual: `Storage ${fmtMoney(effStorageRev, ccy)} (${fmtPct(effStorageShare, 1)}) · Handling ${fmtMoney(handlingRev, ccy)} · Total ${fmtMoney(effTotalRev, ccy)}`,
      detail:
        issues.length === 0
          ? `Cold-storage revenue (${fmtMoney(effTotalRev, ccy)}, ${fmtPct(effStorageShare, 1)} recurring storage base) reconciles cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // COLD-02A: Refrigeration Power Intensity, OpEx Bridge, NOI Margin & Maintenance CapEx/AFFO
  const opParts = [
    m.refrigerationPowerCost?.value,
    m.warehouseLaborExpense?.value,
    m.facilityMaintExpense?.value,
    m.propertyTaxInsuranceExpense?.value,
  ].filter((x): x is number => x !== undefined);
  const computedOpex = opParts.length >= 2 ? opParts.reduce((a, b) => a + b, 0) : undefined;
  const effOpex = m.totalOperatingExpenses?.value ?? (opParts.length > 0 ? opParts.reduce((a, b) => a + b, 0) : undefined);
  const computedNoi = effTotalRev !== undefined && effOpex !== undefined ? effTotalRev - effOpex : undefined;
  const effNoi = m.noi?.value ?? computedNoi;
  const computedNoiMargin =
    effNoi !== undefined && effTotalRev !== undefined && effTotalRev > 0 ? (effNoi / effTotalRev) * 100 : undefined;
  const effNoiMargin = m.noiMarginPct?.value ?? computedNoiMargin;
  const computedPowerPct =
    m.refrigerationPowerCost !== undefined && effTotalRev !== undefined && effTotalRev > 0
      ? (m.refrigerationPowerCost.value / effTotalRev) * 100
      : undefined;
  const effPowerPct = m.powerCostToRevPct?.value ?? computedPowerPct;
  const effPowerKwh =
    m.powerIntensityKwhPerPallet?.value ??
    (m.totalPowerKwh !== undefined && totalPallets !== undefined && totalPallets > 0
      ? m.totalPowerKwh.value / totalPallets
      : undefined);
  const effAffo = m.affo?.value ?? (effNoi !== undefined && m.maintenanceCapex !== undefined ? effNoi - m.maintenanceCapex.value : undefined);

  if (effOpex !== undefined || effNoi !== undefined || effPowerPct !== undefined || effPowerKwh !== undefined) {
    const refs = [
      m.refrigerationPowerCost?.ref,
      m.warehouseLaborExpense?.ref,
      m.facilityMaintExpense?.ref,
      m.propertyTaxInsuranceExpense?.ref,
      m.totalOperatingExpenses?.ref,
      m.noi?.ref,
      m.maintenanceCapex?.ref,
      m.affo?.ref,
      m.powerIntensityKwhPerPallet?.ref,
      m.totalPowerKwh?.ref,
    ].filter((x): x is ColdStorageCellRef => Boolean(x));
    const issues: string[] = [];
    let status: ColdStorageCheckStatus = "PASS";

    if (m.totalOperatingExpenses !== undefined && opParts.length === 1 && opParts[0]! > m.totalOperatingExpenses.value + moneyTol(m.totalOperatingExpenses.value)) {
      status = "FAIL";
      issues.push(`Operating expense line (${fmtMoney(opParts[0], ccy)}) exceeds Total OpEx (${fmtMoney(m.totalOperatingExpenses.value, ccy)})`);
    }
    if (m.totalOperatingExpenses !== undefined && computedOpex !== undefined) {
      if (Math.abs(m.totalOperatingExpenses.value - computedOpex) > moneyTol(computedOpex)) {
        if (parsed.unmappedExpenseLabels.length > 0 && m.totalOperatingExpenses.value > computedOpex) {
          if (status === "PASS") status = "WATCH";
          const note = `Additional warehouse expenses (${parsed.unmappedExpenseLabels.slice(0, 3).join(", ")}) account for ${fmtMoney(m.totalOperatingExpenses.value - computedOpex, ccy)}`;
          issues.push(note);
          warnings.push(`${note}.`);
        } else {
          status = "FAIL";
          issues.push(`Total OpEx (${fmtMoney(m.totalOperatingExpenses.value, ccy)}) ≠ Power + Labor + Maint + Tax/Ins (${fmtMoney(computedOpex, ccy)})`);
        }
      }
    }
    if (computedNoi !== undefined && m.noi !== undefined && Math.abs(m.noi.value - computedNoi) > moneyTol(computedNoi)) {
      status = "FAIL";
      issues.push(`Reported NOI (${fmtMoney(m.noi.value, ccy)}) ≠ Total Revenue − Total OpEx (${fmtMoney(computedNoi, ccy)})`);
    }
    if (computedNoiMargin !== undefined && m.noiMarginPct !== undefined && Math.abs(m.noiMarginPct.value - computedNoiMargin) > 1.0) {
      status = "FAIL";
      issues.push(`Reported NOI Margin (${fmtPct(m.noiMarginPct.value, 1)}) ≠ NOI / Total Rev (${fmtPct(computedNoiMargin, 1)})`);
    }
    if (effNoiMargin !== undefined) {
      if (effNoiMargin < failNoiMarginPct) {
        status = "FAIL";
        issues.push(`NOI margin (${fmtPct(effNoiMargin, 1)}) breaches cold-storage floor ${fmtPct(failNoiMarginPct, 1)}`);
      } else if (effNoiMargin < minNoiMarginPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`NOI margin (${fmtPct(effNoiMargin, 1)}) below ${fmtPct(minNoiMarginPct, 1)} institutional target`);
      }
    }
    if (computedPowerPct !== undefined && m.powerCostToRevPct !== undefined && Math.abs(m.powerCostToRevPct.value - computedPowerPct) > 1.0) {
      status = "FAIL";
      issues.push(`Reported Power/Rev (${fmtPct(m.powerCostToRevPct.value, 1)}) ≠ Power Cost / Total Rev (${fmtPct(computedPowerPct, 1)})`);
    }
    if (effPowerPct !== undefined) {
      if (effPowerPct > failPowerPct) {
        status = "FAIL";
        issues.push(`Refrigeration power burden (${fmtPct(effPowerPct, 1)}) exceeds ${fmtPct(failPowerPct, 1)} ceiling`);
      } else if (effPowerPct > maxPowerPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Refrigeration power burden (${fmtPct(effPowerPct, 1)}) above ${fmtPct(maxPowerPct, 1)} benchmark`);
      }
    }
    if (effPowerKwh !== undefined) {
      if (effPowerKwh > failPowerKwh) {
        status = "FAIL";
        issues.push(`Refrigeration intensity (${effPowerKwh.toFixed(0)} kWh/pallet-yr) exceeds ${failPowerKwh} thermal-leakage ceiling`);
      } else if (effPowerKwh > maxPowerKwh) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Refrigeration intensity (${effPowerKwh.toFixed(0)} kWh/pallet-yr) above ${maxPowerKwh} target`);
      }
    }
    if (effNoi !== undefined && m.maintenanceCapex !== undefined && m.affo !== undefined) {
      const impliedAffo = effNoi - m.maintenanceCapex.value;
      const impliedLeveredAffo = m.annualDebtService !== undefined ? impliedAffo - m.annualDebtService.value : undefined;
      const matchesUnlev = Math.abs(m.affo.value - impliedAffo) <= moneyTol(impliedAffo);
      const matchesLev = impliedLeveredAffo !== undefined && Math.abs(m.affo.value - impliedLeveredAffo) <= moneyTol(impliedLeveredAffo);
      if (!matchesUnlev && !matchesLev) {
        status = "FAIL";
        issues.push(`Reported AFFO (${fmtMoney(m.affo.value, ccy)}) ≠ NOI − Maint CapEx (${fmtMoney(impliedAffo, ccy)})`);
      }
    }

    checks.push({
      id: "COLD-02A",
      category: "Refrigeration Power, NOI/AFFO Bridge & CMBS Valuation",
      title: "Refrigeration Power Intensity, Operating Cost Bridge, NOI & AFFO",
      status,
      expected: `NOI = Rev − OpEx · Margin >= ${fmtPct(minNoiMarginPct, 1)} · Power <= ${fmtPct(maxPowerPct, 1)} · <= ${maxPowerKwh} kWh/pallet-yr`,
      actual: `NOI ${fmtMoney(effNoi, ccy)} (${fmtPct(effNoiMargin, 1)}) · Power ${fmtPct(effPowerPct, 1)} · ${effPowerKwh !== undefined ? `${effPowerKwh.toFixed(0)} kWh/plt` : "—"} · AFFO ${fmtMoney(effAffo, ccy)}`,
      detail:
        issues.length === 0
          ? `Refrigeration power (${fmtPct(effPowerPct, 1)} of rev), NOI (${fmtMoney(effNoi, ccy)}, ${fmtPct(effNoiMargin, 1)} margin) and AFFO (${fmtMoney(effAffo, ccy)}) reconcile cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // COLD-02B: Appraised Valuation, Cap Rate, LTV & Debt Yield
  const appVal = m.appraisedValue?.value;
  const totalDebt = m.totalDebt?.value;
  const computedCapRate = effNoi !== undefined && appVal !== undefined && appVal > 0 ? (effNoi / appVal) * 100 : undefined;
  const effCapRate = m.impliedCapRatePct?.value ?? computedCapRate;
  const computedValPerPallet = appVal !== undefined && totalPallets !== undefined && totalPallets > 0 ? appVal / totalPallets : undefined;
  const effValPerPallet = m.valuePerPallet?.value ?? computedValPerPallet;
  const computedLtv = totalDebt !== undefined && appVal !== undefined && appVal > 0 ? (totalDebt / appVal) * 100 : undefined;
  const effLtv = m.ltvPct?.value ?? computedLtv;
  const computedDy = effNoi !== undefined && totalDebt !== undefined && totalDebt > 0 ? (effNoi / totalDebt) * 100 : undefined;
  const effDy = m.debtYieldPct?.value ?? computedDy;

  if (appVal !== undefined || totalDebt !== undefined || effLtv !== undefined || effDy !== undefined) {
    const refs = [
      m.appraisedValue?.ref,
      m.impliedCapRatePct?.ref,
      m.valuePerPallet?.ref,
      m.totalDebt?.ref,
      m.ltvPct?.ref,
      m.debtYieldPct?.ref,
    ].filter((x): x is ColdStorageCellRef => Boolean(x));
    const issues: string[] = [];
    let status: ColdStorageCheckStatus = "PASS";

    if (computedValPerPallet !== undefined && m.valuePerPallet !== undefined) {
      const pTol = baseMat === 0 ? 1e-4 : Math.max(50, computedValPerPallet * 0.015);
      if (Math.abs(m.valuePerPallet.value - computedValPerPallet) > pTol) {
        status = "FAIL";
        issues.push(`Value/Pallet (${fmtMoney(m.valuePerPallet.value, ccy)}) ≠ Appraised Value / Pallets (${fmtMoney(computedValPerPallet, ccy)})`);
      }
    }
    if (computedCapRate !== undefined && m.impliedCapRatePct !== undefined && Math.abs(m.impliedCapRatePct.value - computedCapRate) > 0.35) {
      status = "FAIL";
      issues.push(`Reported Cap Rate (${fmtPct(m.impliedCapRatePct.value, 2)}) ≠ NOI / Appraised Value (${fmtPct(computedCapRate, 2)})`);
    }
    if (computedLtv !== undefined && m.ltvPct !== undefined && Math.abs(m.ltvPct.value - computedLtv) > 1.0) {
      status = "FAIL";
      issues.push(`Reported LTV (${fmtPct(m.ltvPct.value, 1)}) ≠ Total Debt / Appraised Value (${fmtPct(computedLtv, 1)})`);
    }
    if (computedDy !== undefined && m.debtYieldPct !== undefined && Math.abs(m.debtYieldPct.value - computedDy) > 0.35) {
      status = "FAIL";
      issues.push(`Reported Debt Yield (${fmtPct(m.debtYieldPct.value, 2)}) ≠ NOI / Total Debt (${fmtPct(computedDy, 2)})`);
    }
    if (effLtv !== undefined) {
      if (effLtv > failLtvPct) {
        status = "FAIL";
        issues.push(`CMBS LTV (${fmtPct(effLtv, 1)}) breaches hard ceiling ${fmtPct(failLtvPct, 1)}`);
      } else if (effLtv > maxLtvPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`CMBS LTV (${fmtPct(effLtv, 1)}) exceeds institutional target ${fmtPct(maxLtvPct, 1)}`);
      }
    }
    if (effDy !== undefined) {
      if (effDy < failDyPct) {
        status = "FAIL";
        issues.push(`Debt Yield (${fmtPct(effDy, 2)}) breaches CMBS floor ${fmtPct(failDyPct, 1)}`);
      } else if (effDy < minDyPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Debt Yield (${fmtPct(effDy, 2)}) below ${fmtPct(minDyPct, 1)} underwriting target`);
      }
    }
    if (effValPerPallet !== undefined && (isUsd || ccy === "EUR" || ccy === "GBP")) {
      if (effValPerPallet > 15_000 || effValPerPallet < 600) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Appraised value/pallet (${fmtMoney(effValPerPallet, ccy)}) outside typical ${ccySymbol(ccy)}600–${ccySymbol(ccy)}15K cold-storage band`);
      }
    }

    checks.push({
      id: "COLD-02B",
      category: "Refrigeration Power, NOI/AFFO Bridge & CMBS Valuation",
      title: "Appraised Cold-Storage Value, Cap Rate, LTV & Debt Yield Proof",
      status,
      expected: `LTV <= ${fmtPct(maxLtvPct, 1)} · Debt Yield >= ${fmtPct(minDyPct, 1)} · Cap Rate = NOI / Value`,
      actual: `Value ${fmtMoney(appVal, ccy)} (${fmtPct(effCapRate, 2)} Cap) · Debt ${fmtMoney(totalDebt, ccy)} · LTV ${fmtPct(effLtv, 1)} · DY ${fmtPct(effDy, 2)}`,
      detail:
        issues.length === 0
          ? `Collateral appraisal (${fmtMoney(appVal, ccy)}, ${fmtPct(effCapRate, 2)} cap rate), LTV (${fmtPct(effLtv, 1)}) and Debt Yield (${fmtPct(effDy, 2)}) satisfy CMBS bounds.`
          : issues.join("; "),
      refs,
    });
  }

  // COLD-03A: CMBS / Infrastructure DSCR & Cash-Trap Trigger
  const computedDscr =
    effNoi !== undefined && m.annualDebtService !== undefined && m.annualDebtService.value > 0
      ? effNoi / m.annualDebtService.value
      : undefined;
  const effDscr = m.dscr?.value ?? computedDscr;

  if (effDscr !== undefined) {
    const refs = [m.noi?.ref, m.annualDebtService?.ref, m.dscr?.ref].filter(
      (x): x is ColdStorageCellRef => Boolean(x),
    );
    const issues: string[] = [];
    let status: ColdStorageCheckStatus = "PASS";

    if (computedDscr !== undefined && m.dscr !== undefined && Math.abs(m.dscr.value - computedDscr) > 0.05) {
      status = "FAIL";
      issues.push(`Reported DSCR (${fmtMult(m.dscr.value)}) ≠ NOI / Annual Debt Service (${fmtMult(computedDscr)})`);
    }
    if (effDscr < failDscr) {
      status = "FAIL";
      issues.push(`Cold-Storage DSCR (${fmtMult(effDscr)}) breaches CMBS default floor (< ${fmtMult(failDscr)})`);
    } else if (effDscr < minDscr) {
      if (status === "PASS") status = "WATCH";
      issues.push(
        effDscr < watchTrapDscr
          ? `Cold-Storage DSCR (${fmtMult(effDscr)}) triggers CMBS Cash-Trap (< ${fmtMult(watchTrapDscr)})`
          : `Cold-Storage DSCR (${fmtMult(effDscr)}) below ${fmtMult(minDscr)} institutional target`,
      );
    }

    checks.push({
      id: "COLD-03A",
      category: "CMBS DSCR, Contract WALT & DSRA Coverage",
      title: "CMBS / Infrastructure DSCR & Cash-Trap Covenant Proof",
      status,
      expected: `DSCR >= ${fmtMult(minDscr)} (Cash-Trap < ${fmtMult(watchTrapDscr)}, Default < ${fmtMult(failDscr)})`,
      actual: `DSCR ${fmtMult(effDscr)}`,
      detail:
        issues.length === 0
          ? `CMBS DSCR (${fmtMult(effDscr)}) clears cash-trap and default covenants cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // COLD-03B: Contract WALT, Fixed-Commitment Storage Share & DSRA
  const impliedDsraMos =
    m.dsraBalance !== undefined && m.annualDebtService !== undefined && m.annualDebtService.value > 0
      ? m.dsraBalance.value / (m.annualDebtService.value / 12)
      : undefined;
  const effDsraMos = m.dsraMonths?.value ?? impliedDsraMos;
  if (effDsraMos !== undefined || m.contractWaltYrs !== undefined || m.fixedCommitmentPct !== undefined) {
    const refs = [
      m.dsraBalance?.ref,
      m.dsraMonths?.ref,
      m.annualDebtService?.ref,
      m.contractWaltYrs?.ref,
      m.fixedCommitmentPct?.ref,
    ].filter((x): x is ColdStorageCellRef => Boolean(x));
    const issues: string[] = [];
    let status: ColdStorageCheckStatus = "PASS";

    if (m.dsraMonths !== undefined && impliedDsraMos !== undefined && Math.abs(m.dsraMonths.value - impliedDsraMos) > 0.5) {
      status = "FAIL";
      issues.push(`Funded DSRA balance (${fmtMoney(m.dsraBalance?.value, ccy)}, ${impliedDsraMos.toFixed(1)} mos) ≠ reported ${m.dsraMonths.value.toFixed(1)}-mo DSRA`);
    }
    if (effDsraMos !== undefined) {
      if (effDsraMos < failDsraMos) {
        status = "FAIL";
        issues.push(`DSRA (${effDsraMos.toFixed(1)} mos) breaches ${failDsraMos.toFixed(0)}-mo CMBS reserve floor`);
      } else if (effDsraMos < minDsraMos) {
        if (status === "PASS") status = "WATCH";
        issues.push(`DSRA (${effDsraMos.toFixed(1)} mos) below ${minDsraMos.toFixed(0)}-mo target`);
      }
    }
    if (m.contractWaltYrs !== undefined) {
      if (m.contractWaltYrs.value < failWaltYrs) {
        status = "FAIL";
        issues.push(`Customer contract WALT (${m.contractWaltYrs.value.toFixed(1)} yrs) below ${failWaltYrs.toFixed(1)}-yr rollover floor`);
      } else if (m.contractWaltYrs.value < minWaltYrs) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Customer contract WALT (${m.contractWaltYrs.value.toFixed(1)} yrs) below ${minWaltYrs.toFixed(1)}-yr benchmark`);
      }
    }
    if (m.fixedCommitmentPct !== undefined) {
      if (m.fixedCommitmentPct.value < failFixedPct) {
        status = "FAIL";
        issues.push(`Fixed-commitment share (${fmtPct(m.fixedCommitmentPct.value, 1)}) below ${fmtPct(failFixedPct, 1)} contract floor`);
      } else if (m.fixedCommitmentPct.value < minFixedPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Fixed-commitment share (${fmtPct(m.fixedCommitmentPct.value, 1)}) below ${fmtPct(minFixedPct, 1)} target`);
      }
    }

    checks.push({
      id: "COLD-03B",
      category: "CMBS DSCR, Contract WALT & DSRA Coverage",
      title: "Customer Contract WALT, Fixed-Commitment Storage & DSRA Reserve",
      status,
      expected: `DSRA >= ${minDsraMos.toFixed(0)} mos · WALT >= ${minWaltYrs.toFixed(1)} yrs · Fixed Commit >= ${fmtPct(minFixedPct, 1)}`,
      actual: `DSRA ${effDsraMos !== undefined ? `${effDsraMos.toFixed(1)} mos` : "—"} · WALT ${m.contractWaltYrs !== undefined ? `${m.contractWaltYrs.value.toFixed(1)} yrs` : "—"} · Fixed ${fmtPct(m.fixedCommitmentPct?.value, 1)}`,
      detail:
        issues.length === 0
          ? `Liquidity reserve (${effDsraMos !== undefined ? `${effDsraMos.toFixed(1)} mos DSRA` : "—"}), WALT (${m.contractWaltYrs !== undefined ? `${m.contractWaltYrs.value.toFixed(1)} yrs` : "—"}) and fixed commitments (${fmtPct(m.fixedCommitmentPct?.value, 1)}) clear underwriting standards.`
          : issues.join("; "),
      refs,
    });
  }

  // COLD-04A: Food-Processor & Grocer Tenant Credit Quality (IG Mix) & Subsidiary-Normalized Single-Tenant Concentration
  const tenants = parsed.tenants;
  let igTenantSharePct: number | undefined;
  let maxTenantSharePct: number | undefined;
  let maxTenantName: string | undefined;

  if (tenants.length > 0) {
    const issues: string[] = [];
    let status: ColdStorageCheckStatus = "PASS";
    const refs: ColdStorageCellRef[] = [];

    const palletRows = tenants.filter((o) => o.palletPositions !== undefined);
    const sumPallets = palletRows.reduce((s, o) => s + (o.palletPositions ?? 0), 0);
    const shareRowsAll = tenants.every((o) => o.sharePct !== undefined);
    const sumShare = shareRowsAll ? tenants.reduce((s, o) => s + (o.sharePct ?? 0), 0) : 0;
    const usePalletWeights = palletRows.length === tenants.length && sumPallets > 0;

    if (usePalletWeights && totalPallets !== undefined && sumPallets > totalPallets * 1.02) {
      status = "FAIL";
      issues.push(`Tenant schedule pallets (${fmtPallets(sumPallets)}) exceed total warehouse capacity (${fmtPallets(totalPallets)})`);
    }
    if (shareRowsAll && sumShare > 101.5) {
      status = "FAIL";
      issues.push(`Tenant schedule shares (${fmtPct(sumShare, 1)}) exceed 100.0%`);
    }

    const groups = new Map<string, { label: string; weight: number; igWeight: number; refs: ColdStorageCellRef[] }>();
    let totalWeight = 0;
    let totalIg = 0;
    let totalRated = 0;
    const baseDenom =
      shareRowsAll && sumShare > 0
        ? sumShare <= 101.5
          ? 100
          : sumShare
        : usePalletWeights && totalPallets !== undefined && totalPallets >= sumPallets
          ? totalPallets
          : usePalletWeights
            ? sumPallets
            : tenants.length;
    if (!(shareRowsAll && sumShare > 0) && usePalletWeights && totalPallets === undefined) {
      warnings.push("Total pallet capacity omitted; tenant concentrations are weighted against listed tenant pallets only.");
    }

    for (const o of tenants) {
      const w =
        shareRowsAll && sumShare > 0
          ? (o.sharePct! / baseDenom) * 100
          : usePalletWeights
            ? (o.palletPositions! / baseDenom) * 100
            : 100 / tenants.length;
      totalWeight += w;
      const g = groups.get(o.tenantGroup) ?? { label: o.tenant, weight: 0, igWeight: 0, refs: [] };
      g.weight += w;
      if (o.isInvestmentGrade !== undefined) {
        totalRated += w;
        if (o.isInvestmentGrade) {
          g.igWeight += w;
          totalIg += w;
        }
      }
      g.refs.push(...o.refs);
      groups.set(o.tenantGroup, g);
    }

    const anyRated = totalRated > 0;
    if (anyRated && totalWeight > 0) igTenantSharePct = (totalIg / totalWeight) * 100;

    let topGroup: { label: string; share: number; refs: ColdStorageCellRef[] } | undefined;
    for (const g of groups.values()) {
      if (!topGroup || g.weight > topGroup.share) topGroup = { label: g.label, share: g.weight, refs: g.refs };
    }

    if (topGroup) {
      maxTenantSharePct = topGroup.share;
      maxTenantName = topGroup.label;
      refs.push(...topGroup.refs.slice(0, 4));

      if (!anyRated) {
        if (status === "PASS") status = "WATCH";
        issues.push("Tenant credit ratings missing — verify IG food-processor/grocer mix");
      } else if (igTenantSharePct !== undefined) {
        if (igTenantSharePct < failIgPct) {
          status = "FAIL";
          issues.push(`IG tenant mix (${fmtPct(igTenantSharePct, 1)}) below hard floor ${fmtPct(failIgPct, 1)}`);
        } else if (igTenantSharePct < minIgPct) {
          if (status === "PASS") status = "WATCH";
          issues.push(`IG tenant mix (${fmtPct(igTenantSharePct, 1)}) below target ${fmtPct(minIgPct, 1)}`);
        }
      }
      if (topGroup.share > failTenantConc) {
        status = "FAIL";
        issues.push(`Single-tenant group (${topGroup.label} at ${fmtPct(topGroup.share, 1)}) breaches ${fmtPct(failTenantConc, 1)} concentration cap`);
      } else if (topGroup.share > maxTenantConc) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Single-tenant group (${topGroup.label} at ${fmtPct(topGroup.share, 1)}) exceeds ${fmtPct(maxTenantConc, 1)} target`);
      }
    }

    checks.push({
      id: "COLD-04A",
      category: "Tenant Credit Quality & Concentration",
      title: "Food-Processor / Grocer IG Mix & Subsidiary-Normalized Single-Tenant Cap",
      status,
      expected: `IG >= ${fmtPct(minIgPct, 1)} · Top Tenant <= ${fmtPct(maxTenantConc, 1)}`,
      actual: `IG ${igTenantSharePct !== undefined ? fmtPct(igTenantSharePct, 1) : "—"} · Top ${maxTenantName ?? "—"} (${fmtPct(maxTenantSharePct, 1)})`,
      detail:
        issues.length === 0
          ? `Diversified cold-chain customer base (${fmtPct(igTenantSharePct, 1)} IG, top tenant ${maxTenantName ?? "—"} at ${fmtPct(maxTenantSharePct, 1)}) clears concentration limits.`
          : issues.join("; "),
      refs: refs.slice(0, 6),
    });
  }

  if (checks.length === 0) {
    return {
      engineVersion: CROSSFOOT_VERSION,
      sourceName: source.fileName,
      sourceKind: isPdf ? "PDF" : "XLSX",
      currency: ccy,
      periodLabel: parsed.periodLabel,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      watchCount: 0,
      failCount: 0,
      metrics: { coldStorageScore: 0, coldStorageGrade: "F" },
      tenants,
      checks: [],
      warnings: ["Detected Cold-Storage anchor but insufficient quantitative metrics to execute deterministic checks."],
      summary: "INCOMPLETE — Insufficient Cold-Storage Infrastructure metrics extracted.",
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const watchCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  let score = Math.max(0, Math.min(100, 100 - failCount * 20 - watchCount * 8));
  if (failCount > 0) score = Math.min(score, 40);
  const grade: ColdStorageMetrics["coldStorageGrade"] =
    score >= 95 ? "A+" : score >= 85 ? "A" : score >= 75 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  const overallStatus: ColdStorageOverallStatus = failCount > 0 ? "FAIL" : watchCount > 0 ? "WATCH" : "PASS";

  const metricsOut: ColdStorageMetrics = {
    totalPalletPositions: totalPallets,
    occupiedPallets: occPallets,
    vacantPallets: vacPallets,
    physicalOccupancyPct: effPhysOcc,
    economicOccupancyPct: effEconOcc,
    annualThroughputTurns: m.annualThroughputTurns?.value,
    avgMonthlyRentPerPallet: monthlyRent,
    storageRevenue: effStorageRev,
    handlingServicesRevenue: handlingRev,
    transportationRevenue: m.transportationRevenue?.value,
    totalRevenue: effTotalRev,
    storageRevenueSharePct: effStorageShare,
    refrigerationPowerCost: m.refrigerationPowerCost?.value,
    warehouseLaborExpense: m.warehouseLaborExpense?.value,
    facilityMaintExpense: m.facilityMaintExpense?.value,
    propertyTaxInsuranceExpense: m.propertyTaxInsuranceExpense?.value,
    totalOperatingExpenses: effOpex,
    noi: effNoi,
    noiMarginPct: effNoiMargin,
    maintenanceCapex: m.maintenanceCapex?.value,
    affo: effAffo,
    powerIntensityKwhPerPallet: effPowerKwh,
    powerCostToRevPct: effPowerPct,
    appraisedValue: appVal,
    impliedCapRatePct: effCapRate,
    valuePerPallet: effValPerPallet,
    totalDebt,
    ltvPct: effLtv,
    debtYieldPct: effDy,
    annualDebtService: m.annualDebtService?.value,
    dscr: effDscr,
    dsraBalance: m.dsraBalance?.value,
    dsraMonths: effDsraMos,
    contractWaltYrs: m.contractWaltYrs?.value,
    fixedCommitmentPct: m.fixedCommitmentPct?.value,
    igTenantSharePct,
    maxTenantSharePct,
    maxTenantName,
    coldStorageScore: score,
    coldStorageGrade: grade,
  };

  return {
    engineVersion: CROSSFOOT_VERSION,
    sourceName: source.fileName,
    sourceKind: isPdf ? "PDF" : "XLSX",
    currency: ccy,
    periodLabel: parsed.periodLabel,
    overallStatus,
    passCount,
    watchCount,
    failCount,
    metrics: metricsOut,
    tenants,
    checks,
    warnings,
    summary: `${overallStatus} — Cold-Storage Score ${score}/100 (${grade}) · ${passCount} Pass / ${watchCount} Watch / ${failCount} Fail · ${fmtPallets(totalPallets)} (${fmtPct(effEconOcc, 1)} Econ Occ) · NOI ${fmtMoney(effNoi, ccy)} (${fmtPct(effNoiMargin, 1)}) · LTV ${fmtPct(effLtv, 1)} · DY ${fmtPct(effDy, 2)} · DSCR ${fmtMult(effDscr)}`,
  };
}

export function formatColdStorageInfraMarkdown(report: ColdStorageAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot Institutional Cold-Storage & Refrigerated Warehouse CMBS / Infrastructure Audit Memo",
    "",
    `- **Engine Version:** v${mdCell(report.engineVersion, true)}`,
    `- **Source:** ${mdCell(report.sourceName, true)} (${report.sourceKind})`,
    `- **Period / Portfolio:** ${mdCell(report.periodLabel, true)}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Cold-Storage Score **${m.coldStorageScore}/100 (${m.coldStorageGrade})** (${report.passCount} Pass / ${report.watchCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Pallet Capacity, Refrigeration NOI & CMBS Metrics (${mdCell(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Total Pallets / Physical & Economic Occupancy / Throughput | ${fmtPallets(m.totalPalletPositions)} / ${fmtPct(m.physicalOccupancyPct, 1)} & ${fmtPct(m.economicOccupancyPct, 1)} / ${fmtMult(m.annualThroughputTurns, 1)} |`,
    `| Monthly Rent/Pallet / Storage Rev (Share) / Total Revenue | ${m.avgMonthlyRentPerPallet !== undefined ? `${fmtMoney(m.avgMonthlyRentPerPallet, ccy)}/mo` : "—"} / ${fmtMoney(m.storageRevenue, ccy)} (${fmtPct(m.storageRevenueSharePct, 1)}) / ${fmtMoney(m.totalRevenue, ccy)} |`,
    `| Refrigeration Power (% Rev / kWh/Pallet) / NOI (Margin) / AFFO | ${fmtPct(m.powerCostToRevPct, 1)} (${m.powerIntensityKwhPerPallet !== undefined ? `${m.powerIntensityKwhPerPallet.toFixed(0)} kWh` : "—"}) / ${fmtMoney(m.noi, ccy)} (${fmtPct(m.noiMarginPct, 1)}) / ${fmtMoney(m.affo, ccy)} |`,
    `| Appraised Value (Cap Rate / Per Pallet) / Total Debt / LTV / Debt Yield | ${fmtMoney(m.appraisedValue, ccy)} (${fmtPct(m.impliedCapRatePct, 2)} / ${fmtMoney(m.valuePerPallet, ccy)}) / ${fmtMoney(m.totalDebt, ccy)} / ${fmtPct(m.ltvPct, 1)} / ${fmtPct(m.debtYieldPct, 2)} |`,
    `| CMBS DSCR / DSRA / Contract WALT / Fixed Commitment | ${fmtMult(m.dscr)} / ${m.dsraMonths !== undefined ? `${m.dsraMonths.toFixed(1)} mos` : "—"} / ${m.contractWaltYrs !== undefined ? `${m.contractWaltYrs.toFixed(1)} yrs` : "—"} / ${fmtPct(m.fixedCommitmentPct, 1)} |`,
    `| IG Tenant Mix / Top Tenant Group | ${fmtPct(m.igTenantSharePct, 1)} / ${mdCell(m.maxTenantName ?? "—", true)} (${fmtPct(m.maxTenantSharePct, 1)}) |`,
    "",
  ];

  if (report.tenants.length > 0) {
    lines.push("## Top Cold-Storage Tenant Schedule", "", `| Tenant | Rating | IG | Pallets | Monthly Rent (${ccy}/mo) | Share % |`, "| --- | --- | --- | --- | --- | --- |");
    const isZeroDec = ccy === "JPY" || ccy === "KRW";
    for (const o of report.tenants) {
      const igLabel = o.isInvestmentGrade === true ? "Yes" : o.isInvestmentGrade === false ? "No" : "Unrated";
      const rentStr =
        o.monthlyRentPerPallet !== undefined
          ? `${ccySymbol(ccy)}${o.monthlyRentPerPallet.toLocaleString("en-US", { minimumFractionDigits: isZeroDec ? 0 : 2, maximumFractionDigits: isZeroDec ? 0 : 2 })}`
          : "—";
      lines.push(
        `| ${mdCell(o.tenant, true)} | ${mdCell(o.creditRating ?? "—", true)} | ${igLabel} | ${fmtPallets(o.palletPositions)} | ${rentStr} | ${fmtPct(o.sharePct, 1)} |`,
      );
    }
    lines.push("");
  }

  lines.push(`## Deterministic Audit Proofs (${report.checks.length} Checks)`, "", "| ID | Category | Proof | Expected | Actual | Status | Cells | Detail |", "| --- | --- | --- | --- | --- | --- | --- | --- |");
  for (const ch of report.checks) {
    const refStr = ch.refs.length > 0 ? ch.refs.map((r) => `${mdCell(r.sheet, true)}!${mdCell(r.address, true)}`).join(", ") : "—";
    lines.push(
      `| ${mdCell(ch.id)} | ${mdCell(ch.category)} | ${mdCell(ch.title, true)} | ${mdCell(ch.expected ?? "—", true)} | ${mdCell(ch.actual ?? "—", true)} | **${ch.status}** | ${refStr} | ${mdCell(ch.detail, true)} |`,
    );
  }

  if (report.warnings.length > 0) {
    lines.push("", "## Warnings", "");
    for (const w of report.warnings) lines.push(`- ${mdCell(w, true)}`);
  }

  return lines.join("\n") + "\n";
}
