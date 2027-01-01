/**
 * Crossfoot v20.8.0 — 83rd Enterprise Super-Engine:
 * Institutional Railcar, Intermodal Container & Freight-Rolling-Stock Operating-Lease ABS Engine
 * (GATX / TrinityRail TRL / Wells Fargo Rail / CIT Rail / Greenbrier GBX / SMBC Rail / Triton / Textainer ABS).
 *
 * Deterministic Railcar & Rolling-Stock Operating-Lease ABS audit covering:
 *  - RAILABS-01A/B: Fleet Composition, On-Lease vs Idle Cars, Fleet Utilization (>= 92%),
 *    AAR Rule 88 Age (<= 20 yrs) & Remaining Useful Life (>= 15 yrs; Age + RUL <= 52 yrs),
 *    Appraised Fleet Value (AFV), Avg Car Value & Annualized Gross Lease Revenue Tie (On-Lease × Monthly Rent × 12)
 *  - RAILABS-02A/B: Full-Service Maintenance, HM-201 Tank-Car Qualification Reserve, Storage & Management Fees
 *    to Net Cash Flow (NCF) Bridge & Maintenance-to-Revenue Ratio (<= 30%);
 *    ABS Tranche Stack (Class A + Class B), Senior LTV (<= 75%), Total LTV (<= 82%) & Overcollateralization (>= 18%)
 *  - RAILABS-03A/B: ABS Debt Service Coverage Ratio (DSCR >= 1.25x, Cash-Trap < 1.20x, Rapid Amort < 1.10x),
 *    9-Month Interest Liquidity Reserve Account (LRA >= 9.0 mos), Maintenance Reserve & Lease WALT (>= 3.5 yrs)
 *  - RAILABS-04A: Railcar Lessee Schedule Volume/Share Reconciliation, IG Lessee Mix (>= 60%),
 *    Subsidiary-Normalized Single-Lessee Concentration (<= 15%) & Tank-Car Concentration (<= 65%)
 *  - RAILABS-ERR / RAILABS-NEG: Fail-Closed Scoped Excel/Calc Error Gate & Non-Negativity Gate
 */

import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parseFinancialNumber } from "./decimal.ts";

export type RailcarAbsCheckStatus = "PASS" | "WATCH" | "FAIL";
export type RailcarAbsOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface RailcarAbsCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface RailcarAbsCheck {
  id: string;
  category:
    | "Fleet Utilization, AAR Useful Life & Appraised Valuation"
    | "Maintenance/HM-201 NCF Bridge & ABS Capital Stack (LTV/OC)"
    | "ABS DSCR Triggers, 9-Month Liquidity Reserve & WALT"
    | "Lessee Credit Quality & Fleet Concentration"
    | "Formula & Integrity Gate";
  title: string;
  status: RailcarAbsCheckStatus;
  expected?: string;
  actual?: string;
  delta?: string;
  detail: string;
  refs: RailcarAbsCellRef[];
}

export interface RailcarLesseeRow {
  lessee: string;
  lesseeGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  carCount?: number;
  monthlyRatePerCar?: number;
  sharePct?: number;
  refs: RailcarAbsCellRef[];
}

export interface RailcarAbsMetrics {
  totalFleetCars?: number;
  onLeaseCars?: number;
  idleCars?: number;
  fleetUtilizationPct?: number;
  waFleetAgeYrs?: number;
  waRemainingUsefulLifeYrs?: number;
  tankCarSharePct?: number;
  appraisedFleetValue?: number;
  avgValuePerCar?: number;
  avgMonthlyLeaseRate?: number;
  annualLeaseRevenue?: number;
  ancillaryPerDiemRevenue?: number;
  totalGrossRevenue?: number;
  maintenanceExpense?: number;
  tankQualReserveExpense?: number;
  storageAndInsuranceExpense?: number;
  servicerManagementFee?: number;
  totalFleetExpenses?: number;
  maintenanceToRevPct?: number;
  netCashFlow?: number;
  classANotes?: number;
  classBNotes?: number;
  classCNotes?: number;
  totalAbsNotes?: number;
  seniorLtvPct?: number;
  totalLtvPct?: number;
  overcollateralizationPct?: number;
  annualDebtService?: number;
  absDscr?: number;
  liquidityReserveBalance?: number;
  liquidityReserveMonths?: number;
  leaseWaltYrs?: number;
  ardYrs?: number;
  igLesseeSharePct?: number;
  maxLesseeSharePct?: number;
  maxLesseeName?: string;
  railcarScore: number;
  railcarGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface RailcarAbsAuditOptions {
  /** Minimum fleet utilization % (default 92.0%; fail < 80.0%) */
  minUtilizationPct?: number;
  /** Maximum weighted-average fleet age in years (default 20.0; fail > 30.0) */
  maxFleetAgeYrs?: number;
  /** Maximum maintenance-to-revenue % (default 30.0%; fail > 45.0%) */
  maxMaintenancePct?: number;
  /** Maximum Class A Senior LTV % (default 75.0%; fail > 82.0%) */
  maxSeniorLtvPct?: number;
  /** Maximum Total ABS LTV % (default 82.0%; fail > 90.0%) */
  maxTotalLtvPct?: number;
  /** Minimum ABS DSCR (default 1.25x; cash-trap watch < 1.25x; fail < 1.10x) */
  minAbsDscr?: number;
  /** Minimum Interest Liquidity Reserve Account (LRA) months (default 9.0; fail < 6.0) */
  minLraMonths?: number;
  /** Minimum lease WALT in years (default 3.5; fail < 2.0) */
  minLeaseWaltYrs?: number;
  /** Minimum Investment-Grade lessee share % (default 60.0%; fail < 35.0%) */
  minIgLesseePct?: number;
  /** Maximum single-lessee concentration % (default 15.0%; fail > 25.0%) */
  maxLesseeConcPct?: number;
  /** Maximum tank-car concentration % (default 65.0%; fail > 85.0%) */
  maxTankCarPct?: number;
  /** Materiality tolerance in workbook currency (default 10000; 0 = exact) */
  materialityAbs?: number;
  /** Override currency code */
  currency?: string;
}

export interface RailcarAbsAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceKind: "XLSX" | "PDF";
  currency: string;
  periodLabel: string;
  overallStatus: RailcarAbsOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: RailcarAbsMetrics;
  lessees: RailcarLesseeRow[];
  checks: RailcarAbsCheck[];
  warnings: string[];
  summary: string;
}

interface ExtractedMetric {
  value: number;
  ref: RailcarAbsCellRef;
  label: string;
  raw?: string;
}

type MetricKey =
  | "totalFleetCars"
  | "onLeaseCars"
  | "idleCars"
  | "fleetUtilizationPct"
  | "waFleetAgeYrs"
  | "waRemainingUsefulLifeYrs"
  | "tankCarSharePct"
  | "appraisedFleetValue"
  | "avgValuePerCar"
  | "avgMonthlyLeaseRate"
  | "annualLeaseRevenue"
  | "ancillaryPerDiemRevenue"
  | "totalGrossRevenue"
  | "maintenanceExpense"
  | "tankQualReserveExpense"
  | "storageAndInsuranceExpense"
  | "servicerManagementFee"
  | "totalFleetExpenses"
  | "maintenanceToRevPct"
  | "netCashFlow"
  | "classANotes"
  | "classBNotes"
  | "classCNotes"
  | "totalAbsNotes"
  | "seniorLtvPct"
  | "totalLtvPct"
  | "overcollateralizationPct"
  | "annualDebtService"
  | "absDscr"
  | "liquidityReserveBalance"
  | "liquidityReserveMonths"
  | "leaseWaltYrs"
  | "ardYrs";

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
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${abs.toLocaleString("en-US", { maximumFractionDigits: ccy === "JPY" || ccy === "KRW" ? 0 : 1 })}`;
  return `${sign}${sym}${abs.toFixed(ccy === "JPY" || ccy === "KRW" ? 0 : 2)}`;
}

function fmtCars(v: number | undefined): string {
  return v !== undefined && Number.isFinite(v) ? `${Math.round(v).toLocaleString("en-US")} cars` : "—";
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

const RAILCAR_ANCHOR_RE =
  /(?<![a-z0-9])(?:railcar|rail\s*car|rolling[\s_-]*stock|intermodal\s+container\s+abs|freight\s+car\s+(?:lease|abs|trust|fleet)|tank\s+car\s+(?:fleet|abs|qualification|share)|covered\s+hopper|hm[-\s]?201|aar\s+(?:rule\s*88|interchange)|appraised\s+fleet\s+value|gatx\s+(?:rail|abs)|trinityrail|trl\s+20\d{2}|wells\s+fargo\s+rail|smbc\s+rail|cit\s+rail|greenbrier\s+rail|rail\s+equipment\s+trust|full[-\s]?service\s+rail\s+lease|per\s+diem\s+rail)(?![a-z0-9])/i;

const NEGATED_RAILCAR_RE =
  /(?<![a-z0-9])(?:not\s+(?:a\s+)?(?:railcars?|rolling[\s_-]*stock|rail\s+lease|railcar\s+abs|tank\s+cars?|freight\s+cars?|covered\s+hoppers?|hm[-\s]?201|intermodal\s+containers?)(?:\s+(?:or|and)\s+(?:railcars?|rolling[\s_-]*stock|rail\s+lease|railcar\s+abs|tank\s+cars?|freight\s+cars?|covered\s+hoppers?|hm[-\s]?201|intermodal\s+containers?)(?:\s+abs|\s+fleet|\s+lease)?)*|non[-\s]?(?:railcar|rail\s+abs|tank\s+car)|no\s+(?:railcars?|rolling[\s_-]*stock|tank\s+cars?|freight\s+cars?|covered\s+hoppers?|hm[-\s]?201)(?:\s+(?:or|and)\s+(?:railcars?|rolling[\s_-]*stock|tank\s+cars?|freight\s+cars?|covered\s+hoppers?|hm[-\s]?201))*|excludes?\s+(?:railcars?|rolling[\s_-]*stock|rail\s+lease|tank\s+cars?|freight\s+cars?|covered\s+hoppers?|hm[-\s]?201)(?:\s+(?:tank\s+cars?|fleet|abs|lease|or|and|\w+)){0,3}|without\s+(?:railcars?|rolling[\s_-]*stock|tank\s+cars?|freight\s+cars?|hm[-\s]?201))(?![a-z0-9])/i;

const RAILCAR_SHEET_RE =
  /(?<![a-z0-9])(?:railcar\w*|rail[\s_]*abs|rolling[\s_]*stock|fleet|lessees?|tank[\s_]*car|container|tranche|abs|waterfall|collateral|debt|ncf|summary|model|input|assumption|dashboard|overview|trust)(?![a-z0-9])/i;

const UNRELATED_SHEET_RE =
  /(?<![a-z0-9])(?:desal\w*|swro|iwp|dac|45q|carbon[\s_]*removal|saf|biorefinery|geothermal|egs|cpace|solar|ftth|fiber|rmbs|mortgage|nuclear|smr|offshore[\s_]*wind|lng|lithium|aviation|telecom|bess|semiconductor|clearing|continuation|stadium|eca|settlement|music|litigation|msr|timber|cat[\s_]*bond|student|credit[\s_]*card|franchise|crypto|auto[\s_]*abs|gpu|pharma|shipping)(?![a-z0-9])/i;

const EXCEL_ERR_RE =
  /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|UNKNOWN!|ERROR!|CYCLE!)$/i;

const RAILCAR_DOMAIN_KEYS = new Set<MetricKey>([
  "totalFleetCars",
  "onLeaseCars",
  "idleCars",
  "fleetUtilizationPct",
  "waFleetAgeYrs",
  "waRemainingUsefulLifeYrs",
  "tankCarSharePct",
  "appraisedFleetValue",
  "avgValuePerCar",
  "avgMonthlyLeaseRate",
  "annualLeaseRevenue",
  "tankQualReserveExpense",
  "maintenanceToRevPct",
  "classANotes",
  "totalAbsNotes",
  "seniorLtvPct",
  "totalLtvPct",
  "overcollateralizationPct",
  "absDscr",
  "liquidityReserveMonths",
]);

function detectCurrencyFromText(text: string): string | undefined {
  const localeMatch = text.match(/\[\$([^-\]]+)(?:-[^\]]+)?\]/);
  const probe = localeMatch ? localeMatch[1]! : text;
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
  if (/\bPLN\b/i.test(probe)) return "PLN";
  if (/\bZAR\b/i.test(probe) || (localeMatch && /^R$/i.test(probe.trim()))) return "ZAR";
  const cleanedForUsd = text.replace(/\[\$[^\]]*\]/g, "");
  if (/\b(?:USD|US\$)\b|\$/i.test(cleanedForUsd)) return "USD";
  return undefined;
}

function detectScaleFromHeader(text: string): number {
  const s = text.toLowerCase();
  if (/\b(?:millions?|billions?|thousands?)\s+(?:cars?|railcars?|containers?|miles?|tons?|tonnes?|shipments?|customers?)\b/.test(s)) {
    return 1;
  }
  const ccyPat = "(?:usd|eur|gbp|cad|aud|nzd|sgd|hkd|mxn|brl|inr|krw|cny|jpy|chf|zar|sek|nok|dkk|twd|pln|us\\$|c\\$|a\\$|nz\\$|s\\$|hk\\$|mx\\$|r\\$|nt\\$|cn¥|\\$|€|£|¥|₹|₩)";
  if (new RegExp(`(?:^|[\\s(\\[])(?:in\\s+${ccyPat}?\\s*(?:billions?|bn)|${ccyPat}\\s*(?:billions?|bn|b)|\\(\\s*(?:billions?|bn|${ccyPat}b)\\s*\\))(?:$|[\\s)\\],;:])`).test(s)) return 1e9;
  if (new RegExp(`(?:^|[\\s(\\[])(?:in\\s+${ccyPat}?\\s*(?:millions?|mm|mn)|${ccyPat}\\s*(?:millions?|mm|mn|m)|\\(\\s*(?:millions?|mm|mn|${ccyPat}m)\\s*\\))(?:$|[\\s)\\],;:])`).test(s)) return 1e6;
  if (new RegExp(`(?:^|[\\s(\\[])(?:in\\s+${ccyPat}?\\s*(?:thousands?|'000|000s)|${ccyPat}\\s*(?:thousands?|k)|\\(\\s*(?:thousands?|${ccyPat}k|'000|000s)\\s*\\))(?:$|[\\s)\\],;:])`).test(s)) return 1e3;
  return 1;
}

function isUnitMetricKey(key: MetricKey): boolean {
  return (
    key === "totalFleetCars" ||
    key === "onLeaseCars" ||
    key === "idleCars" ||
    key === "fleetUtilizationPct" ||
    key === "waFleetAgeYrs" ||
    key === "waRemainingUsefulLifeYrs" ||
    key === "tankCarSharePct" ||
    key === "avgValuePerCar" ||
    key === "avgMonthlyLeaseRate" ||
    key === "maintenanceToRevPct" ||
    key === "seniorLtvPct" ||
    key === "totalLtvPct" ||
    key === "overcollateralizationPct" ||
    key === "absDscr" ||
    key === "liquidityReserveMonths" ||
    key === "leaseWaltYrs" ||
    key === "ardYrs"
  );
}

function isPctMetricKey(key: MetricKey): boolean {
  return (
    key === "fleetUtilizationPct" ||
    key === "tankCarSharePct" ||
    key === "maintenanceToRevPct" ||
    key === "seniorLtvPct" ||
    key === "totalLtvPct" ||
    key === "overcollateralizationPct"
  );
}

function normalizePctValue(val: number, excelPctFmt?: string | boolean, raw?: string): number {
  if (raw && raw.includes("%")) return val;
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
    .replace(/^(?:(?:US|MX|HK|NZ|NT|CN)\$|[ACSR]\$|CN¥|\b(?:USD|EUR|GBP|CAD|AUD|NZD|SGD|HKD|MXN|BRL|INR|KRW|CNY|JPY|CHF|ZAR|SEK|NOK|DKK|TWD|PLN)\b|[₪₩₹$€£¥])\s*/i, "")
    .replace(/\s*(?:railcars?|cars?|units?|teu|\/car\/mo(?:nth)?|\/car|\/mo(?:nth)?|yrs?|years?|mos?|months?|x)\s*$/i, "")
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

  // Fleet Counts, Utilization & AAR Age/RUL
  if (/\b(?:total)\s*(?:fleet\s+)?(?:railcars?|cars?|units?|rolling\s+stock)\b/.test(l) && !/\b(?:value|afv|revenue|expense|cost|debt)\b/.test(l)) {
    return "totalFleetCars";
  }
  if (/\b(?:on[-\s]?lease|leased|active)\s*(?:railcars?|cars?|units?|fleet)\b/.test(l) && !/\b(?:value|rate|revenue|%|pct|share)\b/.test(l)) {
    return "onLeaseCars";
  }
  if (/\b(?:idle|off[-\s]?lease|unleased|stored)\s*(?:railcars?|cars?|units?)\b/.test(l) && !/\b(?:expense|cost|%|pct)\b/.test(l)) {
    return "idleCars";
  }
  if (/\b(?:fleet\s+)?(?:utilization|on[-\s]?lease\s+rate|occupancy)\b/.test(l)) {
    return "fleetUtilizationPct";
  }
  if (/\b(?:wa|weighted\s+avg|average|fleet)\s*(?:fleet\s+)?(?:age)\b/.test(l)) {
    return "waFleetAgeYrs";
  }
  if (/\b(?:wa|weighted\s+avg|average)?\s*(?:remaining\s+useful\s+life|\brul\b|remaining\s+aar\s+life)\b/.test(l)) {
    return "waRemainingUsefulLifeYrs";
  }
  if (/\b(?:tank\s+car|hazmat\s+tank)\b.*(?:%|\b(?:share|mix|pct|percent|concentration)\b)/.test(l)) {
    return "tankCarSharePct";
  }

  // Valuation & Lease Revenue
  if (/\b(?:avg|average)\s*(?:appraised\s+)?(?:value|afv)\s*(?:per\s+car|\/\s*car)\b/.test(l)) {
    return "avgValuePerCar";
  }
  if (/\b(?:appraised\s+fleet\s+value|\bafv\b|aggregate\s+appraised\s+value|fleet\s+net\s+book\s+value|collateral\s+pool\s+value)\b/.test(l) && !/\b(?:%|pct|share|ltv|per\s+car|\/\s*car)\b/.test(l)) {
    return "appraisedFleetValue";
  }
  if (
    /\b(?:lease\s+rate|rent|rental\s+rate)\b/.test(l) &&
    /(?:\/\s*car|per\s+car|\/\s*mo(?:nth)?|\bmonthly\b|\bavg\b|\baverage\b|\bweighted\s+avg\b)/.test(l) &&
    !/\b(?:annual|total|portfolio|revenue|daily|per\s+diem|spread|escalation|growth|change|%|pct)\b/.test(l)
  ) {
    return "avgMonthlyLeaseRate";
  }
  if (/\b(?:ancillary|per\s+diem|mileage|other\s+fleet)\b.*\b(?:revenue|income)\b/.test(l) && !/\b(?:%|pct|margin|share|per\s+car|\/\s*car)\b/.test(l)) {
    return "ancillaryPerDiemRevenue";
  }
  if (/\b(?:annual|gross)?\s*(?:railcar\s+|fleet\s+)?(?:lease|rental)\s*(?:revenue|revenues|income)\b/.test(l) && !/\b(?:%|pct|margin|share|per\s+car|\/\s*car)\b/.test(l)) {
    return "annualLeaseRevenue";
  }
  if (/\b(?:total)\s*(?:gross\s+|annual\s+)?(?:fleet\s+|trust\s+)?(?:revenue|revenues)\b/.test(l) && !/\b(?:%|pct|margin|share|per\s+car|\/\s*car)\b/.test(l)) {
    return "totalGrossRevenue";
  }

  // Maintenance, HM-201 Reserve, Fees & NCF
  if (/\b(?:maintenance)\b.*(?:%|\b(?:to[-\s]?rev|ratio|share|pct|margin)\b)/.test(l)) {
    return "maintenanceToRevPct";
  }
  if (/\b(?:hm[-\s]?201|tank\s+(?:car\s+)?qual(?:ification)?|regulatory\s+compliance)\b.*\b(?:reserve|expense|cost|accrual)\b/.test(l) && !/\b(?:%|pct|per\s+car|\/\s*car|cycle|yrs?|years?)\b/.test(l)) {
    return "tankQualReserveExpense";
  }
  if (/\b(?:storage|insurance|property\s+tax|ad\s+valorem)\b.*\b(?:expense|cost|fee)\b/.test(l) && !/\b(?:%|pct|per\s+car|\/\s*car|count|cars?|yards?)\b/.test(l)) {
    return "storageAndInsuranceExpense";
  }
  if (/\b(?:servicer|manager|management|admin(?:istration)?)\b.*\b(?:fee|expense|cost)\b/.test(l) && !/\b(?:%|pct|bps|per\s+car|\/\s*car)\b/.test(l)) {
    return "servicerManagementFee";
  }
  if (/\b(?:annual|total|fleet|full[-\s]?service)?\s*(?:maintenance|repair)\b.*\b(?:expense|cost|spend)\b/.test(l) && !/\b(?:%|pct|margin|share|per\s+car|\/\s*car)\b/.test(l)) {
    return "maintenanceExpense";
  }
  if (/\b(?:total)\s*(?:annual\s+)?(?:fleet\s+)?(?:operating\s+)?(?:expenses?|opex|costs?)\b/.test(l) && !/\b(?:%|pct|margin|share|per\s+car|\/\s*car)\b/.test(l)) {
    return "totalFleetExpenses";
  }
  if (/\b(?:net\s+cash\s+flow|\bncf\b|cash\s+flow\s+available\s+for\s+debt\s+service|\bcfads\b|available\s+collections)\b/.test(l) && !/\b(?:%|pct|margin|ratio|per\s+car|\/\s*car)\b/.test(l)) {
    return "netCashFlow";
  }

  // ABS Capital Structure (LTV/OC first so LTV/Coupon rows never poison tranche balances!)
  if (/\b(?:class\s*a|senior)\b.*\b(?:ltv|loan[-\s]to[-\s]value|advance\s+rate)\b/.test(l)) {
    return "seniorLtvPct";
  }
  if (/\b(?:total|aggregate|combined|abs)\b.*\b(?:ltv|loan[-\s]to[-\s]value|advance\s+rate)\b/.test(l) || /^ltv\b/.test(l)) {
    return "totalLtvPct";
  }
  if (/\b(?:overcollateralization|\boc\b|equity\s+cushion|credit\s+enhancement)\b/.test(l) && !/(?:\b(?:amount|dollar|balance|value)\b|[$€£¥₹₩])/.test(l)) {
    return "overcollateralizationPct";
  }
  const notTrancheBal = /(?:\b(?:ltv|advance\s+rate|coupon|yield|spread|rate|pct|walt|maturity|interest|debt\s+service|margin|share|rating)\b|%)/;
  if (/\b(?:class\s*a|senior\s+abs|series\s+a)\b.*\b(?:notes?|tranche|bonds?|principal|balance|debt)\b/.test(l) && !notTrancheBal.test(l)) {
    return "classANotes";
  }
  if (/\b(?:class\s*b|series\s+b)\b.*\b(?:notes?|tranche|bonds?|principal|balance|debt)\b/.test(l) && !notTrancheBal.test(l)) {
    return "classBNotes";
  }
  if (/\b(?:class\s*c|series\s+c|mezzanine|subordinate\w*)\b.*\b(?:notes?|tranche|bonds?|principal|balance|debt)\b/.test(l) && !notTrancheBal.test(l)) {
    return "classCNotes";
  }
  if (/\b(?:total)\s*(?:abs\s+|securitized\s+|rated\s+)?(?:notes?|debt|bonds?|tranches?)\b/.test(l) && !notTrancheBal.test(l)) {
    return "totalAbsNotes";
  }

  // Debt Service, DSCR, 9-Mo LRA & WALT/ARD
  if (/\b(?:annual\s+)?(?:total\s+)?(?:debt\s+service|scheduled\s+principal\s*(?:&|and|\+)\s*interest)\b/.test(l) && !/\b(?:coverage|ratio|dscr|reserve)\b/.test(l)) {
    return "annualDebtService";
  }
  if (/\b(?:abs\s+|rolling\s+6[-\s]?mo\s+|min(?:imum)?\s+|project\s+)?(?:dscr|debt\s+service\s+coverage\s+ratio)\b/.test(l)) {
    return "absDscr";
  }
  if (/\b(?:liquidity\s+reserve|\blra\b|interest\s+reserve)\b.*\b(?:months?|mos?|coverage|runway)\b/.test(l)) {
    return "liquidityReserveMonths";
  }
  if (
    (/\b(?:liquidity\s+reserve|\blra\b|interest\s+reserve)\b.*\b(?:balance|funded|amount|cash|account)\b/.test(l) || /^lra$/i.test(l)) &&
    !/(?:\b(?:pct|of\s+notes|months?|mos?|coverage|runway)\b|%)/.test(l)
  ) {
    return "liquidityReserveBalance";
  }
  if (/\b(?:lease\s+|remaining\s+)?(?:walt|weighted\s+avg\s+(?:remaining\s+)?lease\s+term|weighted\s+average\s+lease\s+term)\b/.test(l)) {
    return "leaseWaltYrs";
  }
  if (/\b(?:ard|anticipated\s+repayment\s+date|expected\s+maturity)\b/.test(l)) {
    return "ardYrs";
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
  if (/\b(?:phase|train|well|module|unit|terminal|hub|site|class|series|tranche|tier|stage|zone|block|grade)\s+[a-z]\d?\b/i.test(clean)) {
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

function normalizeLesseeGroup(name: string): string {
  const low = cleanText(name)
    .toLowerCase()
    .replace(/\b(?:inc\.?|corp\.?|corporation|llc|ltd\.?|limited|plc|company|co\.?|lp|holdings?|group|north\s+america|usa|us|canada|mexico|rail|logistics|chemical|chemicals|energy|materials|industries)\b/g, " ")
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
  if (/\bexxon\b|\bmobil\b/.test(low)) return "exxonmobil";
  if (/\bchevron\s+phillips\b|\bcpchem\b/.test(low)) return "chevron phillips";
  if (/\bdow\b(?!\s+jones\b)/.test(low)) return "dow";
  if (/\badm\b|\barcher\s+daniels\b/.test(low)) return "adm";
  if (/\bcargill\b/.test(low)) return "cargill";
  if (/\bbasf\b/.test(low)) return "basf";
  if (/\blyondellbasell\b/.test(low)) return "lyondellbasell";
  if (/\bunion\s+pacific\b/.test(low)) return "union pacific";
  if (/\bbnsf\b/.test(low)) return "bnsf";
  if (/\bvalero\b/.test(low)) return "valero";
  if (/\bmarathon\b/.test(low)) return "marathon";
  return low || cleanText(name).toLowerCase();
}

function isSummaryRowLabel(text: string): boolean {
  return /^(?:total|subtotal|sub-total|grand\s+total|weighted\s+avg|weighted\s+average|average|avg|portfolio\s+total|all\s+lessees|top\s+\d+\s+lessees)\b/i.test(
    cleanText(text),
  );
}

function cellVal(cell: XlsxCellModel | undefined): number | string | boolean | null | undefined {
  if (!cell) return undefined;
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

interface ParsedRailcarSource {
  hasAnchor: boolean;
  negatedAnchor: boolean;
  currency: string;
  periodLabel: string;
  metrics: Partial<Record<MetricKey, ExtractedMetric>>;
  lessees: RailcarLesseeRow[];
  relevantSheets: Set<string>;
  formulaErrors: Array<{ sheet: string; address: string; code: string }>;
  staleFormulaCells: Array<{ sheet: string; address: string }>;
  unmappedExpenseLabels: string[];
  warnings: string[];
}

function parseWorkbookRailcar(wb: XlsxWorkbookModel, opts?: RailcarAbsAuditOptions): ParsedRailcarSource {
  const metrics: Partial<Record<MetricKey, ExtractedMetric>> = {};
  const lessees: RailcarLesseeRow[] = [];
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
        const hasNeg = NEGATED_RAILCAR_RE.test(s);
        if (hasNeg) sheetNegated = true;
        const stripped = hasNeg ? s.replace(new RegExp(NEGATED_RAILCAR_RE.source, "gi"), " ") : s;
        if (RAILCAR_ANCHOR_RE.test(stripped)) {
          hasAnchor = true;
          sheetAnchored = true;
        }
        if (!detectedCcy) detectedCcy = detectCurrencyFromText(s);
        const pm = s.match(/\b((?:FY|CY)\s*20\d{2}|Q[1-4]\s*20\d{2}|20\d{2}-\d)\b/i);
        if (pm) periodLabel = pm[1]!.replace(/\s+/g, "");
      }
      if (!detectedCcy && cell.numFmt) detectedCcy = detectCurrencyFromText(cell.numFmt);
    }
    if (RAILCAR_ANCHOR_RE.test(sheet.name) && !isUnrelated) {
      hasAnchor = true;
      sheetAnchored = true;
    }
    if (sheetNegated && !isUnrelated) negatedAnchor = true;
    if (!isUnrelated && (sheetAnchored || RAILCAR_SHEET_RE.test(sheet.name))) {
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
    // RT195-08: Restrict sheetScale detection to banner/header rows (rows <= 6 without numeric values or KPI metric labels).
    for (const r of sortedRows) {
      if (r > 6) break;
      const rCells = rowsMap.get(r) ?? [];
      const hasNumericCell = rCells.some((c) => typeof cellVal(c) === "number");
      if (hasNumericCell) continue;
      for (const c of rCells) {
        const cv = cellVal(c);
        if (typeof cv !== "string") continue;
        if (classifyMetricLabel(cv) !== undefined) continue;
        const sc = detectScaleFromHeader(cv);
        if (sc > 1) sheetScale = sc;
      }
    }

    // Detect Railcar Lessee Schedule
    let hdrRow = -1;
    let colLessee = -1, colRating = -1, colCars = -1, colRate = -1, colShare = -1;
    for (const r of sortedRows) {
      const cells = (rowsMap.get(r) ?? []).sort((a, b) => a.col - b.col);
      let cL = -1, cR = -1, cC = -1, cP = -1, cS = -1;
      for (const c of cells) {
        const cv = cellVal(c);
        if (typeof cv !== "string") continue;
        const t = cleanText(cv).toLowerCase();
        if (cL < 0 && /\b(?:lessee|customer|shipper|counterparty|obligor|railroad)\b/.test(t) && !/\b(?:concentration|mix|share|walt|count)\b/.test(t)) {
          cL = c.col;
        } else if (cR < 0 && /\b(?:rating|credit\s+rating|s&p|moody|fitch)\b/.test(t)) {
          cR = c.col;
        } else if (cC < 0 && /\b(?:cars?|railcars?|units?|count|fleet)\b/.test(t) && !/\b(?:rate|rent|price|\$|€|£|share|%|type|class|category|kind|desc|model|value|afv)\b/.test(t)) {
          cC = c.col;
        } else if (cP < 0 && /\b(?:rate|rent|monthly|\/\s*car|\/\s*mo)\b/.test(t)) {
          cP = c.col;
        } else if (cS < 0 && /\b(?:share|weight|%|pct|percent|mix|afv\s*%)\b/.test(t)) {
          cS = c.col;
        }
      }
      const distinctCols = new Set([cL, cR, cC, cP, cS].filter((x) => x >= 0));
      if (cL >= 0 && distinctCols.size >= 2) {
        const hasNum = cells.some((c) => {
          const cv = cellVal(c);
          return typeof cv === "number" || (typeof cv === "string" && /^\$?\d[\d.,]*\s*(?:%|x|cars?|yrs?|mos?)?$/i.test(cleanText(cv)));
        });
        if (!hasNum) {
          hdrRow = r;
          colLessee = cL; colRating = cR; colCars = cC; colRate = cP; colShare = cS;
          break;
        }
      }
    }

    const lesseeRowsSet = new Set<number>();
    const sheetLessees: RailcarLesseeRow[] = [];
    if (hdrRow >= 0) {
      lesseeRowsSet.add(hdrRow);
      for (const r of sortedRows) {
        if (r <= hdrRow) continue;
        const cells = rowsMap.get(r) ?? [];
        const lCell = cells.find((c) => c.col === colLessee);
        const lVal = cellVal(lCell);
        const lName = typeof lVal === "string" ? cleanText(lVal) : "";
        if (!lName) {
          if (sheetLessees.length > 0) break;
          continue;
        }
        if (isSummaryRowLabel(lName)) {
          lesseeRowsSet.add(r);
          break;
        }
        if (sheetLessees.length > 0 && classifyMetricLabel(lName) !== undefined) {
          break;
        }
        const rCell = colRating >= 0 ? cells.find((c) => c.col === colRating) : undefined;
        const cCell = colCars >= 0 ? cells.find((c) => c.col === colCars) : undefined;
        const pCell = colRate >= 0 ? cells.find((c) => c.col === colRate) : undefined;
        const sCell = colShare >= 0 ? cells.find((c) => c.col === colShare) : undefined;

        const getNum = (c?: XlsxCellModel): number | undefined => {
          const v = cellVal(c);
          if (typeof v === "number" && Number.isFinite(v)) return v;
          if (typeof v === "string") return parseFlexibleNumber(v, 1);
          return undefined;
        };

        const carCount = getNum(cCell);
        const monthlyRatePerCar = getNum(pCell);
        const rawSh = getNum(sCell);
        const sStr = cellVal(sCell);
        const sharePct = rawSh !== undefined ? normalizePctValue(rawSh, sCell?.isPercentFmt ? true : sCell?.numFmt, typeof sStr === "string" ? sStr : undefined) : undefined;
        const rVal = cellVal(rCell);
        const { rating, isIg } = parseCreditRating(typeof rVal === "string" ? rVal : "");

        if (carCount === undefined && sharePct === undefined && monthlyRatePerCar === undefined && !rating) {
          if (sheetLessees.length > 0) break;
          continue;
        }
        lesseeRowsSet.add(r);
        const refs: RailcarAbsCellRef[] = [];
        for (const rc of [lCell, rCell, cCell, pCell, sCell]) {
          if (rc) refs.push({ sheet: sheet.name, address: rc.address, label: lName });
        }
        sheetLessees.push({
          lessee: lName,
          lesseeGroup: normalizeLesseeGroup(lName),
          creditRating: rating,
          isInvestmentGrade: isIg,
          carCount,
          monthlyRatePerCar,
          sharePct,
          refs,
        });
      }
    }
    if (sheetLessees.length > 0) {
      const richness = (rows: RailcarLesseeRow[]) =>
        rows.reduce((acc, o) => acc + 2 + (o.creditRating ? 1 : 0) + (o.carCount !== undefined ? 1 : 0) + (o.monthlyRatePerCar !== undefined ? 1 : 0), 0);
      if (lessees.length === 0 || richness(sheetLessees) > richness(lessees)) {
        lessees.length = 0;
        lessees.push(...sheetLessees);
      }
    }

    // Extract KPI rows (side-by-side safe)
    for (const r of sortedRows) {
      if (lesseeRowsSet.has(r)) continue;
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
              /^\(?(?:(?:usd|eur|gbp|cad|aud|nzd|sgd|hkd|mxn|brl|inr|krw|cny|jpy|chf|zar|sek|nok|dkk|twd|pln|us\$|c\$|a\$|nz\$|s\$|hk\$|mx\$|r\$|nt\$|cn¥|[$€£¥₹₩])(?:\s*(?:m|mm|mn|k|b|\/car|\/car\/mo|\/mo))?|cars?|railcars?|units?|%|pct|x|yrs?|years?|mos?|months?)\)?$/i.test(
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
            /\b(?:g&a|legal|trustee\s+fee|rating\s+agency|audit\s+fee|freight\s+repositioning|switching\s+cost)\b/i.test(label)
          ) {
            unmappedExpenseLabels.push(label);
          }
          continue;
        }
        if (!valCell || numVal === undefined) continue;

        const unitCell = cells.find((c) => {
          const uv = cellVal(c);
          return c.col > labelCell.col && c.col < valCell!.col && typeof uv === "string" && cleanText(uv).length <= 24;
        });
        const unitVal = cellVal(unitCell);
        const unitContext = `${label} ${typeof unitVal === "string" ? unitVal : ""} ${rawValStr ?? ""}`;

        let finalVal = numVal;
        if (key === "ardYrs" && finalVal >= 1900) {
          if (valIdx > i) i = valIdx;
          continue;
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
        } else if (key === "avgValuePerCar") {
          const rowScale = detectScaleFromHeader(unitContext);
          const hasInlineSuffix = Boolean(
            valCell.inlineSuffixScaled ||
              (rawValStr && /(?:\d)\s*(?:mm|mn|millions?|billions?|thousands?|[kmbt])\b/i.test(rawValStr)),
          );
          if (!hasInlineSuffix && rowScale > 1) {
            finalVal = finalVal * rowScale;
          }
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
    lessees,
    relevantSheets,
    formulaErrors,
    staleFormulaCells,
    unmappedExpenseLabels,
    warnings,
  };
}

function parsePdfRailcar(pdf: PdfExtractionResult, opts?: RailcarAbsAuditOptions): ParsedRailcarSource {
  const metrics: Partial<Record<MetricKey, ExtractedMetric>> = {};
  const lessees: RailcarLesseeRow[] = [];
  const warnings: string[] = [];

  let hasAnchor = false;
  let negatedAnchor = false;
  let detectedCcy: string | undefined = opts?.currency?.toUpperCase();
  let periodLabel = "FY2026";

  for (const tbl of pdf.tables) {
    const hdrText = `${tbl.title ?? ""} ${tbl.bannerText ?? ""} ${tbl.headers.join(" ")} ${tbl.rows.map((r) => `${r.label} ${r.cells.map((c) => c.rawText).join(" ")}`).join(" ")}`;
    const hasNeg = NEGATED_RAILCAR_RE.test(hdrText);
    if (hasNeg) negatedAnchor = true;
    const stripped = hasNeg ? hdrText.replace(new RegExp(NEGATED_RAILCAR_RE.source, "gi"), " ") : hdrText;
    if (RAILCAR_ANCHOR_RE.test(stripped)) hasAnchor = true;
    if (!detectedCcy) detectedCcy = detectCurrencyFromText(hdrText);
    const pm = hdrText.match(/\b((?:FY|CY)\s*20\d{2}|Q[1-4]\s*20\d{2}|20\d{2}-\d)\b/i);
    if (pm) periodLabel = pm[1]!.replace(/\s+/g, "");

    const tblScale = Math.max(1, Number(tbl.bannerScale || 1n), detectScaleFromHeader(`${tbl.title ?? ""} ${tbl.bannerText ?? ""}`));

    let colRating = -1, colCars = -1, colRate = -1, colShare = -1;
    let isLesseeTable = /\b(?:lessee|shipper|obligor|top\s+\d+\s+lessees)\b/i.test(tbl.title ?? "");
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const t = cleanText(tbl.headers[hi] ?? "").toLowerCase();
      if (/\b(?:lessee|customer|shipper|obligor|counterparty)\b/.test(t) && !/\b(?:concentration|mix|share|walt)\b/.test(t)) {
        isLesseeTable = true;
      } else if (colRating < 0 && /\b(?:rating|credit\s+rating)\b/.test(t)) {
        colRating = hi;
      } else if (colCars < 0 && /\b(?:cars?|railcars?|units?|count)\b/.test(t) && !/\b(?:rate|rent|\$|€|£|share|%|type|class|category|kind|desc|model|value|afv)\b/.test(t)) {
        colCars = hi;
      } else if (colRate < 0 && /\b(?:rate|rent|monthly|\/\s*car)\b/.test(t)) {
        colRate = hi;
      } else if (colShare < 0 && /\b(?:share|weight|%|pct|mix)\b/.test(t)) {
        colShare = hi;
      }
    }

    if (isLesseeTable && (colCars >= 0 || colRate >= 0 || colShare >= 0 || colRating >= 0)) {
      const hasLeadingLabelHeader =
        tbl.headers.length > 0 && /\b(?:lessee|customer|shipper|obligor|counterparty)\b/i.test(tbl.headers[0] ?? "");
      const tableLessees: RailcarLesseeRow[] = [];
      for (let ri = 0; ri < tbl.rows.length; ri++) {
        const row = tbl.rows[ri]!;
        const lText = cleanText(row.label ?? "");
        if (!lText || isSummaryRowLabel(lText) || row.isTotal || row.isSubtotal) continue;
        if (tableLessees.length > 0 && classifyMetricLabel(lText) !== undefined) break;
        const findCell = (hdrIdx: number): string => {
          if (hdrIdx < 0) return "";
          const hdrName = cleanText(tbl.headers[hdrIdx] ?? "").toLowerCase();
          if (hdrName) {
            const byHdr = row.cells.find((c) => cleanText(c.colHeader ?? "").toLowerCase() === hdrName);
            if (byHdr) return byHdr.rawText;
          }
          const dataIdx = hasLeadingLabelHeader && hdrIdx > 0 ? hdrIdx - 1 : hdrIdx;
          const byIdx = row.cells.find((c) => c.colIndex === dataIdx);
          if (byIdx) return byIdx.rawText;
          return row.cells[dataIdx]?.rawText ?? "";
        };
        const rText = findCell(colRating);
        const cText = findCell(colCars);
        const pText = findCell(colRate);
        const sText = findCell(colShare);
        const carCount = parseFlexibleNumber(cText, 1);
        const monthlyRatePerCar = parseFlexibleNumber(pText, 1);
        const rawSh = parseFlexibleNumber(sText, 1);
        const sharePct = rawSh !== undefined ? normalizePctValue(rawSh, undefined, sText) : undefined;
        const { rating, isIg } = parseCreditRating(rText);
        if (carCount === undefined && sharePct === undefined && monthlyRatePerCar === undefined && !rating) continue;
        tableLessees.push({
          lessee: lText,
          lesseeGroup: normalizeLesseeGroup(lText),
          creditRating: rating,
          isInvestmentGrade: isIg,
          carCount,
          monthlyRatePerCar,
          sharePct,
          refs: [{ sheet: `PDF p.${tbl.page}`, address: `R${ri + 1}`, label: lText }],
        });
      }
      if (tableLessees.length > 0) {
        const richness = (rows: RailcarLesseeRow[]) =>
          rows.reduce((acc, o) => acc + 2 + (o.creditRating ? 1 : 0) + (o.carCount !== undefined ? 1 : 0) + (o.monthlyRatePerCar !== undefined ? 1 : 0), 0);
        if (lessees.length === 0 || richness(tableLessees) > richness(lessees)) {
          lessees.length = 0;
          lessees.push(...tableLessees);
        }
      }
      continue;
    }

    for (let ri = 0; ri < tbl.rows.length; ri++) {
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
    const hasNeg = NEGATED_RAILCAR_RE.test(ctxText);
    if (hasNeg) negatedAnchor = true;
    const stripped = hasNeg ? ctxText.replace(new RegExp(NEGATED_RAILCAR_RE.source, "gi"), " ") : ctxText;
    if (RAILCAR_ANCHOR_RE.test(stripped)) hasAnchor = true;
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
      ref: { sheet: `PDF p.${nc.page}`, address: `P${nc.page}`, label: nc.label },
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
    lessees,
    relevantSheets: new Set(),
    formulaErrors: [],
    staleFormulaCells: [],
    unmappedExpenseLabels: [],
    warnings,
  };
}

export function auditRailcarLeaseAbs(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts?: RailcarAbsAuditOptions,
): RailcarAbsAuditReport {
  const isPdf = !isWorkbook(source);
  const parsed = isPdf ? parsePdfRailcar(source, opts) : parseWorkbookRailcar(source, opts);
  const ccy = parsed.currency;
  const isUsd = ccy === "USD";
  const m = parsed.metrics;
  const checks: RailcarAbsCheck[] = [];
  const warnings = [...parsed.warnings];

  const minUtilPct = opts?.minUtilizationPct ?? 92.0;
  const failUtilPct = Math.min(80.0, Math.max(0, minUtilPct - 12.0));
  const maxAgeYrs = opts?.maxFleetAgeYrs ?? 20.0;
  const failAgeYrs = Math.max(30.0, maxAgeYrs + 10.0);
  const maxMaintPct = opts?.maxMaintenancePct ?? 30.0;
  const failMaintPct = Math.max(45.0, maxMaintPct + 15.0);
  const maxSrLtv = opts?.maxSeniorLtvPct ?? 75.0;
  const failSrLtv = Math.max(82.0, maxSrLtv + 7.0);
  const maxTotLtv = opts?.maxTotalLtvPct ?? 82.0;
  const failTotLtv = Math.max(90.0, maxTotLtv + 8.0);
  const minDscr = opts?.minAbsDscr ?? 1.25;
  const failDscr = Math.min(1.1, Math.max(0.5, minDscr - 0.15));
  const minLraMos = opts?.minLraMonths ?? 9.0;
  const failLraMos = Math.min(6.0, Math.max(0, minLraMos - 3.0));
  const minWaltYrs = opts?.minLeaseWaltYrs ?? 3.5;
  const failWaltYrs = Math.min(2.0, Math.max(0, minWaltYrs - 1.5));
  const minIgPct = opts?.minIgLesseePct ?? 60.0;
  const failIgPct = Math.min(35.0, Math.max(0, minIgPct - 25.0));
  const maxLesseeConc = opts?.maxLesseeConcPct ?? 15.0;
  const failLesseeConc = Math.max(25.0, maxLesseeConc + 10.0);
  const maxTankPct = opts?.maxTankCarPct ?? 65.0;
  const failTankPct = Math.max(85.0, maxTankPct + 20.0);
  const baseMat = opts?.materialityAbs !== undefined ? Math.max(0, opts.materialityAbs) : 10_000;
  const moneyTol = (refVal: number): number => (baseMat === 0 ? 1e-6 : Math.max(baseMat, Math.abs(refVal) * 0.005));

  const hasDomainMetric = (Object.keys(m) as MetricKey[]).some((k) => RAILCAR_DOMAIN_KEYS.has(k));
  if (!parsed.hasAnchor || (parsed.negatedAnchor && !hasDomainMetric)) {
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
      metrics: { railcarScore: 0, railcarGrade: "F" },
      lessees: [],
      checks: [],
      warnings: [
        parsed.negatedAnchor
          ? "Negated Railcar / Rolling-Stock ABS scope statement detected with insufficient fleet metrics."
          : "No Railcar, Rolling-Stock, HM-201 Tank-Car, or Appraised Fleet Value (AFV) ABS anchors detected.",
      ],
      summary: "INCOMPLETE — Document is not anchored to a Railcar / Rolling-Stock Operating-Lease ABS model.",
    };
  }

  // RAILABS-ERR
  if (parsed.formulaErrors.length > 0 || parsed.staleFormulaCells.length > 0) {
    const errRefs = parsed.formulaErrors.slice(0, 6).map((e) => ({ sheet: e.sheet, address: e.address, label: e.code }));
    const staleRefs = parsed.staleFormulaCells.slice(0, 6).map((e) => ({ sheet: e.sheet, address: e.address, label: "STALE" }));
    checks.push({
      id: "RAILABS-ERR",
      category: "Formula & Integrity Gate",
      title: "Railcar ABS Workbook Formula Error & Stale Cache Gate",
      status: parsed.formulaErrors.length > 0 ? "FAIL" : "WATCH",
      expected: "0 formula errors & 0 stale cached formulas",
      actual: `${parsed.formulaErrors.length} error(s), ${parsed.staleFormulaCells.length} stale`,
      detail:
        parsed.formulaErrors.length > 0
          ? `Found ${parsed.formulaErrors.length} formula error(s) in railcar ABS sheets: ${parsed.formulaErrors.slice(0, 4).map((e) => `${e.sheet}!${e.address} (${e.code})`).join(", ")}.`
          : `Found ${parsed.staleFormulaCells.length} stale cached formula cell(s) in railcar ABS sheets.`,
      refs: [...errRefs, ...staleRefs].slice(0, 6),
    });
  }

  // RAILABS-NEG
  const negViolations: Array<{ label: string; value: number; ref: RailcarAbsCellRef }> = [];
  const mustBeNonNeg: MetricKey[] = [
    "totalFleetCars",
    "onLeaseCars",
    "idleCars",
    "fleetUtilizationPct",
    "waFleetAgeYrs",
    "waRemainingUsefulLifeYrs",
    "tankCarSharePct",
    "appraisedFleetValue",
    "avgValuePerCar",
    "avgMonthlyLeaseRate",
    "annualLeaseRevenue",
    "ancillaryPerDiemRevenue",
    "totalGrossRevenue",
    "maintenanceExpense",
    "tankQualReserveExpense",
    "storageAndInsuranceExpense",
    "servicerManagementFee",
    "totalFleetExpenses",
    "maintenanceToRevPct",
    "classANotes",
    "classBNotes",
    "classCNotes",
    "totalAbsNotes",
    "seniorLtvPct",
    "totalLtvPct",
    "annualDebtService",
    "liquidityReserveBalance",
    "liquidityReserveMonths",
    "leaseWaltYrs",
    "ardYrs",
  ];
  for (const k of mustBeNonNeg) {
    const ext = m[k];
    if (ext && ext.value < 0) negViolations.push({ label: ext.label, value: ext.value, ref: ext.ref });
  }
  for (const o of parsed.lessees) {
    const baseRef = o.refs[0] ?? { sheet: "Lessees", address: "A1", label: o.lessee };
    if (o.carCount !== undefined && o.carCount < 0) negViolations.push({ label: `${o.lessee} Cars`, value: o.carCount, ref: baseRef });
    if (o.monthlyRatePerCar !== undefined && o.monthlyRatePerCar < 0) negViolations.push({ label: `${o.lessee} Monthly Rate`, value: o.monthlyRatePerCar, ref: baseRef });
    if (o.sharePct !== undefined && o.sharePct < 0) negViolations.push({ label: `${o.lessee} Share (%)`, value: o.sharePct, ref: baseRef });
  }
  if (negViolations.length > 0) {
    checks.push({
      id: "RAILABS-NEG",
      category: "Formula & Integrity Gate",
      title: "Fleet & Securitization Non-Negativity Gate",
      status: "FAIL",
      expected: "All fleet count, AFV, lease rent, expense, ABS note & reserve metrics >= 0",
      actual: `${negViolations.length} negative metric(s)`,
      detail: `Impossible negative values detected: ${negViolations.slice(0, 4).map((v) => `${v.label} = ${v.value}`).join("; ")}.`,
      refs: negViolations.slice(0, 6).map((v) => v.ref),
    });
  }

  const totalCars = m.totalFleetCars?.value;
  const onLease = m.onLeaseCars?.value;
  const idle = m.idleCars?.value;
  const effUtil =
    m.fleetUtilizationPct?.value ??
    (totalCars !== undefined && totalCars > 0 && onLease !== undefined ? (onLease / totalCars) * 100 : undefined);
  const effOnLease =
    onLease ??
    (totalCars !== undefined && effUtil !== undefined ? (totalCars * effUtil) / 100 : undefined);

  // RAILABS-01A: Fleet Count Rollforward, Utilization & AAR Rule 88 Age/Remaining Useful Life
  if (totalCars !== undefined || effUtil !== undefined || m.waFleetAgeYrs !== undefined || m.waRemainingUsefulLifeYrs !== undefined) {
    const refs = [
      m.totalFleetCars?.ref,
      m.onLeaseCars?.ref,
      m.idleCars?.ref,
      m.fleetUtilizationPct?.ref,
      m.waFleetAgeYrs?.ref,
      m.waRemainingUsefulLifeYrs?.ref,
    ].filter((x): x is RailcarAbsCellRef => Boolean(x));
    const issues: string[] = [];
    let status: RailcarAbsCheckStatus = "PASS";

    if (totalCars !== undefined && totalCars <= 0) {
      status = "FAIL";
      issues.push("Total fleet railcars must be > 0");
    }
    if (totalCars !== undefined && onLease !== undefined && onLease > totalCars + 1e-6) {
      status = "FAIL";
      issues.push(`On-lease cars (${fmtCars(onLease)}) exceed total fleet (${fmtCars(totalCars)})`);
    }
    if (totalCars !== undefined && onLease !== undefined && idle !== undefined) {
      if (Math.abs(onLease + idle - totalCars) > Math.max(2, totalCars * 0.005)) {
        status = "FAIL";
        issues.push(`On-lease (${fmtCars(onLease)}) + Idle (${fmtCars(idle)}) ≠ Total Fleet (${fmtCars(totalCars)})`);
      }
    }
    if (totalCars !== undefined && totalCars > 0 && onLease !== undefined && m.fleetUtilizationPct !== undefined) {
      const expUtil = (onLease / totalCars) * 100;
      if (Math.abs(m.fleetUtilizationPct.value - expUtil) > 1.0) {
        status = "FAIL";
        issues.push(`Reported utilization (${fmtPct(m.fleetUtilizationPct.value, 1)}) ≠ On-Lease / Total (${fmtPct(expUtil, 1)})`);
      }
    }
    if (effUtil !== undefined) {
      if (effUtil > 100.5 || effUtil < failUtilPct) {
        status = "FAIL";
        issues.push(`Fleet utilization (${fmtPct(effUtil, 1)}) breaches ABS early-amortization floor (${failUtilPct.toFixed(0)}%–100%)`);
      } else if (effUtil < minUtilPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Fleet utilization (${fmtPct(effUtil, 1)}) below institutional benchmark ${fmtPct(minUtilPct, 1)}`);
      }
    }
    if (m.waFleetAgeYrs !== undefined) {
      if (m.waFleetAgeYrs.value > failAgeYrs) {
        status = "FAIL";
        issues.push(`WA fleet age (${m.waFleetAgeYrs.value.toFixed(1)} yrs) exceeds ${failAgeYrs.toFixed(0)}-yr retirement cliff`);
      } else if (m.waFleetAgeYrs.value > maxAgeYrs) {
        if (status === "PASS") status = "WATCH";
        issues.push(`WA fleet age (${m.waFleetAgeYrs.value.toFixed(1)} yrs) exceeds ${maxAgeYrs.toFixed(0)}-yr benchmark`);
      }
    }
    if (m.waRemainingUsefulLifeYrs !== undefined) {
      if (m.waRemainingUsefulLifeYrs.value < 8.0) {
        status = "FAIL";
        issues.push(`WA remaining useful life (${m.waRemainingUsefulLifeYrs.value.toFixed(1)} yrs) < 8.0-yr ABS tail minimum`);
      } else if (m.waRemainingUsefulLifeYrs.value < 15.0) {
        if (status === "PASS") status = "WATCH";
        issues.push(`WA remaining useful life (${m.waRemainingUsefulLifeYrs.value.toFixed(1)} yrs) below 15.0-yr benchmark`);
      }
    }
    if (m.waFleetAgeYrs !== undefined && m.waRemainingUsefulLifeYrs !== undefined) {
      const totalLife = m.waFleetAgeYrs.value + m.waRemainingUsefulLifeYrs.value;
      if (totalLife > 52.0) {
        status = "FAIL";
        issues.push(`Age + RUL (${totalLife.toFixed(1)} yrs) exceeds AAR Rule 88 statutory 50-yr railcar service limit`);
      } else if (totalLife > 50.0) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Age + RUL (${totalLife.toFixed(1)} yrs) slightly exceeds AAR Rule 88 50-yr statutory limit — confirm rebuild extension`);
      }
    }

    checks.push({
      id: "RAILABS-01A",
      category: "Fleet Utilization, AAR Useful Life & Appraised Valuation",
      title: "Fleet Utilization, Car Count Rollforward & AAR Rule 88 Age/Useful Life",
      status,
      expected: `Util >= ${fmtPct(minUtilPct, 1)} · Age <= ${maxAgeYrs.toFixed(0)} yrs · RUL >= 15 yrs · Age+RUL <= 50 yrs`,
      actual: `${fmtCars(totalCars)} · Util ${fmtPct(effUtil, 1)} · Age ${m.waFleetAgeYrs !== undefined ? `${m.waFleetAgeYrs.value.toFixed(1)}y` : "—"} · RUL ${m.waRemainingUsefulLifeYrs !== undefined ? `${m.waRemainingUsefulLifeYrs.value.toFixed(1)}y` : "—"}`,
      detail:
        issues.length === 0
          ? `Fleet counts (${fmtCars(totalCars)}, ${fmtPct(effUtil, 1)} utilized) and AAR Rule 88 service life profile reconcile cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // RAILABS-01B: Appraised Fleet Value (AFV), Avg Car Value & Annualized Gross Lease Revenue Tie
  const afv = m.appraisedFleetValue?.value;
  const computedAvgVal = afv !== undefined && totalCars !== undefined && totalCars > 0 ? afv / totalCars : undefined;
  const effAvgVal = m.avgValuePerCar?.value ?? computedAvgVal;
  const monthlyRate = m.avgMonthlyLeaseRate?.value;
  const computedAnnLeaseRev =
    effOnLease !== undefined && monthlyRate !== undefined ? effOnLease * monthlyRate * 12 : undefined;
  const effLeaseRev = m.annualLeaseRevenue?.value ?? computedAnnLeaseRev;

  if (afv !== undefined || effLeaseRev !== undefined) {
    const refs = [
      m.appraisedFleetValue?.ref,
      m.avgValuePerCar?.ref,
      m.avgMonthlyLeaseRate?.ref,
      m.annualLeaseRevenue?.ref,
      m.totalFleetCars?.ref,
      m.onLeaseCars?.ref,
    ].filter((x): x is RailcarAbsCellRef => Boolean(x));
    const issues: string[] = [];
    let status: RailcarAbsCheckStatus = "PASS";

    if (computedAvgVal !== undefined && m.avgValuePerCar !== undefined) {
      const carTol = baseMat === 0 ? 1e-4 : Math.max(500, computedAvgVal * 0.015);
      if (Math.abs(m.avgValuePerCar.value - computedAvgVal) > carTol) {
        status = "FAIL";
        issues.push(`Avg Value/Car (${fmtMoney(m.avgValuePerCar.value, ccy)}) ≠ AFV / Total Fleet (${fmtMoney(computedAvgVal, ccy)})`);
      }
    }
    if (effAvgVal !== undefined && (isUsd || ccy === "EUR" || ccy === "GBP")) {
      if (effAvgVal > 350_000 || effAvgVal < 15_000) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Avg appraised car value (${fmtMoney(effAvgVal, ccy)}/car) outside typical ${ccySymbol(ccy)}15K–${ccySymbol(ccy)}350K rolling-stock range`);
      }
    }
    if (computedAnnLeaseRev !== undefined && m.annualLeaseRevenue !== undefined) {
      if (Math.abs(m.annualLeaseRevenue.value - computedAnnLeaseRev) > moneyTol(computedAnnLeaseRev)) {
        status = "FAIL";
        issues.push(`Annual Lease Revenue (${fmtMoney(m.annualLeaseRevenue.value, ccy)}) ≠ On-Lease Cars × Monthly Rate × 12 (${fmtMoney(computedAnnLeaseRev, ccy)})`);
      }
    }

    checks.push({
      id: "RAILABS-01B",
      category: "Fleet Utilization, AAR Useful Life & Appraised Valuation",
      title: "Appraised Fleet Value (AFV) & Annualized Gross Lease Revenue Tie",
      status,
      expected: "Avg Value = AFV / Fleet · Annual Lease Rev = On-Lease × Monthly Rent × 12",
      actual: `AFV ${fmtMoney(afv, ccy)} (${fmtMoney(effAvgVal, ccy)}/car) · Lease Rev ${fmtMoney(effLeaseRev, ccy)}`,
      detail:
        issues.length === 0
          ? `Collateral appraisal (${fmtMoney(afv, ccy)} AFV) and annualized railcar lease revenue (${fmtMoney(effLeaseRev, ccy)}) tie cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // RAILABS-02A: Maintenance, HM-201 Reserve & Fees to Net Cash Flow (NCF) Bridge
  const ancRev = m.ancillaryPerDiemRevenue?.value ?? 0;
  const effGrossRev = m.totalGrossRevenue?.value ?? (effLeaseRev !== undefined ? effLeaseRev + ancRev : undefined);
  const expParts = [
    m.maintenanceExpense?.value,
    m.tankQualReserveExpense?.value,
    m.storageAndInsuranceExpense?.value,
    m.servicerManagementFee?.value,
  ].filter((x): x is number => x !== undefined);
  const computedExp = expParts.length >= 2 ? expParts.reduce((a, b) => a + b, 0) : undefined;
  const effExp = m.totalFleetExpenses?.value ?? (expParts.length > 0 ? expParts.reduce((a, b) => a + b, 0) : undefined);
  const maintTotal =
    m.maintenanceExpense !== undefined ? m.maintenanceExpense.value + (m.tankQualReserveExpense?.value ?? 0) : undefined;
  const computedMaintPct =
    maintTotal !== undefined && effGrossRev !== undefined && effGrossRev > 0 ? (maintTotal / effGrossRev) * 100 : undefined;
  const effMaintPct = m.maintenanceToRevPct?.value ?? computedMaintPct;

  if (effExp !== undefined || m.netCashFlow !== undefined || effMaintPct !== undefined) {
    const refs = [
      m.totalGrossRevenue?.ref,
      m.maintenanceExpense?.ref,
      m.tankQualReserveExpense?.ref,
      m.storageAndInsuranceExpense?.ref,
      m.servicerManagementFee?.ref,
      m.totalFleetExpenses?.ref,
      m.netCashFlow?.ref,
    ].filter((x): x is RailcarAbsCellRef => Boolean(x));
    const issues: string[] = [];
    let status: RailcarAbsCheckStatus = "PASS";

    if (m.totalGrossRevenue !== undefined && m.annualLeaseRevenue !== undefined) {
      const expGross = m.annualLeaseRevenue.value + ancRev;
      if (Math.abs(m.totalGrossRevenue.value - expGross) > moneyTol(expGross)) {
        status = "FAIL";
        issues.push(`Total Gross Revenue (${fmtMoney(m.totalGrossRevenue.value, ccy)}) ≠ Lease + Per-Diem Revenue (${fmtMoney(expGross, ccy)})`);
      }
    }
    if (m.totalFleetExpenses !== undefined && computedExp !== undefined) {
      if (Math.abs(m.totalFleetExpenses.value - computedExp) > moneyTol(computedExp)) {
        if (parsed.unmappedExpenseLabels.length > 0 && m.totalFleetExpenses.value > computedExp) {
          if (status === "PASS") status = "WATCH";
          const note = `Additional fleet expenses (${parsed.unmappedExpenseLabels.slice(0, 3).join(", ")}) account for ${fmtMoney(m.totalFleetExpenses.value - computedExp, ccy)}`;
          issues.push(note);
          warnings.push(`${note}.`);
        } else {
          status = "FAIL";
          issues.push(`Total Fleet Expenses (${fmtMoney(m.totalFleetExpenses.value, ccy)}) ≠ Maint + HM-201 + Storage + Servicer (${fmtMoney(computedExp, ccy)})`);
        }
      }
    }
    if (m.netCashFlow !== undefined && effGrossRev !== undefined && effExp !== undefined) {
      const impliedNcf = effGrossRev - effExp;
      if (Math.abs(m.netCashFlow.value - impliedNcf) > moneyTol(impliedNcf)) {
        status = "FAIL";
        issues.push(`Reported NCF (${fmtMoney(m.netCashFlow.value, ccy)}) ≠ Gross Revenue − Fleet Expenses (${fmtMoney(impliedNcf, ccy)})`);
      }
    }
    if (m.maintenanceToRevPct !== undefined && computedMaintPct !== undefined && Math.abs(m.maintenanceToRevPct.value - computedMaintPct) > 1.0) {
      status = "FAIL";
      issues.push(`Reported Maintenance/Rev (${fmtPct(m.maintenanceToRevPct.value, 1)}) ≠ (Maint + HM-201) / Gross Rev (${fmtPct(computedMaintPct, 1)})`);
    }
    if (effMaintPct !== undefined) {
      if (effMaintPct > failMaintPct) {
        status = "FAIL";
        issues.push(`Maintenance + HM-201 burden (${fmtPct(effMaintPct, 1)}) exceeds ${fmtPct(failMaintPct, 1)} hard ceiling`);
      } else if (effMaintPct > maxMaintPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Maintenance + HM-201 burden (${fmtPct(effMaintPct, 1)}) above ${fmtPct(maxMaintPct, 1)} target`);
      }
    }

    checks.push({
      id: "RAILABS-02A",
      category: "Maintenance/HM-201 NCF Bridge & ABS Capital Stack (LTV/OC)",
      title: "Maintenance, HM-201 Tank Qualification & Servicer Fees to NCF Bridge",
      status,
      expected: `NCF = Gross Rev − Fleet Expenses · Maint/Rev <= ${fmtPct(maxMaintPct, 1)}`,
      actual: `Gross Rev ${fmtMoney(effGrossRev, ccy)} · Exp ${fmtMoney(effExp, ccy)} · NCF ${fmtMoney(m.netCashFlow?.value, ccy)} · Maint ${fmtPct(effMaintPct, 1)}`,
      detail:
        issues.length === 0
          ? `Fleet operating expenses (${fmtMoney(effExp, ccy)}, ${fmtPct(effMaintPct, 1)} maintenance burden) and Net Cash Flow (${fmtMoney(m.netCashFlow?.value, ccy)}) reconcile cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // RAILABS-02B: ABS Tranche Sum, Senior LTV, Total LTV & Overcollateralization (OC)
  const clsA = m.classANotes?.value;
  const clsB = m.classBNotes?.value;
  const clsC = m.classCNotes?.value;
  const trancheVals = [clsA, clsB, clsC].filter((x): x is number => x !== undefined);
  const computedNotes = trancheVals.length >= 2 ? trancheVals.reduce((a, b) => a + b, 0) : clsA;
  const effNotes = m.totalAbsNotes?.value ?? computedNotes;
  const computedSrLtv = clsA !== undefined && afv !== undefined && afv > 0 ? (clsA / afv) * 100 : undefined;
  const computedTotLtv = effNotes !== undefined && afv !== undefined && afv > 0 ? (effNotes / afv) * 100 : undefined;
  const effSrLtv = m.seniorLtvPct?.value ?? computedSrLtv;
  const effTotLtv = m.totalLtvPct?.value ?? computedTotLtv;
  const computedOc = effTotLtv !== undefined ? 100 - effTotLtv : undefined;
  const effOc = m.overcollateralizationPct?.value ?? computedOc;

  if (effNotes !== undefined || effTotLtv !== undefined || effSrLtv !== undefined) {
    const refs = [
      m.classANotes?.ref,
      m.classBNotes?.ref,
      m.classCNotes?.ref,
      m.totalAbsNotes?.ref,
      m.appraisedFleetValue?.ref,
      m.seniorLtvPct?.ref,
      m.totalLtvPct?.ref,
      m.overcollateralizationPct?.ref,
    ].filter((x): x is RailcarAbsCellRef => Boolean(x));
    const issues: string[] = [];
    let status: RailcarAbsCheckStatus = "PASS";

    if (clsA !== undefined && (clsB !== undefined || clsC !== undefined) && m.totalAbsNotes !== undefined) {
      const sumTranches = clsA + (clsB ?? 0) + (clsC ?? 0);
      if (Math.abs(m.totalAbsNotes.value - sumTranches) > moneyTol(sumTranches)) {
        const trancheLabel = clsC !== undefined ? "Class A + Class B + Class C" : "Class A + Class B";
        status = "FAIL";
        issues.push(`Total ABS Notes (${fmtMoney(m.totalAbsNotes.value, ccy)}) ≠ ${trancheLabel} (${fmtMoney(sumTranches, ccy)})`);
      }
    }
    if (computedSrLtv !== undefined && m.seniorLtvPct !== undefined && Math.abs(m.seniorLtvPct.value - computedSrLtv) > 1.0) {
      status = "FAIL";
      issues.push(`Reported Senior LTV (${fmtPct(m.seniorLtvPct.value, 1)}) ≠ Class A / AFV (${fmtPct(computedSrLtv, 1)})`);
    }
    if (computedTotLtv !== undefined && m.totalLtvPct !== undefined && Math.abs(m.totalLtvPct.value - computedTotLtv) > 1.0) {
      status = "FAIL";
      issues.push(`Reported Total LTV (${fmtPct(m.totalLtvPct.value, 1)}) ≠ Total Notes / AFV (${fmtPct(computedTotLtv, 1)})`);
    }
    if (computedOc !== undefined && m.overcollateralizationPct !== undefined && Math.abs(m.overcollateralizationPct.value - computedOc) > 1.0) {
      status = "FAIL";
      issues.push(`Reported OC (${fmtPct(m.overcollateralizationPct.value, 1)}) ≠ 100% − Total LTV (${fmtPct(computedOc, 1)})`);
    }
    if (effSrLtv !== undefined) {
      if (effSrLtv > failSrLtv) {
        status = "FAIL";
        issues.push(`Class A Senior LTV (${fmtPct(effSrLtv, 1)}) breaches hard advance cap ${fmtPct(failSrLtv, 1)}`);
      } else if (effSrLtv > maxSrLtv) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Class A Senior LTV (${fmtPct(effSrLtv, 1)}) exceeds target ${fmtPct(maxSrLtv, 1)}`);
      }
    }
    if (effTotLtv !== undefined) {
      if (effTotLtv > failTotLtv) {
        status = "FAIL";
        issues.push(`Total ABS LTV (${fmtPct(effTotLtv, 1)}) breaches hard advance cap ${fmtPct(failTotLtv, 1)}`);
      } else if (effTotLtv > maxTotLtv) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Total ABS LTV (${fmtPct(effTotLtv, 1)}) exceeds target ${fmtPct(maxTotLtv, 1)}`);
      }
    }

    checks.push({
      id: "RAILABS-02B",
      category: "Maintenance/HM-201 NCF Bridge & ABS Capital Stack (LTV/OC)",
      title: "ABS Tranche Stack, Senior/Total LTV & Overcollateralization (OC)",
      status,
      expected: `Senior LTV <= ${fmtPct(maxSrLtv, 1)} · Total LTV <= ${fmtPct(maxTotLtv, 1)} · OC = 100% − LTV`,
      actual: `Notes ${fmtMoney(effNotes, ccy)} · Sr LTV ${fmtPct(effSrLtv, 1)} · Tot LTV ${fmtPct(effTotLtv, 1)} · OC ${fmtPct(effOc, 1)}`,
      detail:
        issues.length === 0
          ? `ABS capital stack (${fmtMoney(effNotes, ccy)} total notes, ${fmtPct(effSrLtv, 1)} Senior LTV, ${fmtPct(effOc, 1)} OC) satisfies rating-agency advance-rate bounds.`
          : issues.join("; "),
      refs,
    });
  }

  // RAILABS-03A: ABS DSCR Cash-Trap & Rapid-Amortization Triggers
  const computedDscr =
    m.netCashFlow !== undefined && m.annualDebtService !== undefined && m.annualDebtService.value > 0
      ? m.netCashFlow.value / m.annualDebtService.value
      : undefined;
  const effDscr = m.absDscr?.value ?? computedDscr;

  if (effDscr !== undefined) {
    const refs = [m.netCashFlow?.ref, m.annualDebtService?.ref, m.absDscr?.ref].filter(
      (x): x is RailcarAbsCellRef => Boolean(x),
    );
    const issues: string[] = [];
    let status: RailcarAbsCheckStatus = "PASS";

    if (computedDscr !== undefined && m.absDscr !== undefined && Math.abs(m.absDscr.value - computedDscr) > 0.05) {
      status = "FAIL";
      issues.push(`Reported ABS DSCR (${fmtMult(m.absDscr.value)}) ≠ NCF / Debt Service (${fmtMult(computedDscr)})`);
    }
    if (effDscr < failDscr) {
      status = "FAIL";
      issues.push(`ABS DSCR (${fmtMult(effDscr)}) breaches Rapid Amortization Trigger (< ${fmtMult(failDscr)})`);
    } else if (effDscr < minDscr) {
      if (status === "PASS") status = "WATCH";
      issues.push(`ABS DSCR (${fmtMult(effDscr)}) inside Cash-Trap Trigger band (< ${fmtMult(minDscr)})`);
    }

    checks.push({
      id: "RAILABS-03A",
      category: "ABS DSCR Triggers, 9-Month Liquidity Reserve & WALT",
      title: "ABS Debt Service Coverage Ratio (DSCR) & Cash-Trap / Rapid-Amort Triggers",
      status,
      expected: `DSCR >= ${fmtMult(minDscr)} (Rapid Amort < ${fmtMult(failDscr)})`,
      actual: `ABS DSCR ${fmtMult(effDscr)}`,
      detail:
        issues.length === 0
          ? `ABS DSCR (${fmtMult(effDscr)}) clears Cash-Trap and Rapid Amortization covenants with clean headroom.`
          : issues.join("; "),
      refs,
    });
  }

  // RAILABS-03B: 9-Month Liquidity Reserve Account (LRA) & Lease WALT / ARD
  const impliedPiLraMos =
    m.liquidityReserveBalance !== undefined && m.annualDebtService !== undefined && m.annualDebtService.value > 0
      ? m.liquidityReserveBalance.value / (m.annualDebtService.value / 12)
      : undefined;
  const effLraMos = m.liquidityReserveMonths?.value ?? impliedPiLraMos;
  if (effLraMos !== undefined || m.liquidityReserveBalance !== undefined || m.leaseWaltYrs !== undefined || m.ardYrs !== undefined) {
    const refs = [
      m.liquidityReserveBalance?.ref,
      m.liquidityReserveMonths?.ref,
      m.annualDebtService?.ref,
      m.leaseWaltYrs?.ref,
      m.ardYrs?.ref,
    ].filter((x): x is RailcarAbsCellRef => Boolean(x));
    const issues: string[] = [];
    let status: RailcarAbsCheckStatus = "PASS";

    if (m.liquidityReserveMonths !== undefined && impliedPiLraMos !== undefined) {
      // Railcar ABS LRA is commonly interest-only (~40–70% of P&I); flag severe underfunding (< 20% of stated LRA months or < 1.0 mo P&I when claiming >= 6 mos).
      if (impliedPiLraMos < Math.min(1.0, m.liquidityReserveMonths.value * 0.25) && m.liquidityReserveMonths.value >= 3.0) {
        status = "FAIL";
        issues.push(
          `Funded LRA balance (${fmtMoney(m.liquidityReserveBalance?.value, ccy)}, ${impliedPiLraMos.toFixed(1)} mos P&I) grossly underfunds reported ${m.liquidityReserveMonths.value.toFixed(1)}-mo LRA`,
        );
      }
    }
    if (effLraMos !== undefined) {
      if (effLraMos < failLraMos) {
        status = "FAIL";
        issues.push(`Liquidity Reserve (${effLraMos.toFixed(1)} mos) breaches ${failLraMos.toFixed(0)}-mo rating-agency floor`);
      } else if (effLraMos < minLraMos) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Liquidity Reserve (${effLraMos.toFixed(1)} mos) below standard ${minLraMos.toFixed(0)}-mo Railcar ABS LRA`);
      }
    }
    if (m.leaseWaltYrs !== undefined) {
      if (m.leaseWaltYrs.value < failWaltYrs) {
        status = "FAIL";
        issues.push(`Lease WALT (${m.leaseWaltYrs.value.toFixed(1)} yrs) below ${failWaltYrs.toFixed(1)}-yr remarketing floor`);
      } else if (m.leaseWaltYrs.value < minWaltYrs) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Lease WALT (${m.leaseWaltYrs.value.toFixed(1)} yrs) below ${minWaltYrs.toFixed(1)}-yr benchmark`);
      }
    }
    if (m.ardYrs !== undefined && m.ardYrs.value > 12.0) {
      if (status === "PASS") status = "WATCH";
      issues.push(`Extended ARD (${m.ardYrs.value.toFixed(1)} yrs > 12 yrs) increases refinancing-window uncertainty`);
    }

    checks.push({
      id: "RAILABS-03B",
      category: "ABS DSCR Triggers, 9-Month Liquidity Reserve & WALT",
      title: "9-Month Liquidity Reserve Account (LRA) & Remaining Lease WALT",
      status,
      expected: `LRA >= ${minLraMos.toFixed(0)} mos · Lease WALT >= ${minWaltYrs.toFixed(1)} yrs`,
      actual: `LRA ${effLraMos !== undefined ? `${effLraMos.toFixed(1)} mos` : "—"} · WALT ${m.leaseWaltYrs !== undefined ? `${m.leaseWaltYrs.value.toFixed(1)} yrs` : "—"} · ARD ${m.ardYrs !== undefined ? `${m.ardYrs.value.toFixed(1)} yrs` : "—"}`,
      detail:
        issues.length === 0
          ? `Liquidity reserve (${effLraMos !== undefined ? `${effLraMos.toFixed(1)} mos LRA` : "—"}) and remaining lease WALT (${m.leaseWaltYrs !== undefined ? `${m.leaseWaltYrs.value.toFixed(1)} yrs` : "—"}) support ABS stability.`
          : issues.join("; "),
      refs,
    });
  }

  // RAILABS-04A: Railcar Lessee Credit Quality (IG Mix), Subsidiary-Normalized Single-Lessee Cap & Tank-Car Concentration
  const lessees = parsed.lessees;
  let igLesseeSharePct: number | undefined;
  let maxLesseeSharePct: number | undefined;
  let maxLesseeName: string | undefined;

  if (lessees.length > 0 || m.tankCarSharePct !== undefined) {
    const issues: string[] = [];
    let status: RailcarAbsCheckStatus = "PASS";
    const refs: RailcarAbsCellRef[] = [...(m.tankCarSharePct ? [m.tankCarSharePct.ref] : [])];

    if (m.tankCarSharePct !== undefined) {
      if (m.tankCarSharePct.value > failTankPct) {
        status = "FAIL";
        issues.push(`Tank-car concentration (${fmtPct(m.tankCarSharePct.value, 1)}) exceeds ${fmtPct(failTankPct, 1)} HM-201 hazmat ceiling`);
      } else if (m.tankCarSharePct.value > maxTankPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Elevated tank-car concentration (${fmtPct(m.tankCarSharePct.value, 1)} > ${fmtPct(maxTankPct, 1)} target)`);
      }
    }

    if (lessees.length > 0) {
      const carRows = lessees.filter((o) => o.carCount !== undefined);
      const sumCars = carRows.reduce((s, o) => s + (o.carCount ?? 0), 0);
      const shareRowsAll = lessees.every((o) => o.sharePct !== undefined);
      const sumShare = shareRowsAll ? lessees.reduce((s, o) => s + (o.sharePct ?? 0), 0) : 0;
      const useCarWeights = carRows.length === lessees.length && sumCars > 0;

      if (useCarWeights && totalCars !== undefined && sumCars > totalCars * 1.02) {
        status = "FAIL";
        issues.push(`Lessee schedule cars (${fmtCars(sumCars)}) exceed total fleet (${fmtCars(totalCars)})`);
      }
      if (shareRowsAll && sumShare > 101.5) {
        status = "FAIL";
        issues.push(`Lessee schedule shares (${fmtPct(sumShare, 1)}) exceed 100.0%`);
      }

      const groups = new Map<string, { label: string; weight: number; igWeight: number; refs: RailcarAbsCellRef[] }>();
      let totalWeight = 0;
      let totalIg = 0;
      let totalRated = 0;
      const baseDenom =
        shareRowsAll && sumShare > 0
          ? sumShare <= 101.5
            ? 100
            : sumShare
          : useCarWeights && totalCars !== undefined && totalCars >= sumCars
            ? totalCars
            : useCarWeights
              ? sumCars
              : lessees.length;
      if (!(shareRowsAll && sumShare > 0) && useCarWeights && totalCars === undefined) {
        warnings.push("Total fleet car count omitted; lessee concentrations are weighted against listed lessee cars only.");
      }

      for (const o of lessees) {
        const w =
          shareRowsAll && sumShare > 0
            ? (o.sharePct! / baseDenom) * 100
            : useCarWeights
              ? (o.carCount! / baseDenom) * 100
              : 100 / lessees.length;
        totalWeight += w;
        const g = groups.get(o.lesseeGroup) ?? { label: o.lessee, weight: 0, igWeight: 0, refs: [] };
        g.weight += w;
        if (o.isInvestmentGrade !== undefined) {
          totalRated += w;
          if (o.isInvestmentGrade) {
            g.igWeight += w;
            totalIg += w;
          }
        }
        g.refs.push(...o.refs);
        groups.set(o.lesseeGroup, g);
      }

      const anyRated = totalRated > 0;
      if (anyRated && totalWeight > 0) igLesseeSharePct = (totalIg / totalWeight) * 100;

      let topGroup: { label: string; share: number; refs: RailcarAbsCellRef[] } | undefined;
      for (const g of groups.values()) {
        if (!topGroup || g.weight > topGroup.share) topGroup = { label: g.label, share: g.weight, refs: g.refs };
      }

      if (topGroup) {
        maxLesseeSharePct = topGroup.share;
        maxLesseeName = topGroup.label;
        refs.push(...topGroup.refs.slice(0, 3));

        if (!anyRated) {
          if (status === "PASS") status = "WATCH";
          issues.push("Lessee credit ratings missing — verify IG obligor mix");
        } else if (igLesseeSharePct !== undefined) {
          if (igLesseeSharePct < failIgPct) {
            status = "FAIL";
            issues.push(`IG lessee mix (${fmtPct(igLesseeSharePct, 1)}) below hard floor ${fmtPct(failIgPct, 1)}`);
          } else if (igLesseeSharePct < minIgPct) {
            if (status === "PASS") status = "WATCH";
            issues.push(`IG lessee mix (${fmtPct(igLesseeSharePct, 1)}) below target ${fmtPct(minIgPct, 1)}`);
          }
        }
        if (topGroup.share > failLesseeConc) {
          status = "FAIL";
          issues.push(`Single-lessee group (${topGroup.label} at ${fmtPct(topGroup.share, 1)}) breaches ${fmtPct(failLesseeConc, 1)} ABS cap`);
        } else if (topGroup.share > maxLesseeConc) {
          if (status === "PASS") status = "WATCH";
          issues.push(`Single-lessee group (${topGroup.label} at ${fmtPct(topGroup.share, 1)}) exceeds ${fmtPct(maxLesseeConc, 1)} target`);
        }
      }
    }

    checks.push({
      id: "RAILABS-04A",
      category: "Lessee Credit Quality & Fleet Concentration",
      title: "Lessee Credit Mix (IG %), Single-Lessee Cap & Tank-Car Concentration",
      status,
      expected: `IG >= ${fmtPct(minIgPct, 1)} · Top Lessee <= ${fmtPct(maxLesseeConc, 1)} · Tank <= ${fmtPct(maxTankPct, 1)}`,
      actual: `IG ${igLesseeSharePct !== undefined ? fmtPct(igLesseeSharePct, 1) : "—"} · Top ${maxLesseeName ?? "—"} (${fmtPct(maxLesseeSharePct, 1)}) · Tank ${fmtPct(m.tankCarSharePct?.value, 1)}`,
      detail:
        issues.length === 0
          ? lessees.length > 0
            ? `Diversified railcar lessee pool (${fmtPct(igLesseeSharePct, 1)} IG, top lessee ${maxLesseeName ?? "—"} at ${fmtPct(maxLesseeSharePct, 1)}, tank share ${fmtPct(m.tankCarSharePct?.value, 1)}) clears ABS concentration limits.`
            : `Fleet tank-car concentration (${fmtPct(m.tankCarSharePct?.value, 1)}) clears ABS HM-201 hazmat limits.`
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
      metrics: { railcarScore: 0, railcarGrade: "F" },
      lessees: parsed.lessees,
      checks: [],
      warnings: ["Detected Railcar / Rolling-Stock ABS anchor but insufficient quantitative metrics to execute deterministic checks."],
      summary: "INCOMPLETE — Insufficient Railcar ABS metrics extracted.",
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const watchCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  let score = Math.max(0, Math.min(100, 100 - failCount * 20 - watchCount * 8));
  if (failCount > 0) score = Math.min(score, 40);
  const grade: RailcarAbsMetrics["railcarGrade"] =
    score >= 95 ? "A+" : score >= 85 ? "A" : score >= 75 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  const overallStatus: RailcarAbsOverallStatus = failCount > 0 ? "FAIL" : watchCount > 0 ? "WATCH" : "PASS";

  const metricsOut: RailcarAbsMetrics = {
    totalFleetCars: totalCars,
    onLeaseCars: effOnLease,
    idleCars: idle,
    fleetUtilizationPct: effUtil,
    waFleetAgeYrs: m.waFleetAgeYrs?.value,
    waRemainingUsefulLifeYrs: m.waRemainingUsefulLifeYrs?.value,
    tankCarSharePct: m.tankCarSharePct?.value,
    appraisedFleetValue: afv,
    avgValuePerCar: effAvgVal,
    avgMonthlyLeaseRate: monthlyRate,
    annualLeaseRevenue: effLeaseRev,
    ancillaryPerDiemRevenue: m.ancillaryPerDiemRevenue?.value,
    totalGrossRevenue: effGrossRev,
    maintenanceExpense: m.maintenanceExpense?.value,
    tankQualReserveExpense: m.tankQualReserveExpense?.value,
    storageAndInsuranceExpense: m.storageAndInsuranceExpense?.value,
    servicerManagementFee: m.servicerManagementFee?.value,
    totalFleetExpenses: effExp,
    maintenanceToRevPct: effMaintPct,
    netCashFlow: m.netCashFlow?.value,
    classANotes: clsA,
    classBNotes: clsB,
    classCNotes: clsC,
    totalAbsNotes: effNotes,
    seniorLtvPct: effSrLtv,
    totalLtvPct: effTotLtv,
    overcollateralizationPct: effOc,
    annualDebtService: m.annualDebtService?.value,
    absDscr: effDscr,
    liquidityReserveBalance: m.liquidityReserveBalance?.value,
    liquidityReserveMonths: effLraMos,
    leaseWaltYrs: m.leaseWaltYrs?.value,
    ardYrs: m.ardYrs?.value,
    igLesseeSharePct,
    maxLesseeSharePct,
    maxLesseeName,
    railcarScore: score,
    railcarGrade: grade,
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
    lessees,
    checks,
    warnings,
    summary: `${overallStatus} — Railcar ABS Score ${score}/100 (${grade}) · ${passCount} Pass / ${watchCount} Watch / ${failCount} Fail · Fleet ${fmtCars(totalCars)} (${fmtPct(effUtil, 1)} Util) · Total LTV ${fmtPct(effTotLtv, 1)} · DSCR ${fmtMult(effDscr)} · LRA ${effLraMos !== undefined ? `${effLraMos.toFixed(1)} mos` : "—"}`,
  };
}

export function formatRailcarLeaseAbsMarkdown(report: RailcarAbsAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot Institutional Railcar & Rolling-Stock Operating-Lease ABS Audit Memo",
    "",
    `- **Engine Version:** v${mdCell(report.engineVersion, true)}`,
    `- **Source:** ${mdCell(report.sourceName, true)} (${report.sourceKind})`,
    `- **Period / Series:** ${mdCell(report.periodLabel, true)}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Railcar ABS Score **${m.railcarScore}/100 (${m.railcarGrade})** (${report.passCount} Pass / ${report.watchCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Fleet Collateral, Maintenance NCF & ABS Structure Metrics (${mdCell(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Total Fleet / On-Lease / Utilization / Tank Share | ${fmtCars(m.totalFleetCars)} / ${fmtCars(m.onLeaseCars)} / ${fmtPct(m.fleetUtilizationPct, 1)} / ${fmtPct(m.tankCarSharePct, 1)} |`,
    `| WA Fleet Age / Remaining Useful Life / Avg Value/Car | ${m.waFleetAgeYrs !== undefined ? `${m.waFleetAgeYrs.toFixed(1)} yrs` : "—"} / ${m.waRemainingUsefulLifeYrs !== undefined ? `${m.waRemainingUsefulLifeYrs.toFixed(1)} yrs` : "—"} / ${fmtMoney(m.avgValuePerCar, ccy)} |`,
    `| Appraised Fleet Value (AFV) / Monthly Rent / Gross Rev / NCF | ${fmtMoney(m.appraisedFleetValue, ccy)} / ${fmtMoney(m.avgMonthlyLeaseRate, ccy)}/mo / ${fmtMoney(m.totalGrossRevenue, ccy)} / ${fmtMoney(m.netCashFlow, ccy)} |`,
    `| Maintenance Burden / Class A / Total ABS Notes / Senior & Total LTV (OC) | ${fmtPct(m.maintenanceToRevPct, 1)} / ${fmtMoney(m.classANotes, ccy)} / ${fmtMoney(m.totalAbsNotes, ccy)} / ${fmtPct(m.seniorLtvPct, 1)} & ${fmtPct(m.totalLtvPct, 1)} (${fmtPct(m.overcollateralizationPct, 1)}) |`,
    `| ABS DSCR / Liquidity Reserve (LRA) / Lease WALT / ARD | ${fmtMult(m.absDscr)} / ${m.liquidityReserveMonths !== undefined ? `${m.liquidityReserveMonths.toFixed(1)} mos` : "—"} / ${m.leaseWaltYrs !== undefined ? `${m.leaseWaltYrs.toFixed(1)} yrs` : "—"} / ${m.ardYrs !== undefined ? `${m.ardYrs.toFixed(1)} yrs` : "—"} |`,
    `| IG Lessee Mix / Top Lessee Group | ${fmtPct(m.igLesseeSharePct, 1)} / ${mdCell(m.maxLesseeName ?? "—", true)} (${fmtPct(m.maxLesseeSharePct, 1)}) |`,
    "",
  ];

  if (report.lessees.length > 0) {
    lines.push("## Top Railcar Lessee Schedule", "", `| Lessee | Rating | IG | Cars | Monthly Rent (${ccy}/mo) | Share % |`, "| --- | --- | --- | --- | --- | --- |");
    for (const o of report.lessees) {
      const igLabel = o.isInvestmentGrade === true ? "Yes" : o.isInvestmentGrade === false ? "No" : "Unrated";
      lines.push(
        `| ${mdCell(o.lessee, true)} | ${mdCell(o.creditRating ?? "—", true)} | ${igLabel} | ${fmtCars(o.carCount)} | ${o.monthlyRatePerCar !== undefined ? `${ccySymbol(ccy)}${o.monthlyRatePerCar.toFixed(0)}` : "—"} | ${fmtPct(o.sharePct, 1)} |`,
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
