/**
 * Crossfoot Institutional District-Energy, Combined-Heat-and-Power (CHP) &
 * Microgrid Concession / Campus Thermal Infrastructure Engine
 * (v21.1.0 — Enterprise Super-Engine #86 · 2,210 Canonical Functions!)
 *
 * Audits institutional district-heating, district-cooling, combined-heat-and-power (CHP)
 * & campus thermal-concession P3 project-finance models (Vicinity Energy, Enwave Energy,
 * Clearway Community Energy, Engie / Axium Campus P3 — Ohio State, U of Iowa, Georgetown,
 * Veolia North America District Energy, Cordia Energy):
 *  - Thermal & CHP Physics: Steam Capacity (MLbs/hr), Chilled-Water Capacity (Cooling Tons / RT),
 *    CHP Electric Capacity (MW), Plant Availability (>= 97.0%; fail < 92.0%), Network Distribution
 *    Efficiency (>= 85.0%; fail < 75.0%, i.e., thermal line loss <= 15%), CHP Total Efficiency
 *    (>= 75.0%; fail < 60.0%) & Annual Thermal Sales (MMBtu)
 *  - Revenue Tie & Spark-Spread Insulation: Fixed Capacity/Demand Charge + Variable Commodity
 *    Pass-Through + CHP Electric/Grid Revenue + Connection/Metering Fees = Total Revenue
 *    (single-component > Total guard), Fixed Capacity Share (>= 50.0%; fail < 30.0%) &
 *    Fuel Pass-Through Share (>= 85.0%; fail < 70.0%)
 *  - Fuel Pass-Through, Plant O&M, EBITDA Margin (>= 35.0%; fail < 20.0%) & CFADS Bridge
 *  - Central Plant / CHP + Thermal Piping Distribution + Interconnection CapEx Tie &
 *    Loan-to-Cost (LTC <= 65.0%; fail > 75.0%)
 *  - Project-Finance DSCR (>= 1.35x; fail < 1.15x), LLCR (>= 1.45x; fail < 1.20x) &
 *    DSRA (>= 6.0 months; fail < 3.0 months)
 *  - Concession / Franchise Tenor vs Debt Tenor (Zero Tail Risk >= Debt Tenor + 5 yrs;
 *    fail < Debt Tenor) & Customer Thermal Services Agreement (TSA) WALT (>= 10.0 yrs; fail < 5.0 yrs)
 *  - Anchor Hospital / University / Municipal Customer Credit Quality (IG >= 75.0%; fail < 50.0%)
 *    & Subsidiary-Normalized Concentration (<= 35.0% diversified target)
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

export type DistrictEnergyCheckStatus = "PASS" | "WATCH" | "FAIL";
export type DistrictEnergyOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface DistrictEnergyCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface DistrictCustomerRow {
  customer: string;
  customerGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  annualThermalMmbtu?: number;
  annualRevenue?: number;
  sharePct?: number;
  refs: DistrictEnergyCellRef[];
  volumeRef?: DistrictEnergyCellRef;
  revenueRef?: DistrictEnergyCellRef;
  shareRef?: DistrictEnergyCellRef;
}

export interface DistrictEnergyCheck {
  id: string;
  category: string;
  title: string;
  status: DistrictEnergyCheckStatus;
  expected?: string;
  actual?: string;
  detail: string;
  refs: DistrictEnergyCellRef[];
}

export interface DistrictEnergyMetrics {
  systemType?: "CAMPUS_P3" | "MUNICIPAL_DISTRICT" | "CHP_MICROGRID" | "COOLING_NETWORK" | "UNKNOWN";
  steamCapacityMlbsHr?: number;
  chilledWaterCapacityTons?: number;
  chpElectricCapacityMw?: number;
  plantAvailabilityPct?: number;
  distributionEfficiencyPct?: number;
  thermalLineLossPct?: number;
  chpTotalEfficiencyPct?: number;
  annualThermalSalesMmbtu?: number;
  capacityChargeRevenue?: number;
  commodityPassThroughRevenue?: number;
  chpPowerRevenue?: number;
  connectionFeeRevenue?: number;
  totalRevenue?: number;
  fixedCapacitySharePct?: number;
  fuelPassThroughSharePct?: number;
  fuelInputCost?: number;
  plantOmExpense?: number;
  gaConcessionExpense?: number;
  totalOpex?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
  maintenanceCapex?: number;
  cashTaxes?: number;
  cfads?: number;
  centralPlantCapex?: number;
  distributionPipingCapex?: number;
  interconnectMeteringCapex?: number;
  totalProjectCapex?: number;
  seniorDebt?: number;
  ltcPct?: number;
  annualDebtService?: number;
  dscr?: number;
  llcr?: number;
  dsraBalance?: number;
  dsraMonths?: number;
  concessionTenorYrs?: number;
  debtTenorYrs?: number;
  tsaWaltYrs?: number;
  igCustomerSharePct?: number;
  maxCustomerSharePct?: number;
  maxCustomerName?: string;
  districtScore: number;
  districtGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface DistrictEnergyAuditOptions {
  /** Minimum central plant availability % (default 97.0%; fail < 92.0%) */
  minAvailabilityPct?: number;
  failAvailabilityPct?: number;
  /** Minimum thermal distribution efficiency % (default 85.0%; fail < 75.0%) */
  minDistributionEfficiencyPct?: number;
  failDistributionEfficiencyPct?: number;
  /** Minimum CHP total efficiency % (default 75.0%; fail < 60.0%) */
  minChpEfficiencyPct?: number;
  failChpEfficiencyPct?: number;
  /** Minimum fixed capacity-charge share of revenue % (default 50.0%; fail < 30.0%) */
  minFixedCapacitySharePct?: number;
  failFixedCapacitySharePct?: number;
  /** Minimum fuel pass-through coverage % (default 85.0%; fail < 70.0%) */
  minFuelPassThroughSharePct?: number;
  failFuelPassThroughSharePct?: number;
  /** Minimum EBITDA margin % (default 35.0%; fail < 20.0%) */
  minEbitdaMarginPct?: number;
  failEbitdaMarginPct?: number;
  /** Maximum Loan-to-Cost % (default 65.0%; fail > 75.0%) */
  maxLtcPct?: number;
  failLtcPct?: number;
  /** Minimum Project DSCR (default 1.35x; fail < 1.15x) */
  minDscr?: number;
  failDscr?: number;
  /** Minimum Project LLCR (default 1.45x; fail < 1.20x) */
  minLlcr?: number;
  failLlcr?: number;
  /** Minimum DSRA runway months (default 6.0; fail < 3.0) */
  minDsraMonths?: number;
  failDsraMonths?: number;
  /** Minimum concession tail buffer over debt tenor yrs (default 5.0; fail < 0) */
  minConcessionBufferYrs?: number;
  /** Minimum customer TSA WALT yrs (default 10.0; fail < 5.0) */
  minTsaWaltYrs?: number;
  failTsaWaltYrs?: number;
  /** Minimum IG customer share % (default 75.0%; fail < 50.0%) */
  minIgSharePct?: number;
  failIgSharePct?: number;
  /** Maximum single customer concentration % (default 35.0%; fail > 50.0%) */
  maxCustomerSharePct?: number;
  failCustomerSharePct?: number;
  /** Currency tie materiality threshold (default 1.0) */
  materiality?: number;
  currency?: string;
}

export interface DistrictEnergyAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceType: "xlsx" | "pdf";
  periodLabel: string;
  currency: string;
  overallStatus: DistrictEnergyOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: DistrictEnergyMetrics;
  customers: DistrictCustomerRow[];
  checks: DistrictEnergyCheck[];
  warnings: string[];
  formulaErrorCount: number;
  staleCacheCount: number;
}

interface ExtractedNumber {
  value: number;
  ref: DistrictEnergyCellRef;
  isSummarySheet: boolean;
  priority: number;
}

interface DistrictExtractedState {
  systemType?: "CAMPUS_P3" | "MUNICIPAL_DISTRICT" | "CHP_MICROGRID" | "COOLING_NETWORK" | "UNKNOWN";
  steamCapacityMlbsHr?: ExtractedNumber;
  chilledWaterCapacityTons?: ExtractedNumber;
  chpElectricCapacityMw?: ExtractedNumber;
  plantAvailabilityPct?: ExtractedNumber;
  distributionEfficiencyPct?: ExtractedNumber;
  thermalLineLossPct?: ExtractedNumber;
  chpTotalEfficiencyPct?: ExtractedNumber;
  annualThermalSalesMmbtu?: ExtractedNumber;
  capacityChargeRevenue?: ExtractedNumber;
  commodityPassThroughRevenue?: ExtractedNumber;
  chpPowerRevenue?: ExtractedNumber;
  connectionFeeRevenue?: ExtractedNumber;
  totalRevenue?: ExtractedNumber;
  fixedCapacitySharePct?: ExtractedNumber;
  fuelPassThroughSharePct?: ExtractedNumber;
  fuelInputCost?: ExtractedNumber;
  plantOmExpense?: ExtractedNumber;
  gaConcessionExpense?: ExtractedNumber;
  totalOpex?: ExtractedNumber;
  ebitda?: ExtractedNumber;
  ebitdaMarginPct?: ExtractedNumber;
  maintenanceCapex?: ExtractedNumber;
  cashTaxes?: ExtractedNumber;
  cfads?: ExtractedNumber;
  centralPlantCapex?: ExtractedNumber;
  distributionPipingCapex?: ExtractedNumber;
  interconnectMeteringCapex?: ExtractedNumber;
  totalProjectCapex?: ExtractedNumber;
  seniorDebt?: ExtractedNumber;
  ltcPct?: ExtractedNumber;
  annualDebtService?: ExtractedNumber;
  dscr?: ExtractedNumber;
  llcr?: ExtractedNumber;
  dsraBalance?: ExtractedNumber;
  dsraMonths?: ExtractedNumber;
  concessionTenorYrs?: ExtractedNumber;
  debtTenorYrs?: ExtractedNumber;
  tsaWaltYrs?: ExtractedNumber;
  igCustomerSharePct?: ExtractedNumber;
  maxCustomerSharePct?: ExtractedNumber;
  customers: DistrictCustomerRow[];
  negativeFindings: Array<{ label: string; value: number; ref: DistrictEnergyCellRef }>;
  warnings: string[];
  currency: string;
  currencyExplicit: boolean;
  periodLabel: string;
  formulaErrorCount: number;
  staleCacheCount: number;
  formulaErrorRefs: DistrictEnergyCellRef[];
  staleCacheRefs: DistrictEnergyCellRef[];
  districtEvidenceScore: number;
}

const VALID_CCYS = new Set([
  "USD", "EUR", "GBP", "CAD", "AUD", "CHF", "JPY", "CNY", "HKD", "SGD",
  "INR", "SEK", "NOK", "DKK", "NZD", "MXN", "BRL", "KRW", "ZAR", "AED", "PLN", "TWD",
]);

const CCY_SYMBOLS: Record<string, string> = {
  USD: "$", EUR: "€", GBP: "£", CAD: "C$", AUD: "A$", CHF: "CHF ", JPY: "¥",
  CNY: "CN¥", HKD: "HK$", SGD: "S$", INR: "₹", SEK: "SEK ", NOK: "NOK ", DKK: "DKK ",
  NZD: "NZ$", MXN: "MX$", BRL: "R$", KRW: "₩", ZAR: "R", AED: "AED ", PLN: "zł", TWD: "NT$",
};

const SUMMARY_SHEET_RE = /district|chp|microgrid|thermal|steam|chilled|cooling|campus|concession|central\s*plant|summary|exec|dashboard|model|cash\s*flow|project|credit|overview|p3/i;
const UNRELATED_SHEET_RE = /\b(rng|biogas|landfill|desalination|cold\s*storage|railcar|aircraft|aviation|satellite|oil\s*and\s*gas|mining|mortgage|rmbs|c-?pace)\b/i;
const NEGATED_DISTRICT_RE = /\b(?:(?:no|without|excluding|excludes?|not\s+a)\s+|non[-\s]?)(?:district\s*(?:energy|heating|cooling)|chp|combined\s*heat\s*and\s*power|microgrid|thermal\s*(?:network|concession|loop)|chilled\s*water|campus\s*energy)\b/i;
const DISTRICT_ANCHOR_RE = /\b(district\s*(?:energy|heating|cooling|steam|thermal)|combined\s*heat\s*(?:and|&)\s*power|\bchp\b|chilled\s*water|central\s*(?:utility|energy|thermal)\s*plant|thermal\s*(?:services?\s*agreement|concession|distribution|piping|loop|network|line\s*loss)|cooling\s*tons?|mlbs\/?hr|microgrid|campus\s*(?:energy|utility|thermal)\s*(?:p3|concession|system)|spark\s*spread|steam\s*(?:network|capacity|sales|distribution)|deep\s*lake\s*water\s*cooling)\b/i;
const DATE_HEADER_RE = /\b(FY\s*20\d{2}|CY\s*20\d{2}|Q[1-4]\s*20\d{2}|20\d{2}[EAP]?|LTM|NTM|YTD|TTM)\b/i;
const NON_METRIC_HEADER_RE = /^(total|summary|metric|line\s*item|description|unit|units|notes?|comments?|assumptions?|source|ref|status|check|category|tier|rating)$/i;

// RT198-01: BBB- is Investment Grade under S&P/Fitch/DBRS/KBRA (equivalent to Moody's Baa3)!
const IG_RATING_RE = /^(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?|Aaa|Aa[123]|A[123]|Baa[123])$/;
const HY_RATING_RE = /^(?:BB[+-]?|B[+-]?|CCC[+-]?|CC|C|D|SD|RD|Ba[123]|B[123]|Caa[123]|Ca)$/;

function cleanText(s: string): string {
  return String(s ?? "")
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, " ")
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  // RT196-01 + RT198-04: Check Excel locale currency brackets BEFORE bare `$`, guard prefixed `$` with `(?<![A-Z])`, and support TWD/NT$!
  const bracketIso = text.match(/\[\$(USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|INR|SEK|NOK|DKK|NZD|MXN|BRL|KRW|ZAR|AED|PLN|TWD)(?:-[0-9A-F]+)?\]/i);
  if (bracketIso) return bracketIso[1]!.toUpperCase();
  if (/\[\$€(?:-[0-9A-F]+)?\]/i.test(text)) return "EUR";
  if (/\[\$£(?:-[0-9A-F]+)?\]/i.test(text)) return "GBP";
  if (/\[\$¥-804\]|\[\$CN¥/i.test(text)) return "CNY";
  if (/\[\$¥(?:-[0-9A-F]+)?\]/i.test(text)) return "JPY";
  if (/\[\$₹(?:-[0-9A-F]+)?\]/i.test(text)) return "INR";
  if (/\[\$₩(?:-[0-9A-F]+)?\]/i.test(text)) return "KRW";
  if (/\[\$zł(?:-[0-9A-F]+)?\]/i.test(text)) return "PLN";
  if (/\[\$kr-41D\]/i.test(text)) return "SEK";
  if (/\[\$kr-414\]/i.test(text)) return "NOK";
  if (/\[\$kr-406\]/i.test(text)) return "DKK";
  if (/\[\$R-1C09\]/i.test(text)) return "ZAR";
  if (/\[\$NT\$|\[\$-404\]/i.test(text)) return "TWD";
  if (/\[\$C\$|\[\$\$-1009\]/i.test(text)) return "CAD";
  if (/\[\$A\$|\[\$\$-C09\]/i.test(text)) return "AUD";
  if (/\[\$NZ\$|\[\$\$-1409\]/i.test(text)) return "NZD";
  if (/\[\$HK\$|\[\$\$-C04\]/i.test(text)) return "HKD";
  if (/\[\$S\$|\[\$\$-1004\]/i.test(text)) return "SGD";
  if (/\[\$R\$|\[\$-416\]/i.test(text)) return "BRL";
  if (/\[\$MX\$|\[\$-80A\]/i.test(text)) return "MXN";
  if (/\[\$\$?(?:-409)?\]/i.test(text)) return "USD";

  const iso = text.match(/\b(USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|INR|SEK|NOK|DKK|NZD|MXN|BRL|KRW|ZAR|AED|PLN|TWD)\b/);
  if (iso) return iso[1]!.toUpperCase();
  if (/€/.test(text)) return "EUR";
  if (/£/.test(text)) return "GBP";
  if (/₹/.test(text)) return "INR";
  if (/₩/.test(text)) return "KRW";
  if (/zł/.test(text)) return "PLN";
  if (/(?<![A-Z])NT\$/.test(text)) return "TWD";
  if (/(?<![A-Z])US\$/.test(text)) return "USD";
  if (/(?<![A-Z])C\$/.test(text)) return "CAD";
  if (/(?<![A-Z])A\$/.test(text)) return "AUD";
  if (/(?<![A-Z])NZ\$/.test(text)) return "NZD";
  if (/(?<![A-Z])HK\$/.test(text)) return "HKD";
  if (/(?<![A-Z])S\$/.test(text)) return "SGD";
  if (/(?<![A-Z])MX\$/.test(text)) return "MXN";
  if (/(?<![A-Z])R\$/.test(text)) return "BRL";
  if (/CN¥|RMB/i.test(text)) return "CNY";
  if (/¥/.test(text)) return "JPY";
  if (/\$/.test(text)) return "USD";
  return undefined;
}

function detectUnitScaleFromBanner(text: string): number {
  if (!text) return 1;
  // RT198-05: Avoid prose like "over $500 million of steam" while still recognizing "($000s)" / "($'000s)" / "(€m)" / "(£k)"!
  if (/\$\s*(?!'?(?:000|000s)\b)\d/i.test(text)) return 1;
  const ccyOpt = "(?:(?:usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|sek|nok|dkk|nzd|mxn|brl|krw|zar|aed|pln|twd|us\\$|c\\$|a\\$|nt\\$|[$€£¥₹₩])\\s*)?";
  if (new RegExp(`\\(\\s*(?:in\\s+)?${ccyOpt}(?:billions?|bn|b)\\s*\\)`, "i").test(text)) return 1e9;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${ccyOpt}(?:millions?|mm|mn|m)\\s*\\)`, "i").test(text)) return 1e6;
  if (new RegExp(`\\(\\s*(?:in\\s+)?${ccyOpt}(?:thousands?|'?000s?|k)\\s*\\)`, "i").test(text)) return 1e3;
  if (new RegExp(`\\bin\\s+${ccyOpt}billions?\\b`, "i").test(text)) return 1e9;
  if (new RegExp(`\\bin\\s+${ccyOpt}(?:millions?|mm|mn)\\b`, "i").test(text)) return 1e6;
  if (new RegExp(`\\bin\\s+${ccyOpt}(?:thousands?|'?000s?)\\b`, "i").test(text)) return 1e3;
  return 1;
}

// RT198-07: Recognize both quoted `"%"` AND backslash-escaped `\%` as literal (unscaled) percentage formats!
function isLiteralPercentFmt(numFmt?: string): boolean {
  if (!numFmt) return false;
  const hasQuotedOrEscaped = /"[^"]*%[^"]*"|\\%/.test(numFmt);
  const hasTrueUnescaped = /(?<!\\)%(?=(?:[^"]*"[^"]*")*[^"]*$)/.test(numFmt);
  return hasQuotedOrEscaped && !hasTrueUnescaped;
}

function isTrueExcelPercentFmt(numFmt?: string): boolean {
  if (!numFmt) return false;
  if (isLiteralPercentFmt(numFmt)) return false;
  return /(?<!\\)%(?=(?:[^"]*"[^"]*")*[^"]*$)/.test(numFmt);
}

function normalizePctValue(raw: number, numFmt?: string, rawText?: string): number {
  if (!Number.isFinite(raw)) return raw;
  if (isLiteralPercentFmt(numFmt)) return raw;
  if (isTrueExcelPercentFmt(numFmt)) return raw * 100;
  if (rawText && /%/.test(rawText)) return raw;
  if (Math.abs(raw) > 0 && Math.abs(raw) <= 1.5) return raw * 100;
  return raw;
}

function classifyCreditRating(raw?: string): { rating?: string; isIg?: boolean } {
  if (!raw) return {};
  const cleaned = cleanText(raw)
    .replace(/\b(S&P|Moody'?s|Fitch|DBRS|Kroll|KBRA|Outlook|Stable|Positive|Negative|Watch)\b/gi, "")
    .replace(/[()[\],;:]/g, " ")
    .trim();
  const tokens = cleaned.split(/\s+|\/+/).filter(Boolean);
  for (const tok of tokens) {
    if (IG_RATING_RE.test(tok)) return { rating: tok, isIg: true };
    if (HY_RATING_RE.test(tok)) return { rating: tok, isIg: false };
  }
  if (/\b(unrated|not\s*rated|nr\b)\b/i.test(raw)) {
    return { rating: "NR", isIg: undefined };
  }
  if (/\b(non[-\s]?ig|sub[-\s]?ig|ex[-\s]?ig|not\s+investment\s*grade|below\s+(?:investment\s*grade|ig)|high\s*yield|sub[-\s]?investment|junk|speculative)\b/i.test(raw)) {
    return { rating: "Sub-IG", isIg: false };
  }
  if (/(?<![a-z-])(?:investment\s*grade|ig\b|municipal\s*go|state\s*university|flagship\s*university|aa\s*hospital)\b/i.test(raw)) {
    return { rating: "IG", isIg: true };
  }
  return {};
}

const AMBIGUOUS_PREFIX_TOKENS = new Set([
  "city", "town", "county", "state", "university", "college", "hospital", "medical",
  "health", "regional", "national", "general", "central", "metro", "metropolitan",
  "public", "municipal", "district", "authority", "massachusetts", "new", "north",
  "south", "east", "west", "united", "american", "first", "royal", "saint", "st",
  "mount", "boston", "chicago", "toronto", "philadelphia", "seattle", "ohio",
]);

function normalizeCustomerGroup(name: string): string {
  const nfd = cleanText(name)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase();
  const stripped = nfd
    .replace(/\b(inc\.?|incorporated|corp\.?|corporation|llc|l\.l\.c\.?|ltd\.?|limited|lp|l\.p\.?|plc|co\.?|company|holdings?|group|system|systems|campus|annex|tower|building|bldg|east|west|north|south|wing|phase\s*[0-9ivx]+)\b/g, " ")
    .replace(/[^a-z0-9\s]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (!stripped) return cleanText(name).toLowerCase();
  // Keep distinct institutional campuses/hospitals/municipalities separate!
  const tokens = stripped.split(" ").filter(Boolean);
  if (tokens.length >= 2 && AMBIGUOUS_PREFIX_TOKENS.has(tokens[0]!)) {
    return tokens.slice(0, 3).join(" ");
  }
  return tokens.slice(0, 2).join(" ");
}

type MetricKey =
  | "steamCapacityMlbsHr"
  | "chilledWaterCapacityTons"
  | "chpElectricCapacityMw"
  | "plantAvailabilityPct"
  | "distributionEfficiencyPct"
  | "thermalLineLossPct"
  | "chpTotalEfficiencyPct"
  | "annualThermalSalesMmbtu"
  | "capacityChargeRevenue"
  | "commodityPassThroughRevenue"
  | "chpPowerRevenue"
  | "connectionFeeRevenue"
  | "totalRevenue"
  | "fixedCapacitySharePct"
  | "fuelPassThroughSharePct"
  | "fuelInputCost"
  | "plantOmExpense"
  | "gaConcessionExpense"
  | "totalOpex"
  | "ebitda"
  | "ebitdaMarginPct"
  | "maintenanceCapex"
  | "cashTaxes"
  | "cfads"
  | "centralPlantCapex"
  | "distributionPipingCapex"
  | "interconnectMeteringCapex"
  | "totalProjectCapex"
  | "seniorDebt"
  | "ltcPct"
  | "annualDebtService"
  | "dscr"
  | "llcr"
  | "dsraBalance"
  | "dsraMonths"
  | "concessionTenorYrs"
  | "debtTenorYrs"
  | "tsaWaltYrs"
  | "igCustomerSharePct"
  | "maxCustomerSharePct";

const MONETARY_KEYS = new Set<MetricKey>([
  "capacityChargeRevenue",
  "commodityPassThroughRevenue",
  "chpPowerRevenue",
  "connectionFeeRevenue",
  "totalRevenue",
  "fuelInputCost",
  "plantOmExpense",
  "gaConcessionExpense",
  "totalOpex",
  "ebitda",
  "maintenanceCapex",
  "cashTaxes",
  "cfads",
  "centralPlantCapex",
  "distributionPipingCapex",
  "interconnectMeteringCapex",
  "totalProjectCapex",
  "seniorDebt",
  "annualDebtService",
  "dsraBalance",
]);

const PCT_KEYS = new Set<MetricKey>([
  "plantAvailabilityPct",
  "distributionEfficiencyPct",
  "thermalLineLossPct",
  "chpTotalEfficiencyPct",
  "fixedCapacitySharePct",
  "fuelPassThroughSharePct",
  "ebitdaMarginPct",
  "ltcPct",
  "igCustomerSharePct",
  "maxCustomerSharePct",
]);

function classifyMetricLabel(rawLabel: string): { key: MetricKey; priority: number } | null {
  const l = cleanText(rawLabel).toLowerCase();
  if (!l || l.length < 3 || NON_METRIC_HEADER_RE.test(l)) return null;
  // RT198-06: Never bypass target/minimum/cap exclusion for capacity charge or capex limits!
  if (/\b(target|covenant|minimum|maximum|threshold|limit|floor|cap|benchmark|guideline|budget\s*variance|delta|diff)\b/.test(l)) {
    return null;
  }

  // Ratios & percentages first so "EBITDA Margin (%)" never matches "EBITDA"
  if (/\bebitda\s*margin\b/.test(l)) return { key: "ebitdaMarginPct", priority: 10 };
  if (/\b(fixed\s*)?capacity\s*(charge\s*)?(share|%|pct|percent|mix)\b/.test(l)) return { key: "fixedCapacitySharePct", priority: 10 };
  if (/\bfuel\s*(?:cost\s*)?pass[-\s]?through\s*(share|coverage|%|pct|percent|ratio)\b/.test(l)) return { key: "fuelPassThroughSharePct", priority: 10 };
  if (/\b(plant|central\s*plant|system|thermal)\s*availability\b/.test(l)) return { key: "plantAvailabilityPct", priority: 10 };
  if (/\b(network|piping|thermal|distribution)\s*(?:system\s*)?efficiency\b/.test(l)) return { key: "distributionEfficiencyPct", priority: 10 };
  if (!/[$€£¥₹₩]|\b(usd|eur|gbp|mmbtu|mwh|volume|cost|expense)\b/.test(l) && /\b(thermal|distribution|piping|network|steam)\s*(?:line\s*)?loss(?:es)?\b/.test(l)) {
    return { key: "thermalLineLossPct", priority: 10 };
  }
  if (/\bchp\s*(?:total|overall|combined|fuel)?\s*efficiency\b/.test(l)) return { key: "chpTotalEfficiencyPct", priority: 10 };
  if (/\b(ltc|loan[-\s]?to[-\s]?cost|debt[-\s]?to[-\s]?capex|leverage\s*ratio)\b/.test(l)) return { key: "ltcPct", priority: 10 };
  if (/\b(ig|investment[-\s]?grade)\s*(?:customer|offtaker|campus|revenue|load)?\s*(?:share|mix|%|pct|percent)\b/.test(l)) return { key: "igCustomerSharePct", priority: 10 };
  if (/\b(max|top|largest|single)\s*(?:customer|offtaker|tenant)\s*(?:concentration|share|%|pct|exposure)\b/.test(l)) return { key: "maxCustomerSharePct", priority: 10 };

  // Coverage & Tenor (RT198-06: support "DSRA (months)" with parens!)
  if (/\b(dscr|debt\s*service\s*coverage)\b/.test(l)) return { key: "dscr", priority: 10 };
  if (/\b(llcr|loan\s*life\s*coverage)\b/.test(l)) return { key: "llcr", priority: 10 };
  if (/\b(?:dsra|debt\s*service\s*reserve)[\s(-]*(?:runway|months?|mos\.?|coverage\s*months?)\b/.test(l)) return { key: "dsraMonths", priority: 10 };
  if (/\b(dsra|debt\s*service\s*reserve\s*(?:account|balance|funded)?)\b/.test(l)) return { key: "dsraBalance", priority: 9 };
  if (/\b(concession|franchise|ground\s*lease|p3\s*agreement)\s*(?:remaining\s*)?(?:tenor|term|life)\b/.test(l)) return { key: "concessionTenorYrs", priority: 10 };
  if (/\b(debt|senior\s*debt|loan|facility|bond)\s*(?:remaining\s*)?(?:tenor|term|maturity)\b/.test(l)) return { key: "debtTenorYrs", priority: 10 };
  if (/\b(tsa|thermal\s*services?\s*agreement|customer\s*contract|offtake)\s*(?:walt|weighted\s*avg\s*(?:life|term)|tenor|term)\b|\bwalt\b/.test(l)) return { key: "tsaWaltYrs", priority: 10 };

  // Physical Capacities & Thermal Sales
  if (/\bsteam\s*(?:generation\s*|boiler\s*|network\s*)?capacity\b/.test(l)) return { key: "steamCapacityMlbsHr", priority: 10 };
  if (/\b(chilled\s*water|district\s*cooling|cooling)\s*capacity\b/.test(l)) return { key: "chilledWaterCapacityTons", priority: 10 };
  if (/\b(chp|cogeneration|microgrid|turbine)\s*(?:electric|power|electrical|nameplate)?\s*capacity\b/.test(l)) return { key: "chpElectricCapacityMw", priority: 10 };
  if (/\b(annual\s*)?(?:thermal|steam\s*(?:&|and)\s*chilled\s*water|district\s*energy|heating\s*(?:&|and)\s*cooling)\s*(?:sales|output|volume|load|delivered)\b/.test(l) && !/\brev(?:enue)?\b/.test(l)) {
    return { key: "annualThermalSalesMmbtu", priority: 10 };
  }

  // Revenue stack (RT198-06: explicit Total Revenue including CHP/Microgrid/Thermal/Steam/Cooling BEFORE components!)
  if (/\btotal\s+(?:district\s*energy\s*|chp\s*|microgrid\s*|thermal\s*|steam\s*|cooling\s*|project\s*|gross\s*|net\s*|system\s*|operating\s*)?rev(?:enue|enues)\b/.test(l)) {
    return { key: "totalRevenue", priority: 10 };
  }
  if (/\b(fixed\s*)?(?:capacity|demand|availability|standing)\s*(?:charge|fee)?\s*rev(?:enue)?\b/.test(l)) return { key: "capacityChargeRevenue", priority: 10 };
  if (/\b(variable|consumption|thermal\s*energy|commodity|fuel)\s*(?:pass[-\s]?through\s*)?(?:charge\s*)?rev(?:enue)?\b/.test(l)) return { key: "commodityPassThroughRevenue", priority: 10 };
  if (/\b(chp|electric|power|electricity|ancillary|grid)\s*(?:sales?\s*)?rev(?:enue)?\b/.test(l)) return { key: "chpPowerRevenue", priority: 10 };
  if (/\b(connection|interconnection|metering|meter|ancillary\s*service|customer\s*fee)\s*(?:fee\s*)?rev(?:enue)?\b/.test(l)) return { key: "connectionFeeRevenue", priority: 10 };
  if (/\b(?:district\s*energy\s*|project\s*|gross\s*|net\s*)?rev(?:enue|enues)\b/.test(l)) return { key: "totalRevenue", priority: 9 };

  // OpEx, EBITDA & CFADS (RT198-06: explicit Total OpEx BEFORE plantOmExpense; guard G&A against CapEx/%/headcount!)
  if (/\btotal\s+(?:plant\s*|central\s*plant\s*|chp\s*|thermal\s*|district\s*energy\s*|project\s*)?(?:operating\s*(?:expenses?|costs?)|opex)\b/.test(l)) {
    return { key: "totalOpex", priority: 10 };
  }
  if (/\b(fuel|natural\s*gas|gas\s*(?:&|and)\s*electric|utility\s*input|feedstock)\s*(?:input\s*)?(?:cost|costs|expense|opex)\b/.test(l)) return { key: "fuelInputCost", priority: 10 };
  if (/\b(plant|central\s*plant|chp|thermal|distribution|network)\s*(?:o&m|o\s*&\s*m|operations?\s*(?:&|and)\s*maintenance|opex|operating\s*expense)\b/.test(l)) return { key: "plantOmExpense", priority: 10 };
  if (!/\b(capex|%|pct|percent|headcount|fte|employees?)\b/.test(l) && /\b(g&a|g\s*&\s*a|general\s*(?:&|and)\s*admin|concession\s*fee|franchise\s*fee|property\s*tax|insurance|admin(?:istrative)?)\s*(?:expense|cost|opex|fee)\b|\b(g&a|g\s*&\s*a)\s*(?:&|and)\s*concession\b/.test(l)) {
    return { key: "gaConcessionExpense", priority: 9 };
  }
  if (/\b(?:district\s*energy\s*)?(?:operating\s*(?:expenses?|costs?)|opex)\b/.test(l)) return { key: "totalOpex", priority: 9 };
  if (/\b(adjusted\s*|project\s*|operating\s*)?ebitda\b/.test(l)) return { key: "ebitda", priority: 10 };
  if (/\b(maintenance|sustaining|major\s*maintenance|lifecycle|routine)\s*capex\b|\bmaintenance\s*reserve\b/.test(l)) return { key: "maintenanceCapex", priority: 10 };
  if (/\b(cash\s*tax(?:es)?|income\s*tax(?:es)?|tax\s*paid)\b/.test(l)) return { key: "cashTaxes", priority: 9 };
  if (/\b(cfads|cash\s*flow\s*available\s*for\s*debt\s*service)\b/.test(l)) return { key: "cfads", priority: 10 };

  // CapEx & Debt (RT198-02: check annualDebtService BEFORE seniorDebt; RT198-06: explicit Total CapEx prio 10 > subtotal prio 8!)
  if (/\b(central\s*plant|chp\s*plant|generation\s*plant|boiler\s*(?:&|and)\s*chiller)\s*capex\b/.test(l)) return { key: "centralPlantCapex", priority: 10 };
  if (/\b(thermal\s*piping|distribution\s*(?:piping|network|loop)|underground\s*piping|piping)\s*capex\b/.test(l)) return { key: "distributionPipingCapex", priority: 10 };
  if (/\b(interconnect(?:ion)?|metering|substation|building\s*tie[-\s]?in|ets)\s*capex\b/.test(l)) return { key: "interconnectMeteringCapex", priority: 10 };
  if (/\btotal\s+(?:project\s*|development\s*|initial\s*|construction\s*)?capex\b|\btotal\s*project\s*cost\b/.test(l)) return { key: "totalProjectCapex", priority: 10 };
  if (/\b(?:project\s*|development\s*|initial\s*|construction\s*)?capex\b/.test(l)) return { key: "totalProjectCapex", priority: 8 };
  if (/\b(?:annual\s*|total\s*|senior\s*|project\s*)?debt\s*service\b|\bp&i\s*debt\s*service\b/.test(l)) return { key: "annualDebtService", priority: 10 };
  if (/\b(senior\s*(?:secured\s*)?debt|project\s*debt|term\s*loan|total\s*debt|senior\s*notes|bonds?\s*outstanding)\b(?!\s*service)/.test(l)) return { key: "seniorDebt", priority: 9 };

  return null;
}

function applyDistrictUnitConversion(key: MetricKey, rawVal: number, label: string, unitHint: string, sheetScale: number, alreadyScaled = false): number {
  const ctx = `${label} ${unitHint}`.toLowerCase();
  if (MONETARY_KEYS.has(key)) {
    if (alreadyScaled) return rawVal;
    const explicitScale = detectUnitScaleFromBanner(ctx);
    if (explicitScale !== 1) return rawVal * explicitScale;
    // RT198-05: Match `$MM` cleanly even when MMBtu also appears in the label!
    if (/(?:^|[\s(])(?:us\$|c\$|a\$|nt\$|[$€£¥₹₩])?\s*(?:mm|mn|millions?)(?:$|[\s)/])/i.test(ctx)) return rawVal * 1e6;
    if (/(?:^|[\s(])(?:us\$|c\$|a\$|nt\$|[$€£¥₹₩])?\s*(?:k|'?000s?|thousands?)(?:$|[\s)/])/i.test(ctx)) return rawVal * 1e3;
    return rawVal * sheetScale;
  }
  if (key === "annualThermalSalesMmbtu") {
    if (/\bgwh\b/.test(ctx)) return rawVal * 3412.142;
    if (/\bmwh[-\s]?(?:th|t)?\b/.test(ctx)) return rawVal * 3.412142;
    if (/\b(kmmbtu|000s?\s*mmbtu|thousand\s*mmbtu)\b/.test(ctx)) return rawVal * 1e3;
    if (/\b(mmmbtu|million\s*mmbtu)\b/.test(ctx)) return rawVal * 1e6;
    if (/\btherms?\b/.test(ctx)) return rawVal * 0.1;
    if (/\bkbtu\b/.test(ctx)) return rawVal / 1e3;
    return rawVal;
  }
  if (key === "chpElectricCapacityMw") {
    if (/\bkw\b/.test(ctx) && !/\bmw\b/.test(ctx)) return rawVal / 1e3;
    return rawVal;
  }
  if (key === "chilledWaterCapacityTons") {
    if (/\b(krt|000s?\s*(?:tons?|rt)|thousand\s*tons?)\b/.test(ctx)) return rawVal * 1e3;
    // RT198-11: Do NOT match `mwh` (energy) as thermal power `mw/mwt/mwth`!
    if (/\bmw(?:t|th)?\b/.test(ctx) && !/\btons?\b/.test(ctx)) return rawVal * 284.345;
    return rawVal;
  }
  if (key === "steamCapacityMlbsHr") {
    if (/\blbs\/?hr\b|\bpph\b/.test(ctx) && !/\bmlbs\/?hr\b|\bkpph\b/.test(ctx)) return rawVal / 1e3;
    return rawVal;
  }
  if (key === "concessionTenorYrs" || key === "debtTenorYrs" || key === "tsaWaltYrs") {
    if (/\bmonths?\b|\bmos\.?\b/.test(ctx) && !/\byears?\b|\byrs?\b/.test(ctx)) return rawVal / 12;
    return rawVal;
  }
  if (key === "dsraMonths") {
    if (/\byears?\b|\byrs?\b/.test(ctx) && !/\bmonths?\b|\bmos\.?\b/.test(ctx)) return rawVal * 12;
    return rawVal;
  }
  return rawVal;
}

// RT198-10: EBITDA, EBITDA Margin, CFADS, DSCR, and LLCR can legitimately be negative in distressed deals — do NOT flag them in DIST-NEG!
const SIGNED_ALLOWED_KEYS = new Set<MetricKey>(["ebitda", "ebitdaMarginPct", "cfads", "dscr", "llcr"]);

function recordExtracted(
  state: DistrictExtractedState,
  key: MetricKey,
  value: number,
  ref: DistrictEnergyCellRef,
  isSummarySheet: boolean,
  priority: number,
): void {
  if (!Number.isFinite(value)) return;
  if (value < 0 && !SIGNED_ALLOWED_KEYS.has(key)) {
    state.negativeFindings.push({ label: ref.label || key, value, ref });
  }
  const existing = state[key];
  if (!existing) {
    state[key] = { value, ref, isSummarySheet, priority };
    return;
  }
  if ((isSummarySheet && !existing.isSummarySheet) || (isSummarySheet === existing.isSummarySheet && priority > existing.priority)) {
    state[key] = { value, ref, isSummarySheet, priority };
  }
}

function detectSystemType(text: string): DistrictEnergyMetrics["systemType"] {
  if (/\b(campus\s*(?:p3|energy|utility|concession)|university\s*(?:campus|energy|thermal)|hospital\s*campus)\b/i.test(text)) {
    return "CAMPUS_P3";
  }
  if (/\b(chp|combined\s*heat\s*(?:and|&)\s*power|cogeneration|microgrid)\b/i.test(text)) {
    return "CHP_MICROGRID";
  }
  if (/\b(deep\s*lake\s*water\s*cooling|district\s*cooling|chilled\s*water\s*network)\b/i.test(text)) {
    return "COOLING_NETWORK";
  }
  if (/\b(district\s*(?:energy|heating|steam|thermal)|municipal\s*(?:steam|thermal))\b/i.test(text)) {
    return "MUNICIPAL_DISTRICT";
  }
  return "UNKNOWN";
}

function getNumericCellValue(cell: XlsxCellModel): { value: number; alreadyScaled: boolean; rawStr?: string } | null {
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return { value: v, alreadyScaled: false };
  if (typeof v === "string") {
    const trimmed = cleanText(v);
    if (!trimmed || /^#/.test(trimmed)) return null;
    const p = parseFinancialNumber(trimmed);
    if (p !== null) {
      const n = Number(p.valueMicro) / 1_000_000;
      if (Number.isFinite(n)) return { value: n, alreadyScaled: p.scaleMultiplier > 1n, rawStr: trimmed };
    }
  }
  return null;
}

function extractFromXlsx(wb: XlsxWorkbookModel, opts: DistrictEnergyAuditOptions): DistrictExtractedState {
  const state: DistrictExtractedState = {
    customers: [],
    negativeFindings: [],
    warnings: [],
    currency: opts.currency && VALID_CCYS.has(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : "USD",
    currencyExplicit: Boolean(opts.currency && VALID_CCYS.has(opts.currency.toUpperCase())),
    periodLabel: "Current Period",
    formulaErrorCount: 0,
    staleCacheCount: 0,
    formulaErrorRefs: [],
    staleCacheRefs: [],
    districtEvidenceScore: 0,
  };

  let fullBannerText = "";

  for (const sheet of wb.sheets) {
    if (UNRELATED_SHEET_RE.test(sheet.name) && !SUMMARY_SHEET_RE.test(sheet.name)) continue;
    const isSummarySheet = SUMMARY_SHEET_RE.test(sheet.name);

    // Group cells by row
    const rowsMap = new Map<number, XlsxCellModel[]>();
    let maxRow = 0;
    for (const cell of sheet.cells.values()) {
      if (cell.row > maxRow) maxRow = cell.row;
      const arr = rowsMap.get(cell.row);
      if (arr) arr.push(cell);
      else rowsMap.set(cell.row, [cell]);

      // Integrity tracking
      const effVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
      if (
        (typeof effVal === "string" && /^#(REF|DIV\/0|VALUE|NAME\?|N\/A|NUM|NULL)!?$/i.test(effVal.trim())) ||
        cell.staleCheckStatus === "EVAL_ERROR" ||
        cell.rawType === "error"
      ) {
        state.formulaErrorCount++;
        if (state.formulaErrorRefs.length < 10) {
          state.formulaErrorRefs.push({ sheet: sheet.name, address: cell.address, label: String(effVal ?? "Formula Error") });
        }
      } else if (cell.staleCheckStatus === "STALE_CACHE") {
        state.staleCacheCount++;
        if (state.staleCacheRefs.length < 10) {
          state.staleCacheRefs.push({ sheet: sheet.name, address: cell.address, label: "Stale Cache" });
        }
      }
    }

    // Banner scan (top 8 rows) for scale, currency, period, domain anchors
    let sheetScale = 1;
    for (let r = 1; r <= Math.min(8, maxRow); r++) {
      const cells = rowsMap.get(r);
      if (!cells) continue;
      for (const c of cells) {
        const txt = typeof c.cachedValue === "string" ? cleanText(c.cachedValue) : "";
        if (!txt) {
          if (!state.currencyExplicit && c.numFmt) {
            const det = detectCurrencyFromText(c.numFmt);
            if (det) { state.currency = det; state.currencyExplicit = true; }
          }
          continue;
        }
        fullBannerText += " " + txt;
        if (NEGATED_DISTRICT_RE.test(txt)) continue;
        if (DISTRICT_ANCHOR_RE.test(txt)) state.districtEvidenceScore += 3;
        const sc = detectUnitScaleFromBanner(txt);
        if (sc !== 1 && sheetScale === 1) sheetScale = sc;
        if (!state.currencyExplicit) {
          const det = detectCurrencyFromText(txt) ?? (c.numFmt ? detectCurrencyFromText(c.numFmt) : undefined);
          if (det) { state.currency = det; state.currencyExplicit = true; }
        }
        if (state.periodLabel === "Current Period") {
          const pm = txt.match(DATE_HEADER_RE);
          if (pm) state.periodLabel = pm[1]!.trim();
        }
      }
    }

    // Detect Customer Schedule header row
    let custHeaderRow = -1;
    let custCols = { name: -1, rating: -1, vol: -1, rev: -1, share: -1, volHeader: "", revHeader: "" };
    const sortedRows = [...rowsMap.keys()].sort((a, b) => a - b);

    for (const r of sortedRows) {
      const cells = (rowsMap.get(r) ?? []).slice().sort((a, b) => a.col - b.col);
      // Detect customer schedule header
      let nameCol = -1, ratingCol = -1, volCol = -1, revCol = -1, shareCol = -1;
      let volHdr = "", revHdr = "";
      for (const c of cells) {
        const t = typeof c.cachedValue === "string" ? cleanText(c.cachedValue).toLowerCase() : "";
        if (!t) continue;
        if (/\b(customer|offtaker|campus|institution|hospital|university|anchor\s*tenant|counterparty|client)\b/.test(t) && !/\b(share|%|concentration|count|mix)\b/.test(t)) {
          nameCol = c.col;
        } else if (/\b(credit\s*rating|rating|s&p|moody|fitch)\b/.test(t)) {
          ratingCol = c.col;
        } else if (/\b(annual\s*)?(thermal|steam|cooling|load|volume|mmbtu|mwh)\b/.test(t) && !/\b(rev|revenue|price|rate)\b/.test(t)) {
          volCol = c.col;
          volHdr = t;
        } else if (/\b(annual\s*)?(rev|revenue|billing|contract\s*value)\b/.test(t) && !/\b(share|%|pct)\b/.test(t)) {
          revCol = c.col;
          revHdr = t;
        } else if (/\b(share|%|pct|weight|allocation|mix)\b/.test(t)) {
          shareCol = c.col;
        }
      }
      if (nameCol >= 0 && (ratingCol >= 0 || volCol >= 0 || revCol >= 0 || shareCol >= 0)) {
        custHeaderRow = r;
        custCols = { name: nameCol, rating: ratingCol, vol: volCol, rev: revCol, share: shareCol, volHeader: volHdr, revHeader: revHdr };
        continue;
      }

      // If inside customer schedule, parse customer rows until total/blank/section header
      if (custHeaderRow > 0 && r > custHeaderRow) {
        const nameCell = cells.find((c) => c.col === custCols.name);
        const nameTxt = nameCell && typeof nameCell.cachedValue === "string" ? cleanText(nameCell.cachedValue) : "";
        if (!nameTxt || /^(total|subtotal|weighted\s*avg|summary|check|metric|notes?|warnings?)/i.test(nameTxt)) {
          custHeaderRow = -1;
          // Fall through so this row can still be parsed as a KPI if it's a metric row!
        } else {
          const ratingCell = custCols.rating >= 0 ? cells.find((c) => c.col === custCols.rating) : undefined;
          const volCell = custCols.vol >= 0 ? cells.find((c) => c.col === custCols.vol) : undefined;
          const revCell = custCols.rev >= 0 ? cells.find((c) => c.col === custCols.rev) : undefined;
          const shareCell = custCols.share >= 0 ? cells.find((c) => c.col === custCols.share) : undefined;

          const ratingTxt = ratingCell && typeof ratingCell.cachedValue === "string" ? cleanText(ratingCell.cachedValue) : undefined;
          const parsedRating = classifyCreditRating(ratingTxt);
          const rawVol = volCell ? getNumericCellValue(volCell) : null;
          const rawRev = revCell ? getNumericCellValue(revCell) : null;
          const rawShare = shareCell ? getNumericCellValue(shareCell) : null;

          if (parsedRating.rating || rawVol !== null || rawRev !== null || rawShare !== null) {
            const refs: DistrictEnergyCellRef[] = [];
            if (nameCell) refs.push({ sheet: sheet.name, address: nameCell.address, label: nameTxt });
            let volVal: number | undefined;
            let volRef: DistrictEnergyCellRef | undefined;
            if (rawVol !== null && volCell) {
              volVal = applyDistrictUnitConversion("annualThermalSalesMmbtu", rawVol.value, custCols.volHeader, "", 1, rawVol.alreadyScaled);
              volRef = { sheet: sheet.name, address: volCell.address, label: `${nameTxt} Thermal Load` };
              refs.push(volRef);
              if (volVal < 0) state.negativeFindings.push({ label: `${nameTxt} Thermal Load`, value: volVal, ref: volRef });
            }
            let revVal: number | undefined;
            let revRef: DistrictEnergyCellRef | undefined;
            if (rawRev !== null && revCell) {
              revVal = applyDistrictUnitConversion("totalRevenue", rawRev.value, custCols.revHeader, "", sheetScale, rawRev.alreadyScaled);
              revRef = { sheet: sheet.name, address: revCell.address, label: `${nameTxt} Annual Revenue` };
              refs.push(revRef);
              if (revVal < 0) state.negativeFindings.push({ label: `${nameTxt} Annual Revenue`, value: revVal, ref: revRef });
            }
            let shareVal: number | undefined;
            let shareRef: DistrictEnergyCellRef | undefined;
            if (rawShare !== null && shareCell) {
              shareVal = normalizePctValue(rawShare.value, shareCell.numFmt, rawShare.rawStr);
              shareRef = { sheet: sheet.name, address: shareCell.address, label: `${nameTxt} Share` };
              refs.push(shareRef);
              if (shareVal < 0) state.negativeFindings.push({ label: `${nameTxt} Share (%)`, value: shareVal, ref: shareRef });
            }
            // RT198-11: Deduplicate customers across summary & detail tabs so shares never double-count!
            const normNameKey = cleanText(nameTxt).toLowerCase();
            if (!state.customers.some((ex) => cleanText(ex.customer).toLowerCase() === normNameKey)) {
              state.customers.push({
                customer: nameTxt,
                customerGroup: normalizeCustomerGroup(nameTxt),
                creditRating: parsedRating.rating ?? ratingTxt,
                isInvestmentGrade: parsedRating.isIg,
                annualThermalMmbtu: volVal,
                annualRevenue: revVal,
                sharePct: shareVal,
                refs,
                volumeRef: volRef,
                revenueRef: revRef,
                shareRef,
              });
            }
            continue;
          } else {
            custHeaderRow = -1;
          }
        }
      }

      // Standard label -> numeric value row scanning
      for (let i = 0; i < cells.length; i++) {
        const labelCell = cells[i]!;
        if (typeof labelCell.cachedValue !== "string") continue;
        const labelTxt = cleanText(labelCell.cachedValue);
        if (!labelTxt || NEGATED_DISTRICT_RE.test(labelTxt)) continue;
        if (DISTRICT_ANCHOR_RE.test(labelTxt)) state.districtEvidenceScore += 2;

        const cls = classifyMetricLabel(labelTxt);
        if (!cls) continue;

        // Collect unit hint from adjacent string cell if present
        let unitHint = "";
        let valueCell: XlsxCellModel | undefined;
        let numParsed: { value: number; alreadyScaled: boolean; rawStr?: string } | null = null;
        for (let j = i + 1; j < cells.length; j++) {
          const cand = cells[j]!;
          if (cand.col - labelCell.col > 6) break;
          const n = getNumericCellValue(cand);
          if (n !== null) {
            valueCell = cand;
            numParsed = n;
            break;
          } else if (typeof cand.cachedValue === "string") {
            const ct = cleanText(cand.cachedValue);
            if (ct.length <= 28) unitHint += " " + ct;
          }
        }
        if (!valueCell || numParsed === null) continue;

        // Check trailing unit cell right after valueCell
        const afterCell = cells.find((c) => c.col === valueCell!.col + 1 && typeof c.cachedValue === "string");
        if (afterCell && typeof afterCell.cachedValue === "string" && cleanText(afterCell.cachedValue).length <= 24) {
          unitHint += " " + cleanText(afterCell.cachedValue);
        }

        if (!state.currencyExplicit && valueCell.numFmt) {
          const det = detectCurrencyFromText(valueCell.numFmt);
          if (det) { state.currency = det; state.currencyExplicit = true; }
        }
        if (!state.currencyExplicit) {
          const det = detectCurrencyFromText(`${labelTxt} ${unitHint}`);
          if (det) { state.currency = det; state.currencyExplicit = true; }
        }

        // RT198-05: Use evaluatedValue ?? cachedValue text (`numParsed.rawStr`) and `alreadyScaled` to avoid double-scaling!
        let finalVal = numParsed.value;
        if (PCT_KEYS.has(cls.key)) {
          finalVal = normalizePctValue(numParsed.value, valueCell.numFmt, numParsed.rawStr);
        } else {
          finalVal = applyDistrictUnitConversion(cls.key, numParsed.value, labelTxt, unitHint, sheetScale, numParsed.alreadyScaled);
        }

        recordExtracted(
          state,
          cls.key,
          finalVal,
          { sheet: sheet.name, address: valueCell.address, label: labelTxt },
          isSummarySheet,
          cls.priority,
        );
        break;
      }
    }
  }

  state.systemType = detectSystemType(fullBannerText + " " + wb.sheets.map((s) => s.name).join(" "));
  return state;
}

function extractFromPdf(pdf: PdfExtractionResult, opts: DistrictEnergyAuditOptions): DistrictExtractedState {
  const state: DistrictExtractedState = {
    customers: [],
    negativeFindings: [],
    warnings: [],
    currency: opts.currency && VALID_CCYS.has(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : "USD",
    currencyExplicit: Boolean(opts.currency && VALID_CCYS.has(opts.currency.toUpperCase())),
    periodLabel: "Current Period",
    formulaErrorCount: 0,
    staleCacheCount: 0,
    formulaErrorRefs: [],
    staleCacheRefs: [],
    districtEvidenceScore: 0,
  };

  let allText = `${pdf.fileName} `;

  // 1. Scan PDF tables using RT197-04 table-wide 1-based vs 0-based colIndex alignment
  for (let tIdx = 0; tIdx < pdf.tables.length; tIdx++) {
    const tbl = pdf.tables[tIdx]!;
    const hdrText = `${tbl.title || ""} ${tbl.bannerText || ""} ${tbl.headers.join(" ")}`;
    allText += " " + hdrText;
    if (!NEGATED_DISTRICT_RE.test(hdrText) && DISTRICT_ANCHOR_RE.test(hdrText)) {
      state.districtEvidenceScore += 3;
    }
    if (!state.currencyExplicit) {
      const det = detectCurrencyFromText(hdrText);
      if (det) { state.currency = det; state.currencyExplicit = true; }
    }
    if (state.periodLabel === "Current Period") {
      const pm = hdrText.match(DATE_HEADER_RE);
      if (pm) state.periodLabel = pm[1]!.trim();
    }

    const bannerScaleNum = tbl.bannerScale > 1n ? Number(tbl.bannerScale) : detectUnitScaleFromBanner(hdrText);

    // RT198-08: Only shift 1-based colIndex when colIndex exceeds headers.length - 1 (avoid shifting 0-based label-offset tables!)
    const headersLower = tbl.headers.map((h) => cleanText(h).toLowerCase());
    const allRowCells = tbl.rows.flatMap((rw) => rw.cells);
    const maxCellCol = allRowCells.reduce((mx, c) => (c.colIndex > mx ? c.colIndex : mx), -1);
    const hasZeroCol = allRowCells.some((c) => c.colIndex === 0);
    const tblUsesOneBased = !hasZeroCol && headersLower.length > 0 && maxCellCol >= headersLower.length;
    const normCol = (idx: number) => (tblUsesOneBased ? idx - 1 : idx);

    let ratingCol = -1, volCol = -1, revCol = -1, shareCol = -1;
    let volHdr = "", revHdr = "";
    let isCustomerTable = false;
    for (let hi = 0; hi < headersLower.length; hi++) {
      const h = headersLower[hi]!;
      if (/\b(customer|offtaker|campus|institution|hospital|university|anchor\s*tenant|counterparty|client)\b/.test(h) && !/\b(share|%|mix)\b/.test(h)) {
        isCustomerTable = true;
      } else if (/\b(credit\s*rating|rating|s&p|moody|fitch)\b/.test(h)) {
        ratingCol = hi;
      } else if (/\b(annual\s*)?(thermal|steam|cooling|load|volume|mmbtu|mwh)\b/.test(h) && !/\b(rev|revenue|price|rate)\b/.test(h)) {
        volCol = hi;
        volHdr = h;
      } else if (/\b(annual\s*)?(rev|revenue|billing|contract\s*value)\b/.test(h) && !/\b(share|%|pct)\b/.test(h)) {
        revCol = hi;
        revHdr = h;
      } else if (/\b(share|%|pct|weight|allocation|mix)\b/.test(h)) {
        shareCol = hi;
      }
    }

    if (isCustomerTable && (ratingCol >= 0 || volCol >= 0 || revCol >= 0 || shareCol >= 0)) {
      for (const row of tbl.rows) {
        const nameTxt = cleanText(row.label);
        if (!nameTxt || row.isTotal || /^(total|subtotal|summary|weighted\s*avg)/i.test(nameTxt)) continue;
        let ratingTxt: string | undefined;
        let volVal: number | undefined;
        let revVal: number | undefined;
        let shVal: number | undefined;
        let volRef: DistrictEnergyCellRef | undefined;
        let revRef: DistrictEnergyCellRef | undefined;
        let shRef: DistrictEnergyCellRef | undefined;
        const refs: DistrictEnergyCellRef[] = [
          { sheet: `PDF p.${tbl.page}`, address: `T${tIdx + 1}R${row.rowIndex + 1}`, label: nameTxt },
        ];

        // RT198-08: Extract embedded rating ONLY from trailing parenthesized token "(AA-)" so "Hospital A" or "Building C" never turns into a rating!
        let cleanName = nameTxt;
        const parenMatch = nameTxt.match(/\(([^()]{1,24})\)\s*$/);
        if (parenMatch) {
          const parenRat = classifyCreditRating(parenMatch[1]!);
          if (parenRat.rating) {
            ratingTxt = parenRat.rating;
            cleanName = cleanText(nameTxt.slice(0, parenMatch.index!));
          }
        }

        for (const cell of row.cells) {
          const ci = normCol(cell.colIndex);
          const colHdr = cleanText(cell.colHeader || headersLower[ci] || "").toLowerCase();
          const cellRef: DistrictEnergyCellRef = {
            sheet: `PDF p.${tbl.page}`,
            address: `T${tIdx + 1}R${row.rowIndex + 1}C${ci + 1}`,
            label: `${cleanName} ${colHdr || "value"}`,
          };
          // RT198-08: Handle text rating cells BEFORE `if (!cell.parsed) continue`!
          if ((ci === ratingCol || /\brating\b/.test(colHdr)) && cell.rawText) {
            ratingTxt = cleanText(cell.rawText);
            continue;
          }
          if (!cell.parsed) continue;
          const numVal = Number(cell.parsed.valueMicro) / 1_000_000;
          const isVolHdr = /\b(thermal|steam|cooling|load|volume|mmbtu|mwh)\b/.test(colHdr) && !/\b(rev|revenue)\b/.test(colHdr);
          const isRevHdr = /\b(rev|revenue|billing)\b/.test(colHdr) && !/\b(share|%)\b/.test(colHdr);
          const isShHdr = /\b(share|%|pct|mix)\b/.test(colHdr) || cell.parsed.isPercent;
          if (isVolHdr || (!isRevHdr && !isShHdr && ci === volCol)) {
            // RT198-08: Always convert thermal energy units (MWh/therms -> MMBtu) even if scaleMultiplier > 1n!
            volVal = applyDistrictUnitConversion("annualThermalSalesMmbtu", numVal, volHdr || colHdr, cell.rawText, 1);
            volRef = cellRef;
            refs.push(cellRef);
            if (volVal < 0) state.negativeFindings.push({ label: `${cleanName} Thermal Load`, value: volVal, ref: cellRef });
          } else if (isRevHdr || (!isShHdr && ci === revCol)) {
            revVal = applyDistrictUnitConversion("totalRevenue", numVal, revHdr || colHdr, cell.rawText, bannerScaleNum, cell.parsed.scaleMultiplier > 1n);
            revRef = cellRef;
            refs.push(cellRef);
            if (revVal < 0) state.negativeFindings.push({ label: `${cleanName} Annual Revenue`, value: revVal, ref: cellRef });
          } else if (isShHdr || ci === shareCol) {
            shVal = cell.parsed.isPercent ? numVal : normalizePctValue(numVal, undefined, cell.rawText);
            shRef = cellRef;
            refs.push(cellRef);
            if (shVal < 0) state.negativeFindings.push({ label: `${cleanName} Share (%)`, value: shVal, ref: cellRef });
          }
        }
        const parsedRat = classifyCreditRating(ratingTxt);
        const normNameKey = cleanText(cleanName).toLowerCase();
        if (!state.customers.some((ex) => cleanText(ex.customer).toLowerCase() === normNameKey)) {
          state.customers.push({
            customer: cleanName,
            customerGroup: normalizeCustomerGroup(cleanName),
            creditRating: parsedRat.rating ?? ratingTxt,
            isInvestmentGrade: parsedRat.isIg,
            annualThermalMmbtu: volVal,
            annualRevenue: revVal,
            sharePct: shVal,
            refs,
            volumeRef: volRef,
            revenueRef: revRef,
            shareRef: shRef,
          });
        }
      }
      continue;
    }

    // Standard KPI rows in PDF tables
    for (const row of tbl.rows) {
      const lbl = cleanText(row.label);
      if (!lbl || NEGATED_DISTRICT_RE.test(lbl)) continue;
      allText += " " + lbl;
      if (DISTRICT_ANCHOR_RE.test(lbl)) state.districtEvidenceScore += 2;
      const cls = classifyMetricLabel(lbl);
      if (!cls || row.cells.length === 0) continue;
      const cell = row.cells[0]!;
      if (!cell.parsed) continue;
      const numVal = Number(cell.parsed.valueMicro) / 1_000_000;
      if (!state.currencyExplicit && cell.parsed.currency) {
        const det = detectCurrencyFromText(cell.parsed.currency);
        if (det) { state.currency = det; state.currencyExplicit = true; }
      }
      if (!state.currencyExplicit) {
        const det = detectCurrencyFromText(`${lbl} ${cell.rawText} ${cell.colHeader}`);
        if (det) { state.currency = det; state.currencyExplicit = true; }
      }
      let finalVal: number;
      if (PCT_KEYS.has(cls.key)) {
        finalVal = cell.parsed.isPercent ? numVal : normalizePctValue(numVal, undefined, cell.rawText);
      } else {
        const effScale = cell.parsed.scaleMultiplier > 1n ? 1 : bannerScaleNum;
        finalVal = applyDistrictUnitConversion(cls.key, numVal, lbl, `${cell.colHeader} ${cell.rawText}`, effScale);
      }
      const ci = normCol(cell.colIndex);
      recordExtracted(
        state,
        cls.key,
        finalVal,
        { sheet: `PDF p.${tbl.page}`, address: `T${tIdx + 1}R${row.rowIndex + 1}C${ci + 1}`, label: lbl },
        true,
        cls.priority,
      );
    }
  }

  // 2. Scan narrative claims from PDF
  for (let ni = 0; ni < pdf.narrativeClaims.length; ni++) {
    const nc = pdf.narrativeClaims[ni]!;
    const snippet = cleanText(`${nc.label} ${nc.contextSnippet} ${nc.rawText}`);
    allText += " " + snippet;
    if (NEGATED_DISTRICT_RE.test(snippet)) continue;
    if (DISTRICT_ANCHOR_RE.test(snippet)) state.districtEvidenceScore += 2;
    if (!state.currencyExplicit) {
      const det = detectCurrencyFromText(nc.parsed.currency || snippet);
      if (det) { state.currency = det; state.currencyExplicit = true; }
    }
    if (state.periodLabel === "Current Period") {
      const pm = snippet.match(DATE_HEADER_RE);
      if (pm) state.periodLabel = pm[1]!.trim();
    }
    const cls = classifyMetricLabel(nc.label);
    if (!cls || !nc.parsed) continue;
    const numVal = Number(nc.parsed.valueMicro) / 1_000_000;
    let finalVal: number;
    if (PCT_KEYS.has(cls.key)) {
      finalVal = nc.parsed.isPercent ? numVal : normalizePctValue(numVal, undefined, nc.rawText);
    } else {
      const effScale = nc.parsed.scaleMultiplier > 1n ? 1 : 1;
      finalVal = applyDistrictUnitConversion(cls.key, numVal, nc.label, nc.rawText, effScale);
    }
    recordExtracted(
      state,
      cls.key,
      finalVal,
      { sheet: `PDF p.${nc.page}`, address: `N${ni + 1}`, label: nc.label },
      true,
      cls.priority - 1,
    );
  }

  state.systemType = detectSystemType(allText);
  return state;
}

function fmtMoney(v: number, ccy: string): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const isZeroDec = ccy === "JPY" || ccy === "KRW";
  if (Math.abs(v) >= 1e9) return `${sym}${(v / 1e9).toFixed(2)}B`;
  if (Math.abs(v) >= 1e6) return `${sym}${(v / 1e6).toFixed(2)}M`;
  if (Math.abs(v) >= 1e3) return `${sym}${v.toLocaleString("en-US", { maximumFractionDigits: isZeroDec ? 0 : 0 })}`;
  return `${sym}${isZeroDec ? Math.round(v).toLocaleString("en-US") : v.toFixed(2)}`;
}

function evaluateDistrictEnergy(
  state: DistrictExtractedState,
  sourceName: string,
  sourceType: "xlsx" | "pdf",
  opts: DistrictEnergyAuditOptions,
): DistrictEnergyAuditReport {
  const minAvail = opts.minAvailabilityPct ?? 97.0;
  const failAvail = Math.min(opts.failAvailabilityPct ?? 92.0, minAvail);
  const minDistEff = opts.minDistributionEfficiencyPct ?? 85.0;
  const failDistEff = Math.min(opts.failDistributionEfficiencyPct ?? 75.0, minDistEff);
  const minChpEff = opts.minChpEfficiencyPct ?? 75.0;
  const failChpEff = Math.min(opts.failChpEfficiencyPct ?? 60.0, minChpEff);
  const minFixedShare = opts.minFixedCapacitySharePct ?? 50.0;
  const failFixedShare = Math.min(opts.failFixedCapacitySharePct ?? 30.0, minFixedShare);
  const minFuelPT = opts.minFuelPassThroughSharePct ?? 85.0;
  const failFuelPT = Math.min(opts.failFuelPassThroughSharePct ?? 70.0, minFuelPT);
  const minEbitdaMargin = opts.minEbitdaMarginPct ?? 35.0;
  const failEbitdaMargin = Math.min(opts.failEbitdaMarginPct ?? 20.0, minEbitdaMargin);
  const maxLtc = opts.maxLtcPct ?? 65.0;
  const failLtc = Math.max(opts.failLtcPct ?? 75.0, maxLtc);
  const minDscr = opts.minDscr ?? 1.35;
  const failDscr = Math.min(opts.failDscr ?? 1.15, minDscr);
  const minLlcr = opts.minLlcr ?? 1.45;
  const failLlcr = Math.min(opts.failLlcr ?? 1.20, minLlcr);
  const minDsraMonths = opts.minDsraMonths ?? 6.0;
  const failDsraMonths = Math.min(opts.failDsraMonths ?? 3.0, minDsraMonths);
  const minConcBuffer = opts.minConcessionBufferYrs ?? 5.0;
  const minWalt = opts.minTsaWaltYrs ?? 10.0;
  const failWalt = Math.min(opts.failTsaWaltYrs ?? 5.0, minWalt);
  const minIgShare = opts.minIgSharePct ?? 75.0;
  const failIgShare = Math.min(opts.failIgSharePct ?? 50.0, minIgShare);
  const maxCustShare = opts.maxCustomerSharePct ?? 35.0;
  const failCustShare = Math.max(opts.failCustomerSharePct ?? 50.0, maxCustShare);
  const materiality = Math.max(0, opts.materiality ?? 1.0);
  const ccy = state.currency;

  const checks: DistrictEnergyCheck[] = [];
  const warnings = [...state.warnings];

  const v = (k: MetricKey) => state[k]?.value;
  const refOf = (...ks: MetricKey[]): DistrictEnergyCellRef[] =>
    ks.map((k) => state[k]?.ref).filter((r): r is DistrictEnergyCellRef => Boolean(r));

  // Derive complementary metrics when absent
  const distEffVal = v("distributionEfficiencyPct") ?? (v("thermalLineLossPct") !== undefined ? 100 - v("thermalLineLossPct")! : undefined);
  const lineLossVal = v("thermalLineLossPct") ?? (v("distributionEfficiencyPct") !== undefined ? 100 - v("distributionEfficiencyPct")! : undefined);

  const totalRevVal = v("totalRevenue");
  const fixedShareVal =
    v("fixedCapacitySharePct") ??
    (v("capacityChargeRevenue") !== undefined && totalRevVal !== undefined && totalRevVal > 0
      ? (v("capacityChargeRevenue")! / totalRevVal) * 100
      : undefined);

  const ebitdaVal =
    v("ebitda") ??
    (totalRevVal !== undefined && v("totalOpex") !== undefined ? totalRevVal - v("totalOpex")! : undefined);
  const ebitdaMarginVal =
    v("ebitdaMarginPct") ??
    (ebitdaVal !== undefined && totalRevVal !== undefined && totalRevVal > 0 ? (ebitdaVal / totalRevVal) * 100 : undefined);

  const cfadsVal =
    v("cfads") ??
    (ebitdaVal !== undefined && (v("maintenanceCapex") !== undefined || v("cashTaxes") !== undefined)
      ? ebitdaVal - (v("maintenanceCapex") ?? 0) - (v("cashTaxes") ?? 0)
      : undefined);

  const ltcVal =
    v("ltcPct") ??
    (v("seniorDebt") !== undefined && v("totalProjectCapex") !== undefined && v("totalProjectCapex")! > 0
      ? (v("seniorDebt")! / v("totalProjectCapex")!) * 100
      : undefined);

  const dscrVal =
    v("dscr") ??
    (cfadsVal !== undefined && v("annualDebtService") !== undefined && v("annualDebtService")! > 0
      ? cfadsVal / v("annualDebtService")!
      : undefined);

  const dsraMonthsVal =
    v("dsraMonths") ??
    (v("dsraBalance") !== undefined && v("annualDebtService") !== undefined && v("annualDebtService")! > 0
      ? (v("dsraBalance")! / v("annualDebtService")!) * 12
      : undefined);

  // Customer table aggregation
  let igShareVal = v("igCustomerSharePct");
  let maxCustShareVal = v("maxCustomerSharePct");
  let maxCustName: string | undefined;

  if (state.customers.length > 0) {
    // Normalize share percentages if missing using annualRevenue or annualThermalMmbtu
    const hasExplicitShares = state.customers.some((c) => c.sharePct !== undefined && c.sharePct > 0);
    const totCustRev = state.customers.reduce((a, c) => a + (c.annualRevenue && c.annualRevenue > 0 ? c.annualRevenue : 0), 0);
    const totCustVol = state.customers.reduce((a, c) => a + (c.annualThermalMmbtu && c.annualThermalMmbtu > 0 ? c.annualThermalMmbtu : 0), 0);

    for (const c of state.customers) {
      if (c.sharePct === undefined) {
        if (totCustRev > 0 && c.annualRevenue !== undefined && c.annualRevenue >= 0) {
          c.sharePct = (c.annualRevenue / totCustRev) * 100;
        } else if (totCustVol > 0 && c.annualThermalMmbtu !== undefined && c.annualThermalMmbtu >= 0) {
          c.sharePct = (c.annualThermalMmbtu / totCustVol) * 100;
        }
      }
    }

    const totalShare = state.customers.reduce((a, c) => a + (c.sharePct && c.sharePct > 0 ? c.sharePct : 0), 0);
    if (hasExplicitShares && Math.abs(totalShare - 100) > 2.5) {
      warnings.push(`Customer schedule shares sum to ${totalShare.toFixed(1)}% (expected ~100.0%).`);
    }

    // Group concentration by normalized parent
    const groupTotals = new Map<string, { share: number; display: string }>();
    let igSum = 0;
    let ratedOrUnratedSum = 0;
    for (const c of state.customers) {
      const sh = c.sharePct ?? 0;
      const g = groupTotals.get(c.customerGroup);
      if (g) g.share += sh;
      else groupTotals.set(c.customerGroup, { share: sh, display: c.customer });
      if (c.isInvestmentGrade === true) { igSum += sh; ratedOrUnratedSum += sh; }
      else if (c.isInvestmentGrade === false || c.creditRating === "NR") { ratedOrUnratedSum += sh; }
    }

    if (igShareVal === undefined && totalShare > 0 && ratedOrUnratedSum > 0) {
      igShareVal = (igSum / totalShare) * 100;
    }
    let topGroupShare = -1;
    let topGroupDisplay = "";
    for (const g of groupTotals.values()) {
      if (g.share > topGroupShare) {
        topGroupShare = g.share;
        topGroupDisplay = g.display;
      }
    }
    if (topGroupShare >= 0) {
      if (maxCustShareVal === undefined || topGroupShare > maxCustShareVal) {
        maxCustShareVal = topGroupShare;
      }
      maxCustName = topGroupDisplay;
    }
  }

  // Domain completeness check
  const coreMetricCount = [
    v("steamCapacityMlbsHr"), v("chilledWaterCapacityTons"), v("chpElectricCapacityMw"),
    v("plantAvailabilityPct"), distEffVal, v("chpTotalEfficiencyPct"), v("annualThermalSalesMmbtu"),
    v("capacityChargeRevenue"), v("commodityPassThroughRevenue"), totalRevVal,
    v("totalOpex"), ebitdaVal, cfadsVal, v("totalProjectCapex"), v("seniorDebt"),
    dscrVal, v("llcr"), dsraMonthsVal, v("concessionTenorYrs"), v("tsaWaltYrs"),
  ].filter((x) => x !== undefined).length;

  const isInsufficient = coreMetricCount < 3 || (state.districtEvidenceScore === 0 && coreMetricCount < 6);

  // 1. DIST-01: Plant Availability, Distribution Efficiency & CHP Physics
  if (v("plantAvailabilityPct") !== undefined || distEffVal !== undefined || v("chpTotalEfficiencyPct") !== undefined) {
    const avail = v("plantAvailabilityPct");
    const chpEff = v("chpTotalEfficiencyPct");
    let status: DistrictEnergyCheckStatus = "PASS";
    const notes: string[] = [];
    if (avail !== undefined) {
      notes.push(`Availability ${avail.toFixed(1)}%`);
      if (avail > 100 || avail < failAvail) status = "FAIL";
      else if (avail < minAvail && status === "PASS") status = "WATCH";
    }
    if (distEffVal !== undefined) {
      notes.push(`Dist. Eff ${distEffVal.toFixed(1)}% (Loss ${(lineLossVal ?? 100 - distEffVal).toFixed(1)}%)`);
      if (distEffVal > 100 || distEffVal < failDistEff) status = "FAIL";
      else if (distEffVal < minDistEff && status === "PASS") status = "WATCH";
    }
    if (chpEff !== undefined) {
      notes.push(`CHP Total Eff ${chpEff.toFixed(1)}%`);
      if (chpEff > 100 || chpEff < failChpEff) status = "FAIL";
      else if (chpEff < minChpEff && status === "PASS") status = "WATCH";
    }
    // Cross-check distEff + lineLoss == 100% if both reported
    if (v("distributionEfficiencyPct") !== undefined && v("thermalLineLossPct") !== undefined) {
      const sumEff = v("distributionEfficiencyPct")! + v("thermalLineLossPct")!;
      if (Math.abs(sumEff - 100) > 0.5) {
        status = "FAIL";
        notes.push(`Efficiency + Line Loss = ${sumEff.toFixed(1)}% (expected 100.0%)`);
      }
    }
    checks.push({
      id: "DIST-01",
      category: "Thermal & CHP Physics",
      title: "Central Plant Availability, Distribution Efficiency & CHP Efficiency",
      status,
      expected: `Avail >= ${minAvail.toFixed(1)}%, Dist Eff >= ${minDistEff.toFixed(1)}%, CHP >= ${minChpEff.toFixed(1)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Mission-critical thermal plant & piping network efficiency meet institutional district-energy standards (${notes.join("; ")}).`
          : `Thermal plant or distribution network efficiency breaches institutional threshold (${notes.join("; ")}).`,
      refs: refOf("plantAvailabilityPct", "distributionEfficiencyPct", "thermalLineLossPct", "chpTotalEfficiencyPct"),
    });
  }

  // 2. DIST-02: Revenue Stack Tie & Spark-Spread Insulation
  const revComps = [
    { key: "capacityChargeRevenue" as MetricKey, label: "Capacity Charge", val: v("capacityChargeRevenue") },
    { key: "commodityPassThroughRevenue" as MetricKey, label: "Commodity Pass-Through", val: v("commodityPassThroughRevenue") },
    { key: "chpPowerRevenue" as MetricKey, label: "CHP Electric", val: v("chpPowerRevenue") },
    { key: "connectionFeeRevenue" as MetricKey, label: "Connection/Meter Fees", val: v("connectionFeeRevenue") },
  ].filter((x) => x.val !== undefined);

  if (totalRevVal !== undefined && revComps.length > 0) {
    const sumRev = revComps.reduce((a, b) => a + b.val!, 0);
    const diff = sumRev - totalRevVal;
    const singleExceeds = revComps.some((c) => c.val! - totalRevVal > materiality);
    let status: DistrictEnergyCheckStatus = "PASS";
    let detail = "";
    if (singleExceeds) {
      status = "FAIL";
      detail = `Single revenue component exceeds Total Revenue (${fmtMoney(totalRevVal, ccy)}).`;
    } else if (revComps.length >= 2) {
      if (Math.abs(diff) > materiality) {
        status = "FAIL";
        detail = `Sum of revenue components (${fmtMoney(sumRev, ccy)}) differs from Total Revenue (${fmtMoney(totalRevVal, ccy)}) by ${fmtMoney(diff, ccy)}.`;
      } else {
        detail = `District-energy revenue stack ties within ${fmtMoney(materiality, ccy)} (${revComps.map((c) => `${c.label} ${fmtMoney(c.val!, ccy)}`).join(" + ")} = ${fmtMoney(totalRevVal, ccy)}).`;
      }
    } else {
      detail = `Reported component ${revComps[0]!.label} (${fmtMoney(revComps[0]!.val!, ccy)}) is bounded within Total Revenue (${fmtMoney(totalRevVal, ccy)}).`;
    }
    checks.push({
      id: "DIST-02",
      category: "Revenue & Spark-Spread",
      title: "District Energy Revenue Stack Reconciliation",
      status,
      expected: fmtMoney(totalRevVal, ccy),
      actual: fmtMoney(sumRev, ccy),
      detail,
      refs: refOf("capacityChargeRevenue", "commodityPassThroughRevenue", "chpPowerRevenue", "connectionFeeRevenue", "totalRevenue"),
    });
  }

  // 3. DIST-02B: Fixed Capacity Share & Fuel Pass-Through Insulation (RT198-09: reconcile reported Fixed Capacity Share vs CapRev/TotRev!)
  if (fixedShareVal !== undefined || v("fuelPassThroughSharePct") !== undefined) {
    const fuelPT = v("fuelPassThroughSharePct");
    let status: DistrictEnergyCheckStatus = "PASS";
    const parts: string[] = [];
    if (fixedShareVal !== undefined) {
      parts.push(`Fixed Capacity Share ${fixedShareVal.toFixed(1)}%`);
      if (v("fixedCapacitySharePct") !== undefined && v("capacityChargeRevenue") !== undefined && totalRevVal !== undefined && totalRevVal > 0) {
        const calcFixed = (v("capacityChargeRevenue")! / totalRevVal) * 100;
        if (Math.abs(calcFixed - v("fixedCapacitySharePct")!) > 0.5) {
          status = "FAIL";
          parts.push(`Reported Fixed Share ${v("fixedCapacitySharePct")!.toFixed(1)}% vs CapRev/TotalRev ${calcFixed.toFixed(1)}%`);
        }
      }
      if (fixedShareVal > 100.5 || fixedShareVal < failFixedShare) status = "FAIL";
      else if (fixedShareVal < minFixedShare && status === "PASS") status = "WATCH";
    }
    if (fuelPT !== undefined) {
      parts.push(`Fuel Pass-Through ${fuelPT.toFixed(1)}%`);
      if (fuelPT > 100.5 || fuelPT < failFuelPT) status = "FAIL";
      else if (fuelPT < minFuelPT && status === "PASS") status = "WATCH";
    }
    checks.push({
      id: "DIST-02B",
      category: "Revenue & Spark-Spread",
      title: "Fixed Capacity Charge Share & Fuel Pass-Through Insulation",
      status,
      expected: `Fixed >= ${minFixedShare.toFixed(0)}%, Fuel Pass-Through >= ${minFuelPT.toFixed(0)}%`,
      actual: parts.join(" · "),
      detail:
        status === "PASS"
          ? `Strong capacity-fee base and fuel pass-through clauses insulate cash flows from natural gas & weather volatility (${parts.join("; ")}).`
          : `Unhedged volumetric/fuel spark-spread exposure or capacity-share reconciliation mismatch (${parts.join("; ")}).`,
      refs: refOf("fixedCapacitySharePct", "capacityChargeRevenue", "totalRevenue", "fuelPassThroughSharePct"),
    });
  }

  // 4. DIST-03: OpEx Tie, EBITDA Margin & CFADS Bridge
  const opexComps = [
    { label: "Fuel Input", val: v("fuelInputCost") },
    { label: "Plant O&M", val: v("plantOmExpense") },
    { label: "G&A / Concession", val: v("gaConcessionExpense") },
  ].filter((x) => x.val !== undefined);

  if (v("totalOpex") !== undefined || ebitdaVal !== undefined || cfadsVal !== undefined) {
    let status: DistrictEnergyCheckStatus = "PASS";
    const notes: string[] = [];
    const totOpex = v("totalOpex");

    if (totOpex !== undefined && opexComps.length > 0) {
      const sumOpex = opexComps.reduce((a, b) => a + b.val!, 0);
      if (opexComps.some((c) => c.val! - totOpex > materiality)) {
        status = "FAIL";
        notes.push(`Single OpEx line exceeds Total OpEx (${fmtMoney(totOpex, ccy)})`);
      } else if (opexComps.length >= 2 && Math.abs(sumOpex - totOpex) > materiality) {
        status = "FAIL";
        notes.push(`OpEx sum ${fmtMoney(sumOpex, ccy)} vs Total OpEx ${fmtMoney(totOpex, ccy)}`);
      }
    }

    if (totalRevVal !== undefined && totOpex !== undefined && v("ebitda") !== undefined) {
      const calcEbitda = totalRevVal - totOpex;
      if (Math.abs(calcEbitda - v("ebitda")!) > materiality) {
        status = "FAIL";
        notes.push(`Rev - OpEx (${fmtMoney(calcEbitda, ccy)}) != EBITDA (${fmtMoney(v("ebitda")!, ccy)})`);
      }
    }

    if (ebitdaMarginVal !== undefined) {
      notes.push(`EBITDA Margin ${ebitdaMarginVal.toFixed(1)}%`);
      // RT198-09: Reconcile reported EBITDA Margin vs EBITDA / Total Revenue!
      if (v("ebitdaMarginPct") !== undefined && ebitdaVal !== undefined && totalRevVal !== undefined && totalRevVal > 0) {
        const calcMargin = (ebitdaVal / totalRevVal) * 100;
        if (Math.abs(calcMargin - v("ebitdaMarginPct")!) > 0.5) {
          status = "FAIL";
          notes.push(`Reported EBITDA Margin ${v("ebitdaMarginPct")!.toFixed(1)}% vs EBITDA/Rev ${calcMargin.toFixed(1)}%`);
        }
      }
      if (ebitdaMarginVal < failEbitdaMargin) status = "FAIL";
      else if (ebitdaMarginVal < minEbitdaMargin && status === "PASS") status = "WATCH";
    }

    if (ebitdaVal !== undefined && v("cfads") !== undefined && (v("maintenanceCapex") !== undefined || v("cashTaxes") !== undefined)) {
      const calcCfads = ebitdaVal - (v("maintenanceCapex") ?? 0) - (v("cashTaxes") ?? 0);
      if (Math.abs(calcCfads - v("cfads")!) > materiality) {
        status = "FAIL";
        notes.push(`EBITDA - Maint CapEx - Taxes (${fmtMoney(calcCfads, ccy)}) != CFADS (${fmtMoney(v("cfads")!, ccy)})`);
      } else {
        notes.push(`CFADS ${fmtMoney(v("cfads")!, ccy)} tied`);
      }
    }

    checks.push({
      id: "DIST-03",
      category: "Operating Margin & CFADS",
      title: "OpEx Reconciliation, EBITDA Margin & CFADS Bridge",
      status,
      expected: `EBITDA Margin >= ${minEbitdaMargin.toFixed(1)}%, Exact CFADS Tie`,
      actual: notes.join(" · ") || (ebitdaVal !== undefined ? fmtMoney(ebitdaVal, ccy) : "—"),
      detail:
        status === "PASS"
          ? `Operating cost stack, EBITDA margin, and CFADS bridge reconcile cleanly (${notes.join("; ")}).`
          : `Operating reconciliation break or sub-threshold EBITDA margin (${notes.join("; ")}).`,
      refs: refOf("fuelInputCost", "plantOmExpense", "gaConcessionExpense", "totalOpex", "ebitda", "ebitdaMarginPct", "maintenanceCapex", "cashTaxes", "cfads"),
    });
  }

  // 5. DIST-04: Central Plant & Piping CapEx Tie + Loan-to-Cost (LTC)
  const capexComps = [
    { label: "Central Plant/CHP", val: v("centralPlantCapex") },
    { label: "Distribution Piping", val: v("distributionPipingCapex") },
    { label: "Interconnect/Metering", val: v("interconnectMeteringCapex") },
  ].filter((x) => x.val !== undefined);

  if (v("totalProjectCapex") !== undefined || ltcVal !== undefined) {
    let status: DistrictEnergyCheckStatus = "PASS";
    const notes: string[] = [];
    const totCapex = v("totalProjectCapex");

    if (totCapex !== undefined && capexComps.length > 0) {
      const sumCapex = capexComps.reduce((a, b) => a + b.val!, 0);
      if (capexComps.some((c) => c.val! - totCapex > materiality)) {
        status = "FAIL";
        notes.push(`Single CapEx line exceeds Total CapEx (${fmtMoney(totCapex, ccy)})`);
      } else if (capexComps.length >= 2 && Math.abs(sumCapex - totCapex) > materiality) {
        status = "FAIL";
        notes.push(`CapEx components ${fmtMoney(sumCapex, ccy)} vs Total CapEx ${fmtMoney(totCapex, ccy)}`);
      } else {
        notes.push(`CapEx ${fmtMoney(totCapex, ccy)} tied`);
      }
    }

    if (ltcVal !== undefined) {
      notes.push(`LTC ${ltcVal.toFixed(1)}%`);
      if (v("seniorDebt") !== undefined && totCapex !== undefined && totCapex > 0 && v("ltcPct") !== undefined) {
        const calcLtc = (v("seniorDebt")! / totCapex) * 100;
        if (Math.abs(calcLtc - v("ltcPct")!) > 0.5) {
          status = "FAIL";
          notes.push(`Reported LTC ${v("ltcPct")!.toFixed(1)}% vs Debt/CapEx ${calcLtc.toFixed(1)}%`);
        }
      }
      if (ltcVal > failLtc || ltcVal > 100) status = "FAIL";
      else if (ltcVal > maxLtc && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "DIST-04",
      category: "CapEx & Leverage",
      title: "Central Plant & Piping CapEx Tie + Loan-to-Cost (LTC)",
      status,
      expected: `CapEx Tie & LTC <= ${maxLtc.toFixed(1)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Plant & thermal piping CapEx stack ties and senior leverage is within institutional district-energy guidelines (${notes.join("; ")}).`
          : `CapEx tie mismatch or elevated Loan-to-Cost leverage (${notes.join("; ")}).`,
      refs: refOf("centralPlantCapex", "distributionPipingCapex", "interconnectMeteringCapex", "totalProjectCapex", "seniorDebt", "ltcPct"),
    });
  }

  // 6. DIST-05: Project DSCR, LLCR & DSRA Runway
  if (dscrVal !== undefined || v("llcr") !== undefined || dsraMonthsVal !== undefined) {
    let status: DistrictEnergyCheckStatus = "PASS";
    const notes: string[] = [];

    if (dscrVal !== undefined) {
      notes.push(`DSCR ${dscrVal.toFixed(2)}x`);
      if (cfadsVal !== undefined && v("annualDebtService") !== undefined && v("annualDebtService")! > 0 && v("dscr") !== undefined) {
        const calcDscr = cfadsVal / v("annualDebtService")!;
        if (Math.abs(calcDscr - v("dscr")!) > 0.03) {
          status = "FAIL";
          notes.push(`Reported DSCR ${v("dscr")!.toFixed(2)}x vs CFADS/DS ${calcDscr.toFixed(2)}x`);
        }
      }
      if (dscrVal < failDscr) status = "FAIL";
      else if (dscrVal < minDscr && status === "PASS") status = "WATCH";
    }

    if (v("llcr") !== undefined) {
      const llcr = v("llcr")!;
      notes.push(`LLCR ${llcr.toFixed(2)}x`);
      if (llcr < failLlcr) status = "FAIL";
      else if (llcr < minLlcr && status === "PASS") status = "WATCH";
    }

    if (dsraMonthsVal !== undefined) {
      notes.push(`DSRA ${dsraMonthsVal.toFixed(1)} mos`);
      // RT198-09: Reconcile reported DSRA months vs (DSRA Balance / Annual Debt Service) * 12!
      if (v("dsraMonths") !== undefined && v("dsraBalance") !== undefined && v("annualDebtService") !== undefined && v("annualDebtService")! > 0) {
        const calcMos = (v("dsraBalance")! / v("annualDebtService")!) * 12;
        if (Math.abs(calcMos - v("dsraMonths")!) > 0.1) {
          status = "FAIL";
          notes.push(`Reported DSRA ${v("dsraMonths")!.toFixed(1)} mos vs Balance/DS ${calcMos.toFixed(1)} mos`);
        }
      }
      if (dsraMonthsVal < failDsraMonths) status = "FAIL";
      else if (dsraMonthsVal < minDsraMonths && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "DIST-05",
      category: "Debt Service Coverage",
      title: "Project DSCR, LLCR & Debt Service Reserve Runway",
      status,
      expected: `DSCR >= ${minDscr.toFixed(2)}x, LLCR >= ${minLlcr.toFixed(2)}x, DSRA >= ${minDsraMonths.toFixed(0)} mos`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Project debt service coverage and DSRA liquidity satisfy investment-grade infrastructure covenants (${notes.join("; ")}).`
          : `Debt service coverage or DSRA runway breaches institutional project-finance covenants (${notes.join("; ")}).`,
      refs: refOf("cfads", "annualDebtService", "dscr", "llcr", "dsraBalance", "dsraMonths"),
    });
  }

  // 7. DIST-06: Concession Tenor Tail Risk & Customer TSA WALT
  if (v("concessionTenorYrs") !== undefined || v("tsaWaltYrs") !== undefined) {
    let status: DistrictEnergyCheckStatus = "PASS";
    const notes: string[] = [];
    const concYrs = v("concessionTenorYrs");
    const debtYrs = v("debtTenorYrs");
    const waltYrs = v("tsaWaltYrs");

    if (concYrs !== undefined && debtYrs !== undefined) {
      const tail = concYrs - debtYrs;
      notes.push(`Concession ${concYrs.toFixed(1)}y vs Debt ${debtYrs.toFixed(1)}y (Tail +${tail.toFixed(1)}y)`);
      if (tail < 0) status = "FAIL";
      else if (tail < minConcBuffer && status === "PASS") status = "WATCH";
    } else if (concYrs !== undefined) {
      notes.push(`Concession ${concYrs.toFixed(1)}y`);
    }

    if (waltYrs !== undefined) {
      notes.push(`TSA WALT ${waltYrs.toFixed(1)}y`);
      if (waltYrs < failWalt) status = "FAIL";
      else if (waltYrs < minWalt && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "DIST-06",
      category: "Concession & Contract Tenor",
      title: "Concession Tail Risk & Thermal Services Agreement (TSA) WALT",
      status,
      expected: `Concession >= Debt + ${minConcBuffer.toFixed(0)}y, TSA WALT >= ${minWalt.toFixed(1)}y`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Long-dated concession franchise and customer Thermal Services Agreements eliminate refinancing tail risk (${notes.join("; ")}).`
          : `Concession tail buffer or customer TSA WALT is shorter than institutional infrastructure standards (${notes.join("; ")}).`,
      refs: refOf("concessionTenorYrs", "debtTenorYrs", "tsaWaltYrs"),
    });
  }

  // 8. DIST-07: Anchor Customer Credit Quality (IG Mix) & Concentration
  if (igShareVal !== undefined || maxCustShareVal !== undefined) {
    let status: DistrictEnergyCheckStatus = "PASS";
    const notes: string[] = [];
    if (igShareVal !== undefined) {
      notes.push(`IG Mix ${igShareVal.toFixed(1)}%`);
      if (igShareVal > 100.5 || igShareVal < failIgShare) status = "FAIL";
      else if (igShareVal < minIgShare && status === "PASS") status = "WATCH";
    }
    if (maxCustShareVal !== undefined) {
      notes.push(`Top Customer ${maxCustName ? `${maxCustName} ` : ""}${maxCustShareVal.toFixed(1)}%`);
      if (maxCustShareVal > failCustShare) status = "FAIL";
      else if (maxCustShareVal > maxCustShare && status === "PASS") status = "WATCH";
    }
    const custRefs = [
      ...refOf("igCustomerSharePct", "maxCustomerSharePct"),
      ...state.customers.slice(0, 6).flatMap((c) => c.refs.slice(0, 1)),
    ];
    checks.push({
      id: "DIST-07",
      category: "Customer Credit & Concentration",
      title: "Anchor Hospital / University / Municipal IG Mix & Concentration",
      status,
      expected: `IG >= ${minIgShare.toFixed(0)}%, Max Customer <= ${maxCustShare.toFixed(0)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Anchor institutional customer base exhibits strong investment-grade credit quality and controlled concentration (${notes.join("; ")}).`
          : `Sub-investment-grade exposure or single-customer concentration exceeds diversified district-energy limits (${notes.join("; ")}).`,
      refs: custRefs,
    });
  }

  // 9. DIST-NEG: Non-Negativity Guard
  if (state.negativeFindings.length > 0) {
    checks.push({
      id: "DIST-NEG",
      category: "Data Integrity",
      title: "Non-Negativity Guard on Physical Capacities, Revenues, Costs & Reserves",
      status: "FAIL",
      expected: "All physical, revenue, OpEx, CapEx, debt & customer metrics >= 0",
      actual: `${state.negativeFindings.length} negative value(s)`,
      detail: `Negative values detected: ${state.negativeFindings
        .slice(0, 5)
        .map((f) => `${f.label}=${f.value} (${f.ref.sheet}!${f.ref.address})`)
        .join("; ")}.`,
      refs: state.negativeFindings.slice(0, 8).map((f) => f.ref),
    });
  }

  // 10. DIST-INTEGRITY: Formula Error & Stale Cache Gate
  if (sourceType === "xlsx") {
    const intStatus: DistrictEnergyCheckStatus =
      state.formulaErrorCount > 0 ? "FAIL" : state.staleCacheCount > 0 ? "WATCH" : "PASS";
    checks.push({
      id: "DIST-INTEGRITY",
      category: "Model Integrity",
      title: "Formula Error & Stale Cached Value Integrity Gate",
      status: intStatus,
      expected: "0 Formula Errors, 0 Stale Caches",
      actual: `${state.formulaErrorCount} error(s), ${state.staleCacheCount} stale cache(s)`,
      detail:
        intStatus === "PASS"
          ? "Zero Excel formula errors and zero stale cached values across the district-energy workbook."
          : intStatus === "FAIL"
            ? `${state.formulaErrorCount} Excel formula error(s) detected — model fails institutional audit integrity gate.`
            : `${state.staleCacheCount} stale cached formula value(s) detected — workbook must be recalculated before credit committee sign-off.`,
      refs: [...state.formulaErrorRefs.slice(0, 4), ...state.staleCacheRefs.slice(0, 4)],
    });
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const watchCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  // RT198-10: Non-district workbooks MUST remain INCOMPLETE even when formula errors exist, preserving integrity warnings and enabling paired-mode PDF fallback!
  let overallStatus: DistrictEnergyOverallStatus;
  if (isInsufficient) {
    overallStatus = "INCOMPLETE";
    warnings.push("Insufficient district-energy / CHP / microgrid infrastructure metrics detected for a full institutional audit.");
    if (state.formulaErrorCount > 0) {
      warnings.push(`Workbook also contains ${state.formulaErrorCount} Excel formula error(s).`);
    }
  } else if (failCount > 0) {
    overallStatus = "FAIL";
  } else if (watchCount > 0) {
    overallStatus = "WATCH";
  } else {
    overallStatus = "PASS";
  }

  // Deterministic 0–100 institutional score
  let score = overallStatus === "INCOMPLETE" ? 0 : 100;
  if (overallStatus !== "INCOMPLETE") {
    score -= failCount * 22;
    score -= watchCount * 8;
    score = Math.max(0, Math.min(100, Math.round(score)));
  }
  const grade: DistrictEnergyMetrics["districtGrade"] =
    score >= 95 ? "A+" : score >= 88 ? "A" : score >= 76 ? "B" : score >= 62 ? "C" : score >= 45 ? "D" : "F";

  const metrics: DistrictEnergyMetrics = {
    systemType: state.systemType,
    steamCapacityMlbsHr: v("steamCapacityMlbsHr"),
    chilledWaterCapacityTons: v("chilledWaterCapacityTons"),
    chpElectricCapacityMw: v("chpElectricCapacityMw"),
    plantAvailabilityPct: v("plantAvailabilityPct"),
    distributionEfficiencyPct: distEffVal,
    thermalLineLossPct: lineLossVal,
    chpTotalEfficiencyPct: v("chpTotalEfficiencyPct"),
    annualThermalSalesMmbtu: v("annualThermalSalesMmbtu"),
    capacityChargeRevenue: v("capacityChargeRevenue"),
    commodityPassThroughRevenue: v("commodityPassThroughRevenue"),
    chpPowerRevenue: v("chpPowerRevenue"),
    connectionFeeRevenue: v("connectionFeeRevenue"),
    totalRevenue: totalRevVal,
    fixedCapacitySharePct: fixedShareVal,
    fuelPassThroughSharePct: v("fuelPassThroughSharePct"),
    fuelInputCost: v("fuelInputCost"),
    plantOmExpense: v("plantOmExpense"),
    gaConcessionExpense: v("gaConcessionExpense"),
    totalOpex: v("totalOpex"),
    ebitda: ebitdaVal,
    ebitdaMarginPct: ebitdaMarginVal,
    maintenanceCapex: v("maintenanceCapex"),
    cashTaxes: v("cashTaxes"),
    cfads: cfadsVal,
    centralPlantCapex: v("centralPlantCapex"),
    distributionPipingCapex: v("distributionPipingCapex"),
    interconnectMeteringCapex: v("interconnectMeteringCapex"),
    totalProjectCapex: v("totalProjectCapex"),
    seniorDebt: v("seniorDebt"),
    ltcPct: ltcVal,
    annualDebtService: v("annualDebtService"),
    dscr: dscrVal,
    llcr: v("llcr"),
    dsraBalance: v("dsraBalance"),
    dsraMonths: dsraMonthsVal,
    concessionTenorYrs: v("concessionTenorYrs"),
    debtTenorYrs: v("debtTenorYrs"),
    tsaWaltYrs: v("tsaWaltYrs"),
    igCustomerSharePct: igShareVal,
    maxCustomerSharePct: maxCustShareVal,
    maxCustomerName: maxCustName,
    districtScore: score,
    districtGrade: grade,
  };

  return {
    engineVersion: CROSSFOOT_VERSION,
    sourceName,
    sourceType,
    periodLabel: state.periodLabel,
    currency: ccy,
    overallStatus,
    passCount,
    watchCount,
    failCount,
    metrics,
    customers: state.customers,
    checks,
    warnings,
    formulaErrorCount: state.formulaErrorCount,
    staleCacheCount: state.staleCacheCount,
  };
}

export function runDistrictEnergyAuditFromXlsx(
  wb: XlsxWorkbookModel,
  opts: DistrictEnergyAuditOptions = {},
): DistrictEnergyAuditReport {
  const state = extractFromXlsx(wb, opts);
  return evaluateDistrictEnergy(state, wb.fileName || "district_energy.xlsx", "xlsx", opts);
}

export function runDistrictEnergyAuditFromPdf(
  pdf: PdfExtractionResult,
  opts: DistrictEnergyAuditOptions = {},
): DistrictEnergyAuditReport {
  const state = extractFromPdf(pdf, opts);
  return evaluateDistrictEnergy(state, pdf.fileName || "district_energy.pdf", "pdf", opts);
}

export function formatDistrictEnergyAuditMarkdown(report: DistrictEnergyAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    `# Crossfoot Institutional District-Energy, CHP & Microgrid Concession Audit`,
    ``,
    `- **Source:** \`${report.sourceName}\` (${report.sourceType.toUpperCase()})`,
    `- **System Type / Period / Currency:** ${m.systemType ?? "UNKNOWN"} · ${report.periodLabel} (${ccy})`,
    `- **Engine Version:** v${report.engineVersion}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Score **${m.districtScore}/100 (${m.districtGrade})** (${report.passCount} PASS · ${report.watchCount} WATCH · ${report.failCount} FAIL)`,
    ``,
    `## Key District-Energy & Project-Finance Metrics`,
    ``,
    `| Metric | Value |`,
    `|---|---:|`,
  ];
  if (m.steamCapacityMlbsHr !== undefined) lines.push(`| Steam Capacity | ${m.steamCapacityMlbsHr.toLocaleString("en-US", { maximumFractionDigits: 1 })} MLbs/hr |`);
  if (m.chilledWaterCapacityTons !== undefined) lines.push(`| Chilled-Water Capacity | ${m.chilledWaterCapacityTons.toLocaleString("en-US", { maximumFractionDigits: 0 })} Cooling Tons |`);
  if (m.chpElectricCapacityMw !== undefined) lines.push(`| CHP Electric Capacity | ${m.chpElectricCapacityMw.toFixed(1)} MW |`);
  if (m.plantAvailabilityPct !== undefined) lines.push(`| Central Plant Availability | ${m.plantAvailabilityPct.toFixed(1)}% |`);
  if (m.distributionEfficiencyPct !== undefined) lines.push(`| Thermal Distribution Efficiency | ${m.distributionEfficiencyPct.toFixed(1)}% |`);
  if (m.chpTotalEfficiencyPct !== undefined) lines.push(`| CHP Total Efficiency | ${m.chpTotalEfficiencyPct.toFixed(1)}% |`);
  if (m.totalRevenue !== undefined) lines.push(`| Total Revenue | ${fmtMoney(m.totalRevenue, ccy)} |`);
  if (m.fixedCapacitySharePct !== undefined) lines.push(`| Fixed Capacity Charge Share | ${m.fixedCapacitySharePct.toFixed(1)}% |`);
  if (m.fuelPassThroughSharePct !== undefined) lines.push(`| Fuel Pass-Through Share | ${m.fuelPassThroughSharePct.toFixed(1)}% |`);
  if (m.ebitda !== undefined) lines.push(`| Project EBITDA | ${fmtMoney(m.ebitda, ccy)} |`);
  if (m.ebitdaMarginPct !== undefined) lines.push(`| EBITDA Margin | ${m.ebitdaMarginPct.toFixed(1)}% |`);
  if (m.cfads !== undefined) lines.push(`| CFADS | ${fmtMoney(m.cfads, ccy)} |`);
  if (m.totalProjectCapex !== undefined) lines.push(`| Total Project CapEx | ${fmtMoney(m.totalProjectCapex, ccy)} |`);
  if (m.seniorDebt !== undefined) lines.push(`| Senior Debt | ${fmtMoney(m.seniorDebt, ccy)} |`);
  if (m.ltcPct !== undefined) lines.push(`| Loan-to-Cost (LTC) | ${m.ltcPct.toFixed(1)}% |`);
  if (m.dscr !== undefined) lines.push(`| Project DSCR | ${m.dscr.toFixed(2)}x |`);
  if (m.llcr !== undefined) lines.push(`| Project LLCR | ${m.llcr.toFixed(2)}x |`);
  if (m.dsraMonths !== undefined) lines.push(`| DSRA Runway | ${m.dsraMonths.toFixed(1)} months |`);
  if (m.concessionTenorYrs !== undefined) lines.push(`| Concession Tenor | ${m.concessionTenorYrs.toFixed(1)} yrs |`);
  if (m.tsaWaltYrs !== undefined) lines.push(`| Customer TSA WALT | ${m.tsaWaltYrs.toFixed(1)} yrs |`);
  if (m.igCustomerSharePct !== undefined) lines.push(`| Investment-Grade Customer Mix | ${m.igCustomerSharePct.toFixed(1)}% |`);
  if (m.maxCustomerSharePct !== undefined) lines.push(`| Top Customer Concentration | ${m.maxCustomerName ? `${m.maxCustomerName} · ` : ""}${m.maxCustomerSharePct.toFixed(1)}% |`);

  lines.push(``, `## Audit Proofs`, ``, `| ID | Status | Check | Expected | Actual |`, `|---|---|---|---|---|`);
  for (const ch of report.checks) {
    lines.push(`| ${ch.id} | **${ch.status}** | ${ch.title} | ${ch.expected ?? "—"} | ${ch.actual ?? "—"} |`);
  }

  if (report.customers.length > 0) {
    lines.push(``, `## Anchor Customer Credit Schedule`, ``, `| Customer | Parent Group | Rating | IG | Annual Load (MMBtu) | Annual Revenue | Share |`, `|---|---|---|---|---:|---:|---:|`);
    for (const c of report.customers) {
      lines.push(
        `| ${c.customer} | ${c.customerGroup} | ${c.creditRating ?? "—"} | ${c.isInvestmentGrade === true ? "Yes" : c.isInvestmentGrade === false && c.creditRating !== "NR" ? "No" : "Unrated"} | ${c.annualThermalMmbtu !== undefined ? c.annualThermalMmbtu.toLocaleString("en-US", { maximumFractionDigits: 0 }) : "—"} | ${c.annualRevenue !== undefined ? fmtMoney(c.annualRevenue, ccy) : "—"} | ${c.sharePct !== undefined ? `${c.sharePct.toFixed(1)}%` : "—"} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings & Scope Notes`, ``);
    for (const w of report.warnings) lines.push(`- ${w}`);
  }
  return lines.join("\n") + "\n";
}
