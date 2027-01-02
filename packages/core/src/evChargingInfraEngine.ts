/**
 * Crossfoot Institutional Electric-Vehicle (EV) DC Fast-Charging Network,
 * Fleet-Depot Electrification & NEVI Infrastructure Project-Finance Engine
 * (v21.2.0 — Enterprise Super-Engine #87 · 2,220 Canonical Functions!)
 *
 * Audits institutional DC fast-charging (DCFC), heavy-duty fleet-depot electrification &
 * NEVI corridor project-finance models (EVgo DOE LPO / GM / Pilot, IONNA 8-OEM JV,
 * Electrify America, Fastned, TeraWatt Infrastructure, Zeem, WattEV, Kempower):
 *  - DCFC Fleet Physics & NEVI Statutory Uptime (23 CFR §680.116): Active Stalls, Nameplate
 *    kW/Stall, Utilization (>= 18.0%; fail < 10.0%), kWh/Stall/Day × Stalls × 365 Annual kWh
 *    Cross-Check & Network Uptime (>= 97.0% NEVI statutory mandate; fail < 90.0%)
 *  - Retail Tariff, Demand-Charge Spread & Revenue Stack Tie: Charging Session + Dedicated
 *    Fleet/OEM Subscription + LCFS/RIN/Utility Make-Ready Incentive + Site-Host/Media Revenue
 *    = Total Revenue (single-component > Total guard), Gross Margin/kWh & Charging Gross Margin
 *    (>= 38.0%; fail < 22.0%)
 *  - Utility Power & Demand Charges, Site Lease, Charger O&M, EBITDA Margin (>= 25.0%; fail < 12.0%)
 *    & CFADS Bridge (with component-vs-reported EBITDA Margin cross-check)
 *  - Gross Hardware + Civil/Make-Ready/Transformer CapEx - NEVI/Utility Grants = Net Project CapEx,
 *    Net CapEx/Stall (<= $150k USD benchmark) & Loan-to-Cost (LTC <= 65.0%; fail > 75.0%)
 *  - Project-Finance DSCR (>= 1.40x; fail < 1.15x), LLCR (>= 1.50x; fail < 1.20x) &
 *    DSRA (>= 6.0 months; fail < 3.0 months) with reported-vs-derived cross-checks
 *  - Site-Host Lease Tenor vs Debt Tenor (Zero Lease Tail Risk >= Debt + 3 yrs; fail < Debt),
 *    Dedicated Fleet/OEM WALT (>= 7.0 yrs; fail < 3.0 yrs) & Contracted Fleet Share (>= 35.0%)
 *  - Site-Host / Fleet / OEM Counterparty Credit Quality (IG >= 65.0%, exact BBB- IG!) &
 *    Subsidiary-Normalized Concentration (<= 35.0%; fail > 55.0%)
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

export type EvChargingCheckStatus = "PASS" | "WATCH" | "FAIL";
export type EvChargingOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface EvChargingCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface EvCounterpartyRow {
  counterparty: string;
  counterpartyGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  stalls?: number;
  annualRevenue?: number;
  sharePct?: number;
  refs: EvChargingCellRef[];
  stallsRef?: EvChargingCellRef;
  revenueRef?: EvChargingCellRef;
  shareRef?: EvChargingCellRef;
}

export interface EvChargingCheck {
  id: string;
  category: string;
  title: string;
  status: EvChargingCheckStatus;
  expected?: string;
  actual?: string;
  detail: string;
  refs: EvChargingCellRef[];
}

export interface EvChargingMetrics {
  networkType?: "PUBLIC_DCFC" | "FLEET_DEPOT" | "NEVI_CORRIDOR" | "OEM_JV" | "UNKNOWN";
  activeStalls?: number;
  nameplateKwPerStall?: number;
  utilizationPct?: number;
  kwhPerStallDay?: number;
  annualKwhDispensed?: number;
  networkUptimePct?: number;
  retailTariffPerKwh?: number;
  utilityCostPerKwh?: number;
  grossMarginPerKwh?: number;
  chargingGrossMarginPct?: number;
  chargingSessionRevenue?: number;
  fleetSubscriptionRevenue?: number;
  creditIncentiveRevenue?: number;
  siteHostMediaRevenue?: number;
  totalRevenue?: number;
  utilityPowerDemandCost?: number;
  siteLeaseExpense?: number;
  chargerOmExpense?: number;
  gaExpense?: number;
  totalOpex?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
  maintenanceCapex?: number;
  cashTaxes?: number;
  cfads?: number;
  hardwareCapex?: number;
  civilGridCapex?: number;
  softPermittingCapex?: number;
  grossProjectCapex?: number;
  neviUtilityGrants?: number;
  netProjectCapex?: number;
  netCapexPerStall?: number;
  seniorDebt?: number;
  ltcPct?: number;
  annualDebtService?: number;
  dscr?: number;
  llcr?: number;
  dsraBalance?: number;
  dsraMonths?: number;
  siteLeaseTenorYrs?: number;
  debtTenorYrs?: number;
  fleetContractWaltYrs?: number;
  contractedFleetSharePct?: number;
  igCounterpartySharePct?: number;
  maxCounterpartySharePct?: number;
  maxCounterpartyName?: string;
  evScore: number;
  evGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface EvChargingAuditOptions {
  /** Minimum NEVI statutory network uptime % (default 97.0%; fail < 90.0%) */
  minUptimePct?: number;
  failUptimePct?: number;
  /** Minimum DCFC stall utilization % (default 18.0%; fail < 10.0%) */
  minUtilizationPct?: number;
  failUtilizationPct?: number;
  /** Minimum charging gross margin % (default 38.0%; fail < 22.0%) */
  minGrossMarginPct?: number;
  failGrossMarginPct?: number;
  /** Minimum EBITDA margin % (default 25.0%; fail < 12.0%) */
  minEbitdaMarginPct?: number;
  failEbitdaMarginPct?: number;
  /** Maximum Net CapEx per stall (default $150,000 USD; fail > $225,000) */
  maxNetCapexPerStall?: number;
  failNetCapexPerStall?: number;
  /** Maximum Loan-to-Cost % (default 65.0%; fail > 75.0%) */
  maxLtcPct?: number;
  failLtcPct?: number;
  /** Minimum Project DSCR (default 1.40x; fail < 1.15x) */
  minDscr?: number;
  failDscr?: number;
  /** Minimum Project LLCR (default 1.50x; fail < 1.20x) */
  minLlcr?: number;
  failLlcr?: number;
  /** Minimum DSRA runway months (default 6.0; fail < 3.0) */
  minDsraMonths?: number;
  failDsraMonths?: number;
  /** Minimum site lease tail buffer over debt tenor yrs (default 3.0; fail < 0) */
  minLeaseBufferYrs?: number;
  /** Minimum fleet/OEM contract WALT yrs (default 7.0; fail < 3.0) */
  minFleetWaltYrs?: number;
  failFleetWaltYrs?: number;
  /** Minimum contracted fleet/subscription revenue share % (default 35.0%; fail < 15.0%) */
  minContractedSharePct?: number;
  failContractedSharePct?: number;
  /** Minimum IG site-host/fleet counterparty share % (default 65.0%; fail < 40.0%) */
  minIgSharePct?: number;
  failIgSharePct?: number;
  /** Maximum single counterparty concentration % (default 35.0%; fail > 55.0%) */
  maxCounterpartySharePct?: number;
  failCounterpartySharePct?: number;
  /** Currency tie materiality threshold (default 1.0) */
  materiality?: number;
  currency?: string;
}

export interface EvChargingAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceType: "xlsx" | "pdf";
  periodLabel: string;
  currency: string;
  overallStatus: EvChargingOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: EvChargingMetrics;
  counterparties: EvCounterpartyRow[];
  checks: EvChargingCheck[];
  warnings: string[];
  formulaErrorCount: number;
  staleCacheCount: number;
}

interface ExtractedNumber {
  value: number;
  ref: EvChargingCellRef;
  isSummarySheet: boolean;
  priority: number;
}

interface EvExtractedState {
  networkType?: EvChargingMetrics["networkType"];
  activeStalls?: ExtractedNumber;
  nameplateKwPerStall?: ExtractedNumber;
  utilizationPct?: ExtractedNumber;
  kwhPerStallDay?: ExtractedNumber;
  annualKwhDispensed?: ExtractedNumber;
  networkUptimePct?: ExtractedNumber;
  retailTariffPerKwh?: ExtractedNumber;
  utilityCostPerKwh?: ExtractedNumber;
  grossMarginPerKwh?: ExtractedNumber;
  chargingGrossMarginPct?: ExtractedNumber;
  chargingSessionRevenue?: ExtractedNumber;
  fleetSubscriptionRevenue?: ExtractedNumber;
  creditIncentiveRevenue?: ExtractedNumber;
  siteHostMediaRevenue?: ExtractedNumber;
  totalRevenue?: ExtractedNumber;
  utilityPowerDemandCost?: ExtractedNumber;
  siteLeaseExpense?: ExtractedNumber;
  chargerOmExpense?: ExtractedNumber;
  gaExpense?: ExtractedNumber;
  totalOpex?: ExtractedNumber;
  ebitda?: ExtractedNumber;
  ebitdaMarginPct?: ExtractedNumber;
  maintenanceCapex?: ExtractedNumber;
  cashTaxes?: ExtractedNumber;
  cfads?: ExtractedNumber;
  hardwareCapex?: ExtractedNumber;
  civilGridCapex?: ExtractedNumber;
  softPermittingCapex?: ExtractedNumber;
  grossProjectCapex?: ExtractedNumber;
  neviUtilityGrants?: ExtractedNumber;
  netProjectCapex?: ExtractedNumber;
  netCapexPerStall?: ExtractedNumber;
  seniorDebt?: ExtractedNumber;
  ltcPct?: ExtractedNumber;
  annualDebtService?: ExtractedNumber;
  dscr?: ExtractedNumber;
  llcr?: ExtractedNumber;
  dsraBalance?: ExtractedNumber;
  dsraMonths?: ExtractedNumber;
  siteLeaseTenorYrs?: ExtractedNumber;
  debtTenorYrs?: ExtractedNumber;
  fleetContractWaltYrs?: ExtractedNumber;
  contractedFleetSharePct?: ExtractedNumber;
  igCounterpartySharePct?: ExtractedNumber;
  maxCounterpartySharePct?: ExtractedNumber;
  counterparties: EvCounterpartyRow[];
  negativeFindings: Array<{ label: string; value: number; ref: EvChargingCellRef }>;
  warnings: string[];
  currency: string;
  currencyExplicit: boolean;
  periodLabel: string;
  formulaErrorCount: number;
  staleCacheCount: number;
  formulaErrorRefs: EvChargingCellRef[];
  staleCacheRefs: EvChargingCellRef[];
  evEvidenceScore: number;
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

const SUMMARY_SHEET_RE = /ev|dcfc|charg|nevi|depot|fleet|stall|supercharg|electrif|summary|exec|dashboard|model|cash\s*flow|project|credit|overview/i;
const UNRELATED_SHEET_RE = /\b(rng|biogas|landfill|desalination|cold\s*storage|railcar|aircraft|aviation|district\s*energy|chp|satellite|mining|mortgage|rmbs|c-?pace)\b/i;
const NEGATED_EVCH_RE = /\b(?:(?:no|without|excluding|excludes?|not\s+an?)\s+|non[-\s]?)(?:ev\s*charg|dc\s*fast\s*charg|dcfc|nevi|charging\s*(?:network|station|stall|depot)|fleet\s*electrification)\b/i;
const EVCH_ANCHOR_RE = /\b(ev\s*(?:dc\s*)?(?:fast[-\s]?)?charg|dcfc|nevi|23\s*cfr\s*680|charging\s*(?:stalls?|ports?|network|sessions?|depot|plaza|hub)|kwh\s*(?:dispensed|per\s*stall|\/stall)|demand[-\s]?charge|make[-\s]?ready|fleet\s*(?:depot\s*)?electrification|evgo|ionna|fastned|electrify\s*america|supercharger|ccs1?|nacs|j3400)\b/i;
const DATE_HEADER_RE = /\b(FY\s*20\d{2}|CY\s*20\d{2}|Q[1-4]\s*20\d{2}|20\d{2}[EAP]?|LTM|NTM|YTD|TTM)\b/i;
const NON_METRIC_HEADER_RE = /^(total|summary|metric|line\s*item|description|unit|units|notes?|comments?|assumptions?|source|ref|status|check|category|tier|rating)$/i;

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
  // RT199-01: Check negative/sub-IG & unrated BEFORE positive IG, and guard positive IG with `(?<![a-z-])`!
  if (/\b(unrated|not\s*rated|nr\b)\b/i.test(raw)) return { rating: "NR", isIg: undefined };
  if (/\b(non[-\s]?ig|sub[-\s]?ig|ex[-\s]?ig|not\s+investment\s*grade|below\s+(?:investment\s*grade|ig)|high\s*yield|sub[-\s]?investment|junk|speculative)\b/i.test(raw)) {
    return { rating: "Sub-IG", isIg: false };
  }
  if (/(?<![a-z-])(?:investment\s*grade|ig)\b/i.test(raw)) return { rating: "IG", isIg: true };
  return {};
}

const AMBIGUOUS_PREFIX_TOKENS = new Set([
  "american", "united", "national", "general", "first", "metro", "city", "state",
  "north", "south", "east", "west", "pacific", "atlantic", "midwest", "regional",
  "global", "international", "express", "travel", "pilot", "retail", "grocery",
]);

function normalizeCounterpartyGroup(name: string): string {
  const nfd = cleanText(name)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase();
  const stripped = nfd
    .replace(/\b(inc\.?|incorporated|corp\.?|corporation|llc|l\.l\.c\.?|ltd\.?|limited|lp|l\.p\.?|plc|co\.?|company|holdings?|group|stores?|properties|realty|plaza|hub|depot|corridor|east|west|north|south|fleet|charging|motors?)\b/g, " ")
    .replace(/[^a-z0-9\s]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (!stripped) return cleanText(name).toLowerCase();
  const tokens = stripped.split(" ").filter(Boolean);
  if (tokens.length >= 2 && AMBIGUOUS_PREFIX_TOKENS.has(tokens[0]!)) {
    return tokens.slice(0, 3).join(" ");
  }
  return tokens.slice(0, 2).join(" ");
}

type MetricKey =
  | "activeStalls"
  | "nameplateKwPerStall"
  | "utilizationPct"
  | "kwhPerStallDay"
  | "annualKwhDispensed"
  | "networkUptimePct"
  | "retailTariffPerKwh"
  | "utilityCostPerKwh"
  | "grossMarginPerKwh"
  | "chargingGrossMarginPct"
  | "chargingSessionRevenue"
  | "fleetSubscriptionRevenue"
  | "creditIncentiveRevenue"
  | "siteHostMediaRevenue"
  | "totalRevenue"
  | "utilityPowerDemandCost"
  | "siteLeaseExpense"
  | "chargerOmExpense"
  | "gaExpense"
  | "totalOpex"
  | "ebitda"
  | "ebitdaMarginPct"
  | "maintenanceCapex"
  | "cashTaxes"
  | "cfads"
  | "hardwareCapex"
  | "civilGridCapex"
  | "softPermittingCapex"
  | "grossProjectCapex"
  | "neviUtilityGrants"
  | "netProjectCapex"
  | "netCapexPerStall"
  | "seniorDebt"
  | "ltcPct"
  | "annualDebtService"
  | "dscr"
  | "llcr"
  | "dsraBalance"
  | "dsraMonths"
  | "siteLeaseTenorYrs"
  | "debtTenorYrs"
  | "fleetContractWaltYrs"
  | "contractedFleetSharePct"
  | "igCounterpartySharePct"
  | "maxCounterpartySharePct";

const MONETARY_KEYS = new Set<MetricKey>([
  "chargingSessionRevenue",
  "fleetSubscriptionRevenue",
  "creditIncentiveRevenue",
  "siteHostMediaRevenue",
  "totalRevenue",
  "utilityPowerDemandCost",
  "siteLeaseExpense",
  "chargerOmExpense",
  "gaExpense",
  "totalOpex",
  "ebitda",
  "maintenanceCapex",
  "cashTaxes",
  "cfads",
  "hardwareCapex",
  "civilGridCapex",
  "softPermittingCapex",
  "grossProjectCapex",
  "neviUtilityGrants",
  "netProjectCapex",
  "seniorDebt",
  "annualDebtService",
  "dsraBalance",
]);

const PCT_KEYS = new Set<MetricKey>([
  "utilizationPct",
  "networkUptimePct",
  "chargingGrossMarginPct",
  "ebitdaMarginPct",
  "ltcPct",
  "contractedFleetSharePct",
  "igCounterpartySharePct",
  "maxCounterpartySharePct",
]);

const SIGNED_ALLOWED_KEYS = new Set<MetricKey>([
  "grossMarginPerKwh",
  "chargingGrossMarginPct",
  "ebitda",
  "ebitdaMarginPct",
  "cfads",
  "dscr",
  "llcr",
]);

function classifyMetricLabel(rawLabel: string): { key: MetricKey; priority: number } | null {
  const l = cleanText(rawLabel).toLowerCase();
  if (!l || l.length < 3 || NON_METRIC_HEADER_RE.test(l)) return null;
  if (/\b(target|covenant|minimum|maximum|threshold|limit|floor|cap|benchmark|guideline|budget\s*variance|delta|diff)\b/.test(l)) {
    return null;
  }

  // RT199-02 + RT199-03 + RT199-04: Ratios, percentages & per-kWh unit economics FIRST, with proper `%` boundaries & `($/kWh)` / `(¢/kWh)` support!
  const PCT_SFX = "(?:%(?=$|[\\s)/,])|\\b(?:pct|percent|share|mix)\\b)";
  const PER_KWH = "(?:\\(\\s*(?:[$€£¢]|[a-z]+)?\\/kwh\\s*\\)|\\bper\\s*kwh\\b|(?:[$€£¢]\\/|\\/)kwh\\b)";
  if (/\bebitda\s*margin\b/.test(l)) return { key: "ebitdaMarginPct", priority: 10 };
  if (new RegExp(`\\b(charging\\s*|network\\s*)?gross\\s*margin\\s*(?:\\(\\s*%\\s*\\)|${PCT_SFX})`, "i").test(l)) return { key: "chargingGrossMarginPct", priority: 10 };
  if (new RegExp(`\\b(?:gross|unit)\\s*margin\\s*${PER_KWH}`, "i").test(l)) return { key: "grossMarginPerKwh", priority: 10 };
  if (new RegExp(`\\b(?:retail\\s*tariff|charging\\s*(?:price|rate|tariff|rev(?:enue)?)|avg\\s*price|tariff)\\s*${PER_KWH}`, "i").test(l)) return { key: "retailTariffPerKwh", priority: 10 };
  if (new RegExp(`\\b(?:utility|electricity|power|energy|demand[-\\s]?charge)(?:\\s+(?:power|electricity|energy))?\\s*(?:cost|rate|tariff)\\s*${PER_KWH}`, "i").test(l)) return { key: "utilityCostPerKwh", priority: 10 };
  if (/\b(network|charger|station|nevi|dcfc|system)\s*(?:uptime|availability)\b|\buptime\b/.test(l)) return { key: "networkUptimePct", priority: 10 };
  if (/\b(stall|charger|network|port|dcfc)?\s*utilization\b/.test(l)) return { key: "utilizationPct", priority: 10 };
  if (/\b(ltc|loan[-\s]?to[-\s]?cost|debt[-\s]?to[-\s]?capex)\b/.test(l)) return { key: "ltcPct", priority: 10 };
  if (new RegExp(`\\b(contracted|dedicated|fleet|oem|subscription)\\s*(?:rev(?:enue)?\\s*|load\\s*)?${PCT_SFX}`, "i").test(l)) return { key: "contractedFleetSharePct", priority: 10 };
  if (new RegExp(`\\b(ig|investment[-\\s]?grade)\\s*(?:site[-\\s]?host|fleet|oem|counterparty|customer|partner)?\\s*${PCT_SFX}`, "i").test(l)) return { key: "igCounterpartySharePct", priority: 10 };
  if (new RegExp(`\\b(max|top|largest|single)\\s*(?:site[-\\s]?host|fleet|oem|counterparty|customer|partner)\\s*(?:concentration|exposure|${PCT_SFX})`, "i").test(l)) return { key: "maxCounterpartySharePct", priority: 10 };

  // Coverage & Tenor (RT199-04: DSRA Account/Coverage (Months), Site Lease WALT/Maturity/Remaining)
  if (/\b(dscr|debt\s*service\s*coverage)\b/.test(l)) return { key: "dscr", priority: 10 };
  if (/\b(llcr|loan\s*life\s*coverage)\b/.test(l)) return { key: "llcr", priority: 10 };
  if (/\b(?:dsra|debt\s*service\s*reserve)(?:\s+(?:account|coverage|balance))?[\s(-]*(?:runway|months?|mos\.?|coverage\s*months?)\b/.test(l)) return { key: "dsraMonths", priority: 10 };
  if (/\b(dsra|debt\s*service\s*reserve\s*(?:account|balance|funded)?)\b/.test(l)) return { key: "dsraBalance", priority: 9 };
  if (/\b(site[-\s]?host|site|ground|depot)\s*lease\s*(?:remaining\s*)?(?:tenor|term|life|walt|maturity|remaining)\b/.test(l)) return { key: "siteLeaseTenorYrs", priority: 10 };
  if (/\b(debt|senior\s*debt|loan|facility|lpo)\s*(?:remaining\s*)?(?:tenor|term|maturity)\b/.test(l)) return { key: "debtTenorYrs", priority: 10 };
  if (/\b(fleet|oem|dedicated|customer|offtake)\s*(?:contract\s*)?(?:walt|weighted\s*avg\s*(?:life|term)|tenor|term)\b|\bwalt\b/.test(l)) return { key: "fleetContractWaltYrs", priority: 10 };

  // Physical Throughput & Per-Stall CapEx (RT199-04: reject Gross CapEx/Stall as netCapexPerStall, accept per charger)
  if (!/\bgross\b/.test(l) && /\b(net\s*)?capex\s*(?:per\s*(?:stall|port|charger)|\/(?:stall|port|charger))\b/.test(l)) return { key: "netCapexPerStall", priority: 10 };
  if (/\b(kwh\s*(?:per\s*stall\s*per\s*day|\/stall\/day|per\s*stall[-\s]?day)|daily\s*kwh\s*per\s*stall|throughput\s*per\s*stall)\b/.test(l)) return { key: "kwhPerStallDay", priority: 10 };
  if (/\b(annual\s*)?(?:energy|kwh|mwh|gwh|electricity)\s*(?:dispensed|delivered|sold|throughput|volume)\b|\bannual\s*kwh\b/.test(l)) return { key: "annualKwhDispensed", priority: 10 };
  if (/\b(nameplate|rated|peak|avg)\s*(?:power|kw|output)\s*(?:per\s*(?:stall|port|charger)|\/(?:stall|port|charger))\b|\bkw\s*(?:per\s*stall|\/stall)\b/.test(l)) return { key: "nameplateKwPerStall", priority: 10 };

  // Revenue Stack (explicit Total FIRST; exclude per-kWh unit rates & percentage share rows!)
  if (!/\bper\s*kwh\b|\/kwh|%|\b(share|pct|percent)\b/i.test(l)) {
    if (/\btotal\s+(?:ev\s*|charging\s*|charger\s*|stall\s*|network\s*|project\s*|gross\s*|net\s*|operating\s*)?rev(?:enue|enues)\b/.test(l)) return { key: "totalRevenue", priority: 10 };
    if (/\b(charging\s*session|retail\s*charging|public\s*charging|pay[-\s]?as[-\s]?you[-\s]?go|session|charger|stall|charging\s*port)\s*rev(?:enue)?\b/.test(l)) return { key: "chargingSessionRevenue", priority: 10 };
    if (/\b(fleet|oem|dedicated|subscription|membership|capacity\s*fee|depot)\s*(?:charging\s*)?rev(?:enue)?\b/.test(l)) return { key: "fleetSubscriptionRevenue", priority: 10 };
    if (/\b(lcfs|rin|credit|regulatory|carbon\s*credit|incentive)\s*rev(?:enue)?\b/.test(l)) return { key: "creditIncentiveRevenue", priority: 10 };
    if (/\b(site[-\s]?host|advertising|media|ancillary|sponsorship|retail\s*partner)\s*(?:lease\s*)?rev(?:enue)?\b/.test(l)) return { key: "siteHostMediaRevenue", priority: 10 };
    if (/\b(?:ev\s*|charging\s*|project\s*)?rev(?:enue|enues)\b/.test(l)) return { key: "totalRevenue", priority: 9 };
  }

  // OpEx, EBITDA & CFADS (explicit Total FIRST; exclude per-kWh & %!)
  if (/\btotal\s+(?:network\s*|charging\s*|charger\s*|project\s*|operating\s*)?(?:operating\s*(?:expenses?|costs?)|opex)\b/.test(l)) return { key: "totalOpex", priority: 10 };
  if (!/\bper\s*kwh\b|\/kwh/i.test(l) && /\b(utility|electricity|power|energy|demand[-\s]?charge)(?:\s+(?:power|electricity|energy|utility))?\s*(?:(?:&|and)\s*demand\s*)?(?:cost|costs|expense|opex|charges?)\b/.test(l)) return { key: "utilityPowerDemandCost", priority: 10 };
  if (!/%|\b(tenor|term|life|walt|maturity|remaining|expir\w*|share|pct|percent|rev(?:enue)?)\b/.test(l) && /\b(site[-\s]?host|site|ground|depot)\s*(?:lease|rent)\s*(?:expense|cost|opex)?\b/.test(l)) return { key: "siteLeaseExpense", priority: 10 };
  if (/\b(charger|hardware|network|station|software)\s*(?:o&m|o\s*&\s*m|maintenance|networking|opex|operating\s*expense)\b/.test(l)) return { key: "chargerOmExpense", priority: 10 };
  if (!/%|\b(capex|pct|percent|headcount|fte)\b/.test(l) && /\b(g&a|g\s*&\s*a|general\s*(?:&|and)\s*admin|insurance|admin(?:istrative)?)\s*(?:expense|cost|opex)\b/.test(l)) return { key: "gaExpense", priority: 9 };
  if (/\b(?:operating\s*(?:expenses?|costs?)|opex)\b/.test(l)) return { key: "totalOpex", priority: 9 };
  if (/\b(adjusted\s*|project\s*|operating\s*)?ebitda\b/.test(l)) return { key: "ebitda", priority: 10 };
  if (/\b(maintenance|sustaining|replacement|lifecycle)\s*capex\b|\bmaintenance\s*reserve\b/.test(l)) return { key: "maintenanceCapex", priority: 10 };
  if (/\b(cash\s*tax(?:es)?|income\s*tax(?:es)?|tax\s*paid)\b/.test(l)) return { key: "cashTaxes", priority: 9 };
  if (/\b(cfads|cash\s*flow\s*available\s*for\s*debt\s*service)\b/.test(l)) return { key: "cfads", priority: 10 };

  // CapEx, NEVI Grants & Debt (Debt Service BEFORE Senior Debt; exclude Debt Rate/Yield/Interest/Spread!)
  if (/\b(charger|dispenser|equipment|hardware)\s*capex\b/.test(l)) return { key: "hardwareCapex", priority: 10 };
  if (/\b(civil|make[-\s]?ready|transformer|switchgear|grid\s*interconnect(?:ion)?|construction|site\s*work)\s*capex\b/.test(l)) return { key: "civilGridCapex", priority: 10 };
  if (/\b(soft|permitting|engineering|design|interconnection\s*study)\s*(?:cost\s*)?capex\b|\bsoft\s*(?:&|and)\s*permitting\s*capex\b/.test(l)) return { key: "softPermittingCapex", priority: 10 };
  if (/\b(nevi|utility\s*make[-\s]?ready|federal|state|grant|subsidy|rebate)\s*(?:grants?|offsets?|funding|subsidies|rebates?|reimbursements?)\b|\bnevi\s*(?:&|and)\s*utility\s*grants?\b/.test(l)) return { key: "neviUtilityGrants", priority: 10 };
  if (!/\bper\s*(?:stall|port|charger)\b|\/(?:stall|port|charger)/i.test(l) && /\bnet\s+(?:project\s*|total\s*)?capex\b/.test(l)) return { key: "netProjectCapex", priority: 10 };
  if (!/\bper\s*(?:stall|port|charger)\b|\/(?:stall|port|charger)/i.test(l) && (/\b(gross|total)\s+(?:project\s*|development\s*|initial\s*)?capex\b|\bgross\s*project\s*cost\b/.test(l))) return { key: "grossProjectCapex", priority: 10 };
  if (/\b(?:annual\s*|total\s*|senior\s*|project\s*)?debt\s*service\b|\bp&i\s*debt\s*service\b/.test(l)) return { key: "annualDebtService", priority: 10 };
  if (!/%|\/|\b(rate|spread|coupon|yield|interest|amort\w*|fee|ebitda|pct|percent)\b/.test(l) && /\b(senior\s*(?:secured\s*)?debt|doe\s*lpo\s*loan|project\s*debt|term\s*loan|total\s*debt|senior\s*notes)\b(?!\s*service)/.test(l)) return { key: "seniorDebt", priority: 9 };

  // RT199-03: Active Stalls AFTER Revenue/OpEx/CapEx with tight exclusion so charger/stall revenue or maintenance never collide!
  if (/\b(active|deployed|operational|total)?\s*(?:dcfc\s*|fast[-\s]?charging\s*|ev\s*)?(?:stalls?|charging\s*ports?|dispensers?|chargers?)\b/.test(l) && !/%|\b(capex|cost|expense|o&m|o\s*&\s*m|maintenance|networking|software|opex|operating|rev(?:enue)?|lease|rent|margin|price|rate|tariff|utilization|kwh|mwh|gwh|share|pct|percent)\b/.test(l)) {
    return { key: "activeStalls", priority: 10 };
  }

  return null;
}

function applyEvUnitConversion(key: MetricKey, rawVal: number, label: string, unitHint: string, sheetScale: number, alreadyScaled = false): number {
  const ctx = `${label} ${unitHint}`.toLowerCase();
  if (MONETARY_KEYS.has(key)) {
    if (alreadyScaled) return rawVal;
    const explicitScale = detectUnitScaleFromBanner(ctx);
    if (explicitScale !== 1) return rawVal * explicitScale;
    if (/(?:^|[\s(])(?:us\$|c\$|a\$|nt\$|[$€£¥₹₩])?\s*(?:mm|mn|millions?)(?:$|[\s)/])/i.test(ctx)) return rawVal * 1e6;
    if (/(?:^|[\s(])(?:us\$|c\$|a\$|nt\$|[$€£¥₹₩])?\s*(?:k|'?000s?|thousands?)(?:$|[\s)/])/i.test(ctx)) return rawVal * 1e3;
    return rawVal * sheetScale;
  }
  // RT199-05: Support ¢/kWh / cents/kWh / p/kWh -> currency/kWh
  if (key === "retailTariffPerKwh" || key === "utilityCostPerKwh" || key === "grossMarginPerKwh") {
    if (/(?:¢|\bcents?\b|\bp\/kwh\b)/i.test(ctx) && !/[$€£¥₹₩]/.test(ctx)) return rawVal / 100;
    return rawVal;
  }
  // RT199-05: Support row `$MM`/`$K` AND `($000s)` sheetScale when row has no raw `$` marker!
  if (key === "netCapexPerStall") {
    if (alreadyScaled) return rawVal;
    if (/(?:^|[\s(])(?:us\$|c\$|a\$|nt\$|[$€£¥₹₩])?\s*(?:mm|mn|millions?)(?:$|[\s)/])/i.test(ctx)) return rawVal * 1e6;
    if (/(?:^|[\s(])(?:us\$|c\$|a\$|nt\$|[$€£¥₹₩])?\s*(?:k|'?000s?|thousands?)(?:$|[\s)/])/i.test(ctx)) return rawVal * 1e3;
    if (sheetScale === 1e3 && !/[$€£¥₹₩]\s*\/?\s*(?:stall|port|charger)/i.test(ctx) && Math.abs(rawVal) < 5_000) return rawVal * 1e3;
    return rawVal;
  }
  if (key === "annualKwhDispensed") {
    if (/\bgwh\b/.test(ctx)) return rawVal * 1e6;
    if (/\bmwh\b/.test(ctx)) return rawVal * 1e3;
    if (/\b(mkwh|million\s*kwh)\b/.test(ctx)) return rawVal * 1e6;
    if (/\b(kkwh|000s?\s*kwh|thousand\s*kwh)\b/.test(ctx)) return rawVal * 1e3;
    return rawVal;
  }
  if (key === "nameplateKwPerStall") {
    if (/\bmw\b/.test(ctx) && !/\bkw\b/.test(ctx)) return rawVal * 1e3;
    return rawVal;
  }
  if (key === "siteLeaseTenorYrs" || key === "debtTenorYrs" || key === "fleetContractWaltYrs") {
    if (/\bmonths?\b|\bmos\.?\b/.test(ctx) && !/\byears?\b|\byrs?\b/.test(ctx)) return rawVal / 12;
    return rawVal;
  }
  if (key === "dsraMonths") {
    if (/\byears?\b|\byrs?\b/.test(ctx) && !/\bmonths?\b|\bmos\.?\b/.test(ctx)) return rawVal * 12;
    return rawVal;
  }
  return rawVal;
}

function recordExtracted(
  state: EvExtractedState,
  key: MetricKey,
  value: number,
  ref: EvChargingCellRef,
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

function detectNetworkType(text: string): EvChargingMetrics["networkType"] {
  if (/\b(fleet\s*depot|e-?truck|heavy[-\s]?duty|drayage|depot\s*electrification|zeem|terawatt|wattev)\b/i.test(text)) return "FLEET_DEPOT";
  if (/\b(nevi|23\s*cfr\s*680|corridor\s*grant|highway\s*corridor)\b/i.test(text)) return "NEVI_CORRIDOR";
  if (/\b(oem\s*jv|ionna|gm\s*energy|pilot\s*flying\s*j|automaker)\b/i.test(text)) return "OEM_JV";
  if (/\b(ev\s*(?:dc\s*)?fast[-\s]?charg|dcfc|supercharger|public\s*charging|evgo|fastned|electrify\s*america)\b/i.test(text)) return "PUBLIC_DCFC";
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

function extractFromXlsx(wb: XlsxWorkbookModel, opts: EvChargingAuditOptions): EvExtractedState {
  const state: EvExtractedState = {
    counterparties: [],
    negativeFindings: [],
    warnings: [],
    currency: opts.currency && VALID_CCYS.has(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : "USD",
    currencyExplicit: Boolean(opts.currency && VALID_CCYS.has(opts.currency.toUpperCase())),
    periodLabel: "Current Period",
    formulaErrorCount: 0,
    staleCacheCount: 0,
    formulaErrorRefs: [],
    staleCacheRefs: [],
    evEvidenceScore: 0,
  };

  let fullBannerText = "";

  for (const sheet of wb.sheets) {
    if (UNRELATED_SHEET_RE.test(sheet.name) && !SUMMARY_SHEET_RE.test(sheet.name)) continue;
    const isSummarySheet = SUMMARY_SHEET_RE.test(sheet.name);

    const rowsMap = new Map<number, XlsxCellModel[]>();
    let maxRow = 0;
    for (const cell of sheet.cells.values()) {
      if (cell.row > maxRow) maxRow = cell.row;
      const arr = rowsMap.get(cell.row);
      if (arr) arr.push(cell);
      else rowsMap.set(cell.row, [cell]);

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
        if (NEGATED_EVCH_RE.test(txt)) continue;
        if (EVCH_ANCHOR_RE.test(txt)) state.evEvidenceScore += 3;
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

    let cpHeaderRow = -1;
    let cpCols = { name: -1, rating: -1, stalls: -1, rev: -1, share: -1, revHdr: "" };
    const sortedRows = [...rowsMap.keys()].sort((a, b) => a - b);

    for (const r of sortedRows) {
      const cells = (rowsMap.get(r) ?? []).slice().sort((a, b) => a.col - b.col);
      let nameCol = -1, ratingCol = -1, stallsCol = -1, revCol = -1, shareCol = -1;
      let revHdr = "";
      for (const c of cells) {
        const t = typeof c.cachedValue === "string" ? cleanText(c.cachedValue).toLowerCase() : "";
        if (!t) continue;
        if (/\b(site[-\s]?host|fleet\s*partner|oem|counterparty|partner|host|customer)\b/.test(t) && !/\b(share|%|concentration|mix|lease|rev|revenue)\b/.test(t)) {
          nameCol = c.col;
        } else if (/\b(credit\s*rating|rating|s&p|moody|fitch)\b/.test(t)) {
          ratingCol = c.col;
        } else if (/\b(stalls?|ports?|chargers?|dispensers?)\b/.test(t) && !/\b(capex|cost|rev|kwh)\b/.test(t)) {
          stallsCol = c.col;
        } else if (/\b(annual\s*)?(rev|revenue|billing|contract\s*value)\b/.test(t) && !/\b(share|%|pct)\b/.test(t)) {
          revCol = c.col;
          revHdr = t;
        } else if (/\b(share|%|pct|weight|allocation|mix)\b/.test(t)) {
          shareCol = c.col;
        }
      }
      if (nameCol >= 0 && (ratingCol >= 0 || stallsCol >= 0 || revCol >= 0 || shareCol >= 0)) {
        cpHeaderRow = r;
        cpCols = { name: nameCol, rating: ratingCol, stalls: stallsCol, rev: revCol, share: shareCol, revHdr };
        continue;
      }

      if (cpHeaderRow > 0 && r > cpHeaderRow) {
        const nameCell = cells.find((c) => c.col === cpCols.name);
        const nameTxt = nameCell && typeof nameCell.cachedValue === "string" ? cleanText(nameCell.cachedValue) : "";
        if (!nameTxt || /^(total|subtotal|weighted\s*avg|summary|check|metric|notes?|warnings?)/i.test(nameTxt)) {
          cpHeaderRow = -1;
        } else {
          const ratingCell = cpCols.rating >= 0 ? cells.find((c) => c.col === cpCols.rating) : undefined;
          const stallsCell = cpCols.stalls >= 0 ? cells.find((c) => c.col === cpCols.stalls) : undefined;
          const revCell = cpCols.rev >= 0 ? cells.find((c) => c.col === cpCols.rev) : undefined;
          const shareCell = cpCols.share >= 0 ? cells.find((c) => c.col === cpCols.share) : undefined;

          const ratingTxt = ratingCell && typeof ratingCell.cachedValue === "string" ? cleanText(ratingCell.cachedValue) : undefined;
          const parsedRat = classifyCreditRating(ratingTxt);
          const rawStalls = stallsCell ? getNumericCellValue(stallsCell) : null;
          const rawRev = revCell ? getNumericCellValue(revCell) : null;
          const rawShare = shareCell ? getNumericCellValue(shareCell) : null;

          if (parsedRat.rating || rawStalls !== null || rawRev !== null || rawShare !== null) {
            const refs: EvChargingCellRef[] = [];
            if (nameCell) refs.push({ sheet: sheet.name, address: nameCell.address, label: nameTxt });
            let stallsVal: number | undefined;
            let stallsRef: EvChargingCellRef | undefined;
            if (rawStalls !== null && stallsCell) {
              stallsVal = rawStalls.value;
              stallsRef = { sheet: sheet.name, address: stallsCell.address, label: `${nameTxt} Stalls` };
              refs.push(stallsRef);
              if (stallsVal < 0) state.negativeFindings.push({ label: `${nameTxt} Stalls`, value: stallsVal, ref: stallsRef });
            }
            let revVal: number | undefined;
            let revRef: EvChargingCellRef | undefined;
            if (rawRev !== null && revCell) {
              revVal = applyEvUnitConversion("totalRevenue", rawRev.value, cpCols.revHdr, "", sheetScale, rawRev.alreadyScaled);
              revRef = { sheet: sheet.name, address: revCell.address, label: `${nameTxt} Annual Revenue` };
              refs.push(revRef);
              if (revVal < 0) state.negativeFindings.push({ label: `${nameTxt} Annual Revenue`, value: revVal, ref: revRef });
            }
            let shareVal: number | undefined;
            let shareRef: EvChargingCellRef | undefined;
            if (rawShare !== null && shareCell) {
              shareVal = normalizePctValue(rawShare.value, shareCell.numFmt, rawShare.rawStr);
              shareRef = { sheet: sheet.name, address: shareCell.address, label: `${nameTxt} Share` };
              refs.push(shareRef);
              if (shareVal < 0) state.negativeFindings.push({ label: `${nameTxt} Share (%)`, value: shareVal, ref: shareRef });
            }
            // RT199-09: Prefer richer/summary-sheet counterparty record if duplicated across tabs!
            const normKey = cleanText(nameTxt).toLowerCase();
            const exIdx = state.counterparties.findIndex((ex) => cleanText(ex.counterparty).toLowerCase() === normKey);
            const candidate: EvCounterpartyRow = {
              counterparty: nameTxt,
              counterpartyGroup: normalizeCounterpartyGroup(nameTxt),
              creditRating: parsedRat.rating ?? ratingTxt,
              isInvestmentGrade: parsedRat.isIg,
              stalls: stallsVal,
              annualRevenue: revVal,
              sharePct: shareVal,
              refs,
              stallsRef,
              revenueRef: revRef,
              shareRef,
            };
            if (exIdx < 0) {
              state.counterparties.push(candidate);
            } else {
              const ex = state.counterparties[exIdx]!;
              const candRichness = (candidate.creditRating ? 1 : 0) + (candidate.annualRevenue !== undefined ? 1 : 0) + (candidate.sharePct !== undefined ? 1 : 0) + (isSummarySheet ? 1 : 0);
              const exRichness = (ex.creditRating ? 1 : 0) + (ex.annualRevenue !== undefined ? 1 : 0) + (ex.sharePct !== undefined ? 1 : 0);
              if (candRichness > exRichness) state.counterparties[exIdx] = candidate;
            }
            continue;
          } else {
            cpHeaderRow = -1;
          }
        }
      }

      for (let i = 0; i < cells.length; i++) {
        const labelCell = cells[i]!;
        if (typeof labelCell.cachedValue !== "string") continue;
        const labelTxt = cleanText(labelCell.cachedValue);
        if (!labelTxt || NEGATED_EVCH_RE.test(labelTxt)) continue;
        if (EVCH_ANCHOR_RE.test(labelTxt)) state.evEvidenceScore += 2;

        const cls = classifyMetricLabel(labelTxt);
        if (!cls) continue;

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

        let finalVal = numParsed.value;
        if (PCT_KEYS.has(cls.key)) {
          finalVal = normalizePctValue(numParsed.value, valueCell.numFmt, numParsed.rawStr);
        } else {
          finalVal = applyEvUnitConversion(cls.key, numParsed.value, labelTxt, unitHint, sheetScale, numParsed.alreadyScaled);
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

  state.networkType = detectNetworkType(fullBannerText + " " + wb.sheets.map((s) => s.name).join(" "));
  return state;
}

function extractFromPdf(pdf: PdfExtractionResult, opts: EvChargingAuditOptions): EvExtractedState {
  const state: EvExtractedState = {
    counterparties: [],
    negativeFindings: [],
    warnings: [],
    currency: opts.currency && VALID_CCYS.has(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : "USD",
    currencyExplicit: Boolean(opts.currency && VALID_CCYS.has(opts.currency.toUpperCase())),
    periodLabel: "Current Period",
    formulaErrorCount: 0,
    staleCacheCount: 0,
    formulaErrorRefs: [],
    staleCacheRefs: [],
    evEvidenceScore: 0,
  };

  let allText = `${pdf.fileName} `;

  for (let tIdx = 0; tIdx < pdf.tables.length; tIdx++) {
    const tbl = pdf.tables[tIdx]!;
    const hdrText = `${tbl.title || ""} ${tbl.bannerText || ""} ${tbl.headers.join(" ")}`;
    allText += " " + hdrText;
    if (!NEGATED_EVCH_RE.test(hdrText) && EVCH_ANCHOR_RE.test(hdrText)) {
      state.evEvidenceScore += 3;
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
    const headersLower = tbl.headers.map((h) => cleanText(h).toLowerCase());
    const allRowCells = tbl.rows.flatMap((rw) => rw.cells);
    const maxCellCol = allRowCells.reduce((mx, c) => (c.colIndex > mx ? c.colIndex : mx), -1);
    const hasZeroCol = allRowCells.some((c) => c.colIndex === 0);
    const tblUsesOneBased = !hasZeroCol && headersLower.length > 0 && maxCellCol >= headersLower.length;
    const normCol = (idx: number) => (tblUsesOneBased ? idx - 1 : idx);

    let ratingCol = -1, stallsCol = -1, revCol = -1, shareCol = -1;
    let revHdr = "";
    let isCpTable = false;
    for (let hi = 0; hi < headersLower.length; hi++) {
      const h = headersLower[hi]!;
      if (/\b(site[-\s]?host|fleet\s*partner|oem|counterparty|partner|host|customer)\b/.test(h) && !/\b(share|%|mix)\b/.test(h)) isCpTable = true;
      else if (/\b(credit\s*rating|rating)\b/.test(h)) ratingCol = hi;
      else if (/\b(stalls?|ports?|chargers?)\b/.test(h) && !/\b(capex|rev|kwh)\b/.test(h)) stallsCol = hi;
      else if (/\b(annual\s*)?(rev|revenue|billing)\b/.test(h) && !/\b(share|%)\b/.test(h)) { revCol = hi; revHdr = h; }
      else if (/\b(share|%|pct|mix)\b/.test(h)) shareCol = hi;
    }

    if (isCpTable && (ratingCol >= 0 || stallsCol >= 0 || revCol >= 0 || shareCol >= 0)) {
      for (const row of tbl.rows) {
        const nameTxt = cleanText(row.label);
        if (!nameTxt || row.isTotal || /^(total|subtotal|summary|weighted\s*avg)/i.test(nameTxt)) continue;
        let ratingTxt: string | undefined;
        let stallsVal: number | undefined;
        let revVal: number | undefined;
        let shVal: number | undefined;
        let stallsRef: EvChargingCellRef | undefined;
        let revRef: EvChargingCellRef | undefined;
        let shRef: EvChargingCellRef | undefined;
        const refs: EvChargingCellRef[] = [
          { sheet: `PDF p.${tbl.page}`, address: `T${tIdx + 1}R${row.rowIndex + 1}`, label: nameTxt },
        ];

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
          const cellRef: EvChargingCellRef = {
            sheet: `PDF p.${tbl.page}`,
            address: `T${tIdx + 1}R${row.rowIndex + 1}C${ci + 1}`,
            label: `${cleanName} ${colHdr || "value"}`,
          };
          if ((ci === ratingCol || /\brating\b/.test(colHdr)) && cell.rawText) {
            ratingTxt = cleanText(cell.rawText);
            continue;
          }
          if (!cell.parsed) continue;
          const numVal = Number(cell.parsed.valueMicro) / 1_000_000;
          const isStallsHdr = /\b(stalls?|ports?|chargers?)\b/.test(colHdr) && !/\b(capex|rev)\b/.test(colHdr);
          const isRevHdr = /\b(rev|revenue|billing)\b/.test(colHdr) && !/\b(share|%)\b/.test(colHdr);
          const isShHdr = /\b(share|%|pct|mix)\b/.test(colHdr) || cell.parsed.isPercent;
          if (isStallsHdr || (!isRevHdr && !isShHdr && ci === stallsCol)) {
            stallsVal = numVal;
            stallsRef = cellRef;
            refs.push(cellRef);
            if (stallsVal < 0) state.negativeFindings.push({ label: `${cleanName} Stalls`, value: stallsVal, ref: cellRef });
          } else if (isRevHdr || (!isShHdr && ci === revCol)) {
            revVal = applyEvUnitConversion("totalRevenue", numVal, revHdr || colHdr, cell.rawText, bannerScaleNum, cell.parsed.scaleMultiplier > 1n);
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
        const normKey = cleanText(cleanName).toLowerCase();
        if (!state.counterparties.some((ex) => cleanText(ex.counterparty).toLowerCase() === normKey)) {
          state.counterparties.push({
            counterparty: cleanName,
            counterpartyGroup: normalizeCounterpartyGroup(cleanName),
            creditRating: parsedRat.rating ?? ratingTxt,
            isInvestmentGrade: parsedRat.isIg,
            stalls: stallsVal,
            annualRevenue: revVal,
            sharePct: shVal,
            refs,
            stallsRef,
            revenueRef: revRef,
            shareRef: shRef,
          });
        }
      }
      continue;
    }

    for (const row of tbl.rows) {
      const lbl = cleanText(row.label);
      if (!lbl || NEGATED_EVCH_RE.test(lbl)) continue;
      allText += " " + lbl;
      if (EVCH_ANCHOR_RE.test(lbl)) state.evEvidenceScore += 2;
      const cls = classifyMetricLabel(lbl);
      if (!cls || row.cells.length === 0) continue;
      const cell = row.cells.find((c) => c.parsed);
      if (!cell || !cell.parsed) continue;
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
        finalVal = applyEvUnitConversion(cls.key, numVal, lbl, `${cell.colHeader} ${cell.rawText}`, bannerScaleNum, cell.parsed.scaleMultiplier > 1n);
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

  for (let ni = 0; ni < pdf.narrativeClaims.length; ni++) {
    const nc = pdf.narrativeClaims[ni]!;
    const snippet = cleanText(`${nc.label} ${nc.contextSnippet} ${nc.rawText}`);
    allText += " " + snippet;
    if (NEGATED_EVCH_RE.test(snippet)) continue;
    if (EVCH_ANCHOR_RE.test(snippet)) state.evEvidenceScore += 2;
    if (!state.currencyExplicit) {
      const det = detectCurrencyFromText(nc.parsed?.currency || snippet);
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
      finalVal = applyEvUnitConversion(cls.key, numVal, nc.label, nc.rawText, 1, nc.parsed.scaleMultiplier > 1n);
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

  state.networkType = detectNetworkType(allText);
  return state;
}

function fmtMoney(v: number, ccy: string): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const isZeroDec = ccy === "JPY" || ccy === "KRW";
  if (Math.abs(v) >= 1e9) return `${sym}${(v / 1e9).toFixed(2)}B`;
  if (Math.abs(v) >= 1e6) return `${sym}${(v / 1e6).toFixed(2)}M`;
  if (Math.abs(v) >= 1e3) return `${sym}${v.toLocaleString("en-US", { maximumFractionDigits: 0 })}`;
  return `${sym}${isZeroDec ? Math.round(v).toLocaleString("en-US") : v.toFixed(2)}`;
}

function evaluateEvCharging(
  state: EvExtractedState,
  sourceName: string,
  sourceType: "xlsx" | "pdf",
  opts: EvChargingAuditOptions,
): EvChargingAuditReport {
  const minUptime = opts.minUptimePct ?? 97.0;
  const failUptime = Math.min(opts.failUptimePct ?? 90.0, minUptime);
  const minUtil = opts.minUtilizationPct ?? 18.0;
  const failUtil = Math.min(opts.failUtilizationPct ?? 10.0, minUtil);
  const minGmPct = opts.minGrossMarginPct ?? 38.0;
  const failGmPct = Math.min(opts.failGrossMarginPct ?? 22.0, minGmPct);
  const minEbitdaMargin = opts.minEbitdaMarginPct ?? 25.0;
  const failEbitdaMargin = Math.min(opts.failEbitdaMarginPct ?? 12.0, minEbitdaMargin);
  const maxCapexStall = opts.maxNetCapexPerStall ?? 150_000;
  const failCapexStall = Math.max(opts.failNetCapexPerStall ?? 225_000, maxCapexStall);
  const maxLtc = opts.maxLtcPct ?? 65.0;
  const failLtc = Math.max(opts.failLtcPct ?? 75.0, maxLtc);
  const minDscr = opts.minDscr ?? 1.40;
  const failDscr = Math.min(opts.failDscr ?? 1.15, minDscr);
  const minLlcr = opts.minLlcr ?? 1.50;
  const failLlcr = Math.min(opts.failLlcr ?? 1.20, minLlcr);
  const minDsraMonths = opts.minDsraMonths ?? 6.0;
  const failDsraMonths = Math.min(opts.failDsraMonths ?? 3.0, minDsraMonths);
  const minLeaseBuf = opts.minLeaseBufferYrs ?? 3.0;
  const minFleetWalt = opts.minFleetWaltYrs ?? 7.0;
  const failFleetWalt = Math.min(opts.failFleetWaltYrs ?? 3.0, minFleetWalt);
  const minContracted = opts.minContractedSharePct ?? 35.0;
  const failContracted = Math.min(opts.failContractedSharePct ?? 15.0, minContracted);
  const minIg = opts.minIgSharePct ?? 65.0;
  const failIg = Math.min(opts.failIgSharePct ?? 40.0, minIg);
  const maxCp = opts.maxCounterpartySharePct ?? 35.0;
  const failCp = Math.max(opts.failCounterpartySharePct ?? 55.0, maxCp);
  const materiality = Math.max(0, opts.materiality ?? 1.0);
  const ccy = state.currency;

  const checks: EvChargingCheck[] = [];
  const warnings = [...state.warnings];
  const v = (k: MetricKey) => state[k]?.value;
  const refOf = (...ks: MetricKey[]): EvChargingCellRef[] =>
    ks.map((k) => state[k]?.ref).filter((r): r is EvChargingCellRef => Boolean(r));

  const totalRevVal = v("totalRevenue");
  const grossMarginPerKwhVal =
    v("grossMarginPerKwh") ??
    (v("retailTariffPerKwh") !== undefined && v("utilityCostPerKwh") !== undefined
      ? v("retailTariffPerKwh")! - v("utilityCostPerKwh")!
      : undefined);
  const gmPctVal =
    v("chargingGrossMarginPct") ??
    (grossMarginPerKwhVal !== undefined && v("retailTariffPerKwh") !== undefined && v("retailTariffPerKwh")! > 0
      ? (grossMarginPerKwhVal / v("retailTariffPerKwh")!) * 100
      : totalRevVal !== undefined && v("utilityPowerDemandCost") !== undefined && totalRevVal > 0
        ? ((totalRevVal - v("utilityPowerDemandCost")!) / totalRevVal) * 100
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

  const netCapexVal =
    v("netProjectCapex") ??
    (v("grossProjectCapex") !== undefined
      ? v("grossProjectCapex")! - (v("neviUtilityGrants") ?? 0)
      : undefined);

  const netCapexPerStallVal =
    v("netCapexPerStall") ??
    (netCapexVal !== undefined && v("activeStalls") !== undefined && v("activeStalls")! > 0
      ? netCapexVal / v("activeStalls")!
      : undefined);

  const ltcVal =
    v("ltcPct") ??
    (v("seniorDebt") !== undefined && netCapexVal !== undefined && netCapexVal > 0
      ? (v("seniorDebt")! / netCapexVal) * 100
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

  const contractedShareVal =
    v("contractedFleetSharePct") ??
    (v("fleetSubscriptionRevenue") !== undefined && totalRevVal !== undefined && totalRevVal > 0
      ? (v("fleetSubscriptionRevenue")! / totalRevVal) * 100
      : undefined);

  // Counterparty table aggregation
  let igShareVal = v("igCounterpartySharePct");
  let maxCpShareVal = v("maxCounterpartySharePct");
  let maxCpName: string | undefined;

  if (state.counterparties.length > 0) {
    const hasExplicitShares = state.counterparties.some((c) => c.sharePct !== undefined && c.sharePct > 0);
    const totRev = state.counterparties.reduce((a, c) => a + (c.annualRevenue && c.annualRevenue > 0 ? c.annualRevenue : 0), 0);
    const totStalls = state.counterparties.reduce((a, c) => a + (c.stalls && c.stalls > 0 ? c.stalls : 0), 0);

    for (const c of state.counterparties) {
      if (c.sharePct === undefined) {
        if (totRev > 0 && c.annualRevenue !== undefined && c.annualRevenue >= 0) c.sharePct = (c.annualRevenue / totRev) * 100;
        else if (totStalls > 0 && c.stalls !== undefined && c.stalls >= 0) c.sharePct = (c.stalls / totStalls) * 100;
      }
    }

    const totalShare = state.counterparties.reduce((a, c) => a + (c.sharePct && c.sharePct > 0 ? c.sharePct : 0), 0);
    if (hasExplicitShares && Math.abs(totalShare - 100) > 2.5) {
      warnings.push(`Counterparty schedule shares sum to ${totalShare.toFixed(1)}% (expected ~100.0%).`);
    }

    const groupTotals = new Map<string, { share: number; display: string }>();
    let igSum = 0;
    let ratedOrNr = 0;
    for (const c of state.counterparties) {
      const sh = c.sharePct ?? 0;
      const g = groupTotals.get(c.counterpartyGroup);
      if (g) g.share += sh;
      else groupTotals.set(c.counterpartyGroup, { share: sh, display: c.counterparty });
      if (c.isInvestmentGrade === true) { igSum += sh; ratedOrNr += sh; }
      else if (c.isInvestmentGrade === false || c.creditRating === "NR") { ratedOrNr += sh; }
    }
    if (igShareVal === undefined && totalShare > 0 && ratedOrNr > 0) {
      igShareVal = (igSum / totalShare) * 100;
    }
    let topShare = -1;
    let topDisplay = "";
    for (const g of groupTotals.values()) {
      if (g.share > topShare) { topShare = g.share; topDisplay = g.display; }
    }
    if (topShare >= 0) {
      if (maxCpShareVal === undefined || topShare > maxCpShareVal) maxCpShareVal = topShare;
      maxCpName = topDisplay;
    }
  }

  const coreMetricCount = [
    v("activeStalls"), v("utilizationPct"), v("kwhPerStallDay"), v("annualKwhDispensed"),
    v("networkUptimePct"), v("retailTariffPerKwh"), gmPctVal, totalRevVal,
    v("totalOpex"), ebitdaVal, cfadsVal, v("grossProjectCapex"), netCapexVal,
    v("seniorDebt"), dscrVal, v("llcr"), dsraMonthsVal, v("siteLeaseTenorYrs"), v("fleetContractWaltYrs"),
  ].filter((x) => x !== undefined).length;

  const isInsufficient = coreMetricCount < 3 || (state.evEvidenceScore === 0 && coreMetricCount < 6);

  // 1. EVCH-01: DCFC Fleet Physics, Nameplate Ceiling, Throughput & NEVI Uptime (23 CFR §680.116)
  if (
    v("networkUptimePct") !== undefined ||
    v("utilizationPct") !== undefined ||
    (v("activeStalls") !== undefined && v("kwhPerStallDay") !== undefined && v("annualKwhDispensed") !== undefined) ||
    (v("nameplateKwPerStall") !== undefined && v("kwhPerStallDay") !== undefined)
  ) {
    const uptime = v("networkUptimePct");
    const util = v("utilizationPct");
    let status: EvChargingCheckStatus = "PASS";
    const notes: string[] = [];

    if (uptime !== undefined) {
      notes.push(`NEVI Uptime ${uptime.toFixed(1)}%`);
      if (uptime > 100 || uptime < failUptime) status = "FAIL";
      else if (uptime < minUptime && status === "PASS") status = "WATCH";
    }
    if (util !== undefined) {
      notes.push(`Utilization ${util.toFixed(1)}%`);
      if (util > 100 || util < failUtil) status = "FAIL";
      else if (util < minUtil && status === "PASS") status = "WATCH";
    }
    // RT199-06: Hard nameplate 24-hour physics ceiling & utilization-implied power ceiling!
    if (v("nameplateKwPerStall") !== undefined && v("kwhPerStallDay") !== undefined) {
      const maxDailyKwh = v("nameplateKwPerStall")! * 24;
      if (v("kwhPerStallDay")! > maxDailyKwh * 1.001) {
        status = "FAIL";
        notes.push(`kWh/Stall/Day (${v("kwhPerStallDay")!.toFixed(0)}) exceeds 24h Nameplate Ceiling (${maxDailyKwh.toFixed(0)} kWh)`);
      } else if (util !== undefined && util > 0 && v("kwhPerStallDay")! > maxDailyKwh * (util / 100) * 1.05) {
        status = "FAIL";
        notes.push(`kWh/Stall/Day (${v("kwhPerStallDay")!.toFixed(0)}) exceeds Nameplate×Util Ceiling (${(maxDailyKwh * (util / 100)).toFixed(0)} kWh)`);
      }
    }
    if (v("activeStalls") !== undefined && v("kwhPerStallDay") !== undefined && v("annualKwhDispensed") !== undefined) {
      const calcKwh = v("activeStalls")! * v("kwhPerStallDay")! * 365;
      const repKwh = v("annualKwhDispensed")!;
      const relErr = repKwh > 0 ? Math.abs(calcKwh - repKwh) / repKwh : Math.abs(calcKwh - repKwh);
      if (relErr > 0.025) {
        status = "FAIL";
        notes.push(`Stalls×kWh/day×365 (${(calcKwh / 1e6).toFixed(2)}M kWh) != Annual kWh (${(repKwh / 1e6).toFixed(2)}M kWh)`);
      } else {
        notes.push(`Throughput ${(repKwh / 1e6).toFixed(2)}M kWh/yr tied`);
      }
    }
    checks.push({
      id: "EVCH-01",
      category: "DCFC Physics & NEVI Uptime",
      title: "DCFC Stall Throughput Cross-Check, Utilization & Statutory NEVI Uptime",
      status,
      expected: `NEVI Uptime >= ${minUptime.toFixed(1)}%, Util >= ${minUtil.toFixed(1)}%, Exact Throughput & Nameplate Physics`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `DC fast-charging network uptime (23 CFR §680.116), stall utilization, and annual kWh throughput meet institutional standards (${notes.join("; ")}).`
          : `NEVI uptime breach, sub-threshold stall utilization, or throughput/nameplate physics mismatch (${notes.join("; ")}).`,
      refs: refOf("activeStalls", "nameplateKwPerStall", "kwhPerStallDay", "annualKwhDispensed", "utilizationPct", "networkUptimePct"),
    });
  }

  // 2. EVCH-02: Charging Revenue Stack Tie + RT199-07 Volume × Tariff/Utility Cost Cross-Check
  const revComps = [
    { label: "Charging Sessions", val: v("chargingSessionRevenue") },
    { label: "Fleet/OEM Subscriptions", val: v("fleetSubscriptionRevenue") },
    { label: "LCFS/RIN/Incentives", val: v("creditIncentiveRevenue") },
    { label: "Site-Host/Media", val: v("siteHostMediaRevenue") },
  ].filter((x) => x.val !== undefined);

  if (totalRevVal !== undefined && revComps.length > 0) {
    const sumRev = revComps.reduce((a, b) => a + b.val!, 0);
    const diff = sumRev - totalRevVal;
    const singleExceeds = revComps.some((c) => c.val! - totalRevVal > materiality);
    let status: EvChargingCheckStatus = "PASS";
    let detail = "";
    if (singleExceeds) {
      status = "FAIL";
      detail = `Single revenue component exceeds Total Charging Revenue (${fmtMoney(totalRevVal, ccy)}).`;
    } else if (revComps.length >= 2) {
      if (Math.abs(diff) > materiality) {
        status = "FAIL";
        detail = `Sum of charging revenue streams (${fmtMoney(sumRev, ccy)}) differs from Total Revenue (${fmtMoney(totalRevVal, ccy)}) by ${fmtMoney(diff, ccy)}.`;
      } else {
        detail = `Charging revenue stack ties cleanly (${revComps.map((c) => `${c.label} ${fmtMoney(c.val!, ccy)}`).join(" + ")} = ${fmtMoney(totalRevVal, ccy)}).`;
      }
    } else {
      detail = `Reported component ${revComps[0]!.label} (${fmtMoney(revComps[0]!.val!, ccy)}) is bounded within Total Revenue (${fmtMoney(totalRevVal, ccy)}).`;
    }
    // RT199-07: Cross-check annualKwhDispensed × retailTariffPerKwh against charging energy revenue (session or session+fleet) & utilityCostPerKwh against utilityPowerDemandCost!
    if (v("annualKwhDispensed") !== undefined && v("retailTariffPerKwh") !== undefined && v("chargingSessionRevenue") !== undefined) {
      const impliedRev = v("annualKwhDispensed")! * v("retailTariffPerKwh")!;
      const sessRev = v("chargingSessionRevenue")!;
      const combinedEnergyRev = sessRev + (v("fleetSubscriptionRevenue") ?? 0);
      const errSess = Math.abs(impliedRev - sessRev);
      const errComb = Math.abs(impliedRev - combinedEnergyRev);
      const bestErr = Math.min(errSess, errComb);
      const refRev = errComb < errSess ? combinedEnergyRev : sessRev;
      if (refRev > 0 && bestErr > Math.max(materiality, 0.05 * refRev)) {
        status = "FAIL";
        detail += ` Implied kWh×Tariff (${fmtMoney(impliedRev, ccy)}) diverges from energy revenue (${fmtMoney(refRev, ccy)}).`;
      }
    }
    if (v("annualKwhDispensed") !== undefined && v("utilityCostPerKwh") !== undefined && v("utilityPowerDemandCost") !== undefined) {
      const impliedCost = v("annualKwhDispensed")! * v("utilityCostPerKwh")!;
      const repCost = v("utilityPowerDemandCost")!;
      if (repCost > 0 && Math.abs(impliedCost - repCost) > Math.max(materiality, 0.05 * repCost)) {
        status = "FAIL";
        detail += ` Implied kWh×UtilityCost (${fmtMoney(impliedCost, ccy)}) diverges from Utility Power Cost (${fmtMoney(repCost, ccy)}).`;
      }
    }
    checks.push({
      id: "EVCH-02",
      category: "Tariff Spread & Revenue",
      title: "EV Charging Network Revenue Stack Reconciliation",
      status,
      expected: fmtMoney(totalRevVal, ccy),
      actual: fmtMoney(sumRev, ccy),
      detail,
      refs: refOf("chargingSessionRevenue", "fleetSubscriptionRevenue", "creditIncentiveRevenue", "siteHostMediaRevenue", "totalRevenue", "annualKwhDispensed", "retailTariffPerKwh"),
    });
  }

  // 3. EVCH-02B: Retail Tariff vs Demand-Charge Spread & Charging Gross Margin (RT199-07: accept tariff OR total-rev GM, fail > 100.5%!)
  if (gmPctVal !== undefined || grossMarginPerKwhVal !== undefined) {
    let status: EvChargingCheckStatus = "PASS";
    const notes: string[] = [];
    if (v("retailTariffPerKwh") !== undefined && v("utilityCostPerKwh") !== undefined && v("grossMarginPerKwh") !== undefined) {
      const calcSpread = v("retailTariffPerKwh")! - v("utilityCostPerKwh")!;
      if (Math.abs(calcSpread - v("grossMarginPerKwh")!) > 0.005) {
        status = "FAIL";
        notes.push(`Tariff − Utility (${calcSpread.toFixed(3)}/kWh) != Reported Margin (${v("grossMarginPerKwh")!.toFixed(3)}/kWh)`);
      }
    }
    if (grossMarginPerKwhVal !== undefined) {
      notes.push(`Spread ${fmtMoney(grossMarginPerKwhVal, ccy)}/kWh`);
      if (grossMarginPerKwhVal <= 0) status = "FAIL";
    }
    if (gmPctVal !== undefined) {
      notes.push(`Charging Gross Margin ${gmPctVal.toFixed(1)}%`);
      if (v("chargingGrossMarginPct") !== undefined) {
        const repGm = v("chargingGrossMarginPct")!;
        const tariffGm =
          v("retailTariffPerKwh") !== undefined && v("utilityCostPerKwh") !== undefined && v("retailTariffPerKwh")! > 0
            ? ((v("retailTariffPerKwh")! - v("utilityCostPerKwh")!) / v("retailTariffPerKwh")!) * 100
            : undefined;
        const totRevGm =
          totalRevVal !== undefined && v("utilityPowerDemandCost") !== undefined && totalRevVal > 0
            ? ((totalRevVal - v("utilityPowerDemandCost")!) / totalRevVal) * 100
            : undefined;
        const matchesTariff = tariffGm !== undefined && Math.abs(tariffGm - repGm) <= 0.5;
        const matchesTotRev = totRevGm !== undefined && Math.abs(totRevGm - repGm) <= 0.5;
        if ((tariffGm !== undefined || totRevGm !== undefined) && !matchesTariff && !matchesTotRev) {
          status = "FAIL";
          const refLabel = tariffGm !== undefined ? `Tariff Spread ${tariffGm.toFixed(1)}%` : `Total-Rev GM ${totRevGm!.toFixed(1)}%`;
          notes.push(`Reported GM ${repGm.toFixed(1)}% vs ${refLabel}`);
        }
      }
      if (gmPctVal > 100.5 || gmPctVal < failGmPct) status = "FAIL";
      else if (gmPctVal < minGmPct && status === "PASS") status = "WATCH";
    }
    checks.push({
      id: "EVCH-02B",
      category: "Tariff Spread & Revenue",
      title: "Retail Tariff vs Utility Demand-Charge Spread & Charging Gross Margin",
      status,
      expected: `Charging Gross Margin >= ${minGmPct.toFixed(1)}% & Positive $/kWh Spread`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Retail tariff-to-utility spread absorbs peak demand charges with healthy unit economics (${notes.join("; ")}).`
          : `Demand-charge compression or unit-margin tie break threatens DCFC site economics (${notes.join("; ")}).`,
      refs: refOf("retailTariffPerKwh", "utilityCostPerKwh", "grossMarginPerKwh", "chargingGrossMarginPct", "utilityPowerDemandCost"),
    });
  }

  // 4. EVCH-03: OpEx Tie, EBITDA Margin & CFADS Bridge
  const opexComps = [
    { label: "Utility Power & Demand", val: v("utilityPowerDemandCost") },
    { label: "Site Lease", val: v("siteLeaseExpense") },
    { label: "Charger O&M", val: v("chargerOmExpense") },
    { label: "G&A", val: v("gaExpense") },
  ].filter((x) => x.val !== undefined);

  if (v("totalOpex") !== undefined || ebitdaVal !== undefined || cfadsVal !== undefined) {
    let status: EvChargingCheckStatus = "PASS";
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
      if (v("ebitdaMarginPct") !== undefined && ebitdaVal !== undefined && totalRevVal !== undefined && totalRevVal > 0) {
        const calcM = (ebitdaVal / totalRevVal) * 100;
        if (Math.abs(calcM - v("ebitdaMarginPct")!) > 0.5) {
          status = "FAIL";
          notes.push(`Reported EBITDA Margin ${v("ebitdaMarginPct")!.toFixed(1)}% vs EBITDA/Rev ${calcM.toFixed(1)}%`);
        }
      }
      if (ebitdaMarginVal > 100.5 || ebitdaMarginVal < failEbitdaMargin) status = "FAIL";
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
      id: "EVCH-03",
      category: "Operating Margin & CFADS",
      title: "Power/Lease/O&M OpEx Tie, EBITDA Margin & CFADS Bridge",
      status,
      expected: `EBITDA Margin >= ${minEbitdaMargin.toFixed(1)}%, Exact CFADS Tie`,
      actual: notes.join(" · ") || (ebitdaVal !== undefined ? fmtMoney(ebitdaVal, ccy) : "—"),
      detail:
        status === "PASS"
          ? `Operating expense stack, EBITDA margin, and CFADS bridge reconcile cleanly (${notes.join("; ")}).`
          : `Operating reconciliation break or sub-threshold EBITDA margin (${notes.join("; ")}).`,
      refs: refOf("utilityPowerDemandCost", "siteLeaseExpense", "chargerOmExpense", "gaExpense", "totalOpex", "ebitda", "ebitdaMarginPct", "maintenanceCapex", "cashTaxes", "cfads"),
    });
  }

  // 5. EVCH-04: Gross CapEx - NEVI Grants = Net CapEx, CapEx/Stall & LTC
  const capexComps = [
    { label: "Hardware", val: v("hardwareCapex") },
    { label: "Civil/Grid Make-Ready", val: v("civilGridCapex") },
    { label: "Soft/Permitting", val: v("softPermittingCapex") },
  ].filter((x) => x.val !== undefined);

  if (v("grossProjectCapex") !== undefined || netCapexVal !== undefined || ltcVal !== undefined) {
    let status: EvChargingCheckStatus = "PASS";
    const notes: string[] = [];
    const grossC = v("grossProjectCapex");
    const grants = v("neviUtilityGrants");

    if (grossC !== undefined && capexComps.length > 0) {
      const sumC = capexComps.reduce((a, b) => a + b.val!, 0);
      if (capexComps.some((c) => c.val! - grossC > materiality)) {
        status = "FAIL";
        notes.push(`Single CapEx line exceeds Gross CapEx (${fmtMoney(grossC, ccy)})`);
      } else if (capexComps.length >= 2 && Math.abs(sumC - grossC) > materiality) {
        status = "FAIL";
        notes.push(`CapEx sum ${fmtMoney(sumC, ccy)} vs Gross CapEx ${fmtMoney(grossC, ccy)}`);
      }
    }
    // RT199-08: Guard negative derived Net CapEx, grants > Gross CapEx, Net > Gross CapEx, and reported vs derived Net CapEx/Stall!
    if (grossC !== undefined && grants !== undefined && grants - grossC > materiality) {
      status = "FAIL";
      notes.push(`NEVI/Utility Grants (${fmtMoney(grants, ccy)}) exceed Gross CapEx (${fmtMoney(grossC, ccy)})`);
    }
    if (grossC !== undefined && v("netProjectCapex") !== undefined && v("netProjectCapex")! - grossC > materiality) {
      status = "FAIL";
      notes.push(`Net CapEx (${fmtMoney(v("netProjectCapex")!, ccy)}) exceeds Gross CapEx (${fmtMoney(grossC, ccy)})`);
    }
    if (netCapexVal !== undefined && netCapexVal < 0) {
      status = "FAIL";
      notes.push(`Derived Net CapEx is negative (${fmtMoney(netCapexVal, ccy)})`);
    }
    if (grossC !== undefined && grants !== undefined && v("netProjectCapex") !== undefined) {
      const calcNet = grossC - grants;
      if (Math.abs(calcNet - v("netProjectCapex")!) > materiality) {
        status = "FAIL";
        notes.push(`Gross CapEx - Grants (${fmtMoney(calcNet, ccy)}) != Net CapEx (${fmtMoney(v("netProjectCapex")!, ccy)})`);
      } else {
        notes.push(`Net CapEx ${fmtMoney(v("netProjectCapex")!, ccy)} (NEVI/Grants ${fmtMoney(grants, ccy)}) tied`);
      }
    }
    if (netCapexPerStallVal !== undefined) {
      notes.push(`Net CapEx/Stall ${fmtMoney(netCapexPerStallVal, ccy)}`);
      if (v("netCapexPerStall") !== undefined && netCapexVal !== undefined && v("activeStalls") !== undefined && v("activeStalls")! > 0) {
        const calcPerStall = netCapexVal / v("activeStalls")!;
        if (Math.abs(calcPerStall - v("netCapexPerStall")!) > Math.max(materiality, 0.025 * Math.abs(calcPerStall))) {
          status = "FAIL";
          notes.push(`Reported CapEx/Stall ${fmtMoney(v("netCapexPerStall")!, ccy)} vs NetCapEx/Stalls ${fmtMoney(calcPerStall, ccy)}`);
        }
      }
      const enforceUsdBench = ccy === "USD" || opts.maxNetCapexPerStall !== undefined;
      if (enforceUsdBench) {
        if (netCapexPerStallVal < 0 || netCapexPerStallVal > failCapexStall) status = "FAIL";
        else if (netCapexPerStallVal > maxCapexStall && status === "PASS") status = "WATCH";
      }
    }
    if (ltcVal !== undefined) {
      notes.push(`LTC ${ltcVal.toFixed(1)}%`);
      if (v("seniorDebt") !== undefined && netCapexVal !== undefined && netCapexVal > 0 && v("ltcPct") !== undefined) {
        const calcLtc = (v("seniorDebt")! / netCapexVal) * 100;
        if (Math.abs(calcLtc - v("ltcPct")!) > 0.5) {
          status = "FAIL";
          notes.push(`Reported LTC ${v("ltcPct")!.toFixed(1)}% vs Debt/NetCapEx ${calcLtc.toFixed(1)}%`);
        }
      }
      if (ltcVal > failLtc || ltcVal > 100) status = "FAIL";
      else if (ltcVal > maxLtc && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "EVCH-04",
      category: "CapEx, NEVI Grants & Leverage",
      title: "Gross-to-Net CapEx (NEVI Grant Offset), CapEx/Stall & Loan-to-Cost (LTC)",
      status,
      expected: `Net CapEx Tie, <= ${fmtMoney(maxCapexStall, ccy)}/stall & LTC <= ${maxLtc.toFixed(1)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Hardware/civil CapEx stack, NEVI grant offset, per-stall cost, and LTC satisfy project-finance guidelines (${notes.join("; ")}).`
          : `CapEx/grant tie break, elevated cost per stall, or LTC breach (${notes.join("; ")}).`,
      refs: refOf("hardwareCapex", "civilGridCapex", "softPermittingCapex", "grossProjectCapex", "neviUtilityGrants", "netProjectCapex", "netCapexPerStall", "seniorDebt", "ltcPct"),
    });
  }

  // 6. EVCH-05: Project DSCR, LLCR & DSRA Runway
  if (dscrVal !== undefined || v("llcr") !== undefined || dsraMonthsVal !== undefined) {
    let status: EvChargingCheckStatus = "PASS";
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
      id: "EVCH-05",
      category: "Debt Service Coverage",
      title: "Project DSCR, LLCR & Debt Service Reserve Runway",
      status,
      expected: `DSCR >= ${minDscr.toFixed(2)}x, LLCR >= ${minLlcr.toFixed(2)}x, DSRA >= ${minDsraMonths.toFixed(0)} mos`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Debt service coverage and DSRA liquidity satisfy institutional EV infrastructure covenants (${notes.join("; ")}).`
          : `Debt service coverage or DSRA liquidity breaches project-finance covenants (${notes.join("; ")}).`,
      refs: refOf("cfads", "annualDebtService", "dscr", "llcr", "dsraBalance", "dsraMonths"),
    });
  }

  // 7. EVCH-06: Site-Host Lease Tail Risk, Fleet WALT & Contracted Revenue Share
  if (v("siteLeaseTenorYrs") !== undefined || v("fleetContractWaltYrs") !== undefined || contractedShareVal !== undefined) {
    let status: EvChargingCheckStatus = "PASS";
    const notes: string[] = [];
    const leaseYrs = v("siteLeaseTenorYrs");
    const debtYrs = v("debtTenorYrs");
    const waltYrs = v("fleetContractWaltYrs");

    if (leaseYrs !== undefined && debtYrs !== undefined) {
      const tail = leaseYrs - debtYrs;
      notes.push(`Site Lease ${leaseYrs.toFixed(1)}y vs Debt ${debtYrs.toFixed(1)}y (Tail ${tail >= 0 ? "+" : ""}${tail.toFixed(1)}y)`);
      if (tail < 0) status = "FAIL";
      else if (tail < minLeaseBuf && status === "PASS") status = "WATCH";
    } else if (leaseYrs !== undefined) {
      notes.push(`Site Lease ${leaseYrs.toFixed(1)}y`);
    }
    if (waltYrs !== undefined) {
      notes.push(`Fleet WALT ${waltYrs.toFixed(1)}y`);
      if (waltYrs < failFleetWalt) status = "FAIL";
      else if (waltYrs < minFleetWalt && status === "PASS") status = "WATCH";
    }
    if (contractedShareVal !== undefined) {
      notes.push(`Contracted Share ${contractedShareVal.toFixed(1)}%`);
      if (v("contractedFleetSharePct") !== undefined && v("fleetSubscriptionRevenue") !== undefined && totalRevVal !== undefined && totalRevVal > 0) {
        const calcC = (v("fleetSubscriptionRevenue")! / totalRevVal) * 100;
        if (Math.abs(calcC - v("contractedFleetSharePct")!) > 0.5) {
          status = "FAIL";
          notes.push(`Reported Contracted ${v("contractedFleetSharePct")!.toFixed(1)}% vs FleetRev/TotRev ${calcC.toFixed(1)}%`);
        }
      }
      if (contractedShareVal > 100.5 || contractedShareVal < failContracted) status = "FAIL";
      else if (contractedShareVal < minContracted && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "EVCH-06",
      category: "Site Lease & Fleet Tenor",
      title: "Site-Host Lease Tail Cushion, Fleet/OEM WALT & Contracted Share",
      status,
      expected: `Lease >= Debt + ${minLeaseBuf.toFixed(0)}y, WALT >= ${minFleetWalt.toFixed(1)}y, Contracted >= ${minContracted.toFixed(0)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Site-host leases outlast senior debt with strong fleet/OEM contracted revenue visibility (${notes.join("; ")}).`
          : `Site lease tail exposure, short fleet WALT, or high merchant charging exposure (${notes.join("; ")}).`,
      refs: refOf("siteLeaseTenorYrs", "debtTenorYrs", "fleetContractWaltYrs", "contractedFleetSharePct", "fleetSubscriptionRevenue"),
    });
  }

  // 8. EVCH-07: Site-Host / Fleet / OEM Counterparty Credit & Concentration
  if (igShareVal !== undefined || maxCpShareVal !== undefined) {
    let status: EvChargingCheckStatus = "PASS";
    const notes: string[] = [];
    if (igShareVal !== undefined) {
      notes.push(`IG Mix ${igShareVal.toFixed(1)}%`);
      if (igShareVal > 100.5 || igShareVal < failIg) status = "FAIL";
      else if (igShareVal < minIg && status === "PASS") status = "WATCH";
    }
    if (maxCpShareVal !== undefined) {
      notes.push(`Top Partner ${maxCpName ? `${maxCpName} ` : ""}${maxCpShareVal.toFixed(1)}%`);
      if (maxCpShareVal > failCp) status = "FAIL";
      else if (maxCpShareVal > maxCp && status === "PASS") status = "WATCH";
    }
    const cpRefs = [
      ...refOf("igCounterpartySharePct", "maxCounterpartySharePct"),
      ...state.counterparties.slice(0, 6).flatMap((c) => c.refs.slice(0, 1)),
    ];
    checks.push({
      id: "EVCH-07",
      category: "Site-Host & Fleet Credit",
      title: "Site-Host / Fleet / OEM Investment-Grade Mix & Concentration",
      status,
      expected: `IG >= ${minIg.toFixed(0)}%, Max Partner <= ${maxCp.toFixed(0)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Site-host and fleet/OEM partners exhibit strong investment-grade credit quality and balanced concentration (${notes.join("; ")}).`
          : `Elevated non-IG partner exposure or single-host concentration (${notes.join("; ")}).`,
      refs: cpRefs,
    });
  }

  // 9. EVCH-NEG: Non-Negativity Guard
  if (state.negativeFindings.length > 0) {
    checks.push({
      id: "EVCH-NEG",
      category: "Data Integrity",
      title: "Non-Negativity Guard on Stalls, Throughput, Revenues, CapEx & Reserves",
      status: "FAIL",
      expected: "All physical, revenue, OpEx, CapEx, debt & partner metrics >= 0",
      actual: `${state.negativeFindings.length} negative value(s)`,
      detail: `Negative values detected: ${state.negativeFindings
        .slice(0, 5)
        .map((f) => `${f.label}=${f.value} (${f.ref.sheet}!${f.ref.address})`)
        .join("; ")}.`,
      refs: state.negativeFindings.slice(0, 8).map((f) => f.ref),
    });
  }

  // 10. EVCH-INTEGRITY: Formula Error & Stale Cache Gate (RT199-09: skip pushing check when INCOMPLETE so failCount stays 0!)
  if (sourceType === "xlsx" && !isInsufficient) {
    const intStatus: EvChargingCheckStatus =
      state.formulaErrorCount > 0 ? "FAIL" : state.staleCacheCount > 0 ? "WATCH" : "PASS";
    checks.push({
      id: "EVCH-INTEGRITY",
      category: "Model Integrity",
      title: "Formula Error & Stale Cached Value Integrity Gate",
      status: intStatus,
      expected: "0 Formula Errors, 0 Stale Caches",
      actual: `${state.formulaErrorCount} error(s), ${state.staleCacheCount} stale cache(s)`,
      detail:
        intStatus === "PASS"
          ? "Zero Excel formula errors and zero stale cached values across the EV charging workbook."
          : intStatus === "FAIL"
            ? `${state.formulaErrorCount} Excel formula error(s) detected — model fails institutional audit integrity gate.`
            : `${state.staleCacheCount} stale cached formula value(s) detected — recalculate workbook before closing.`,
      refs: [...state.formulaErrorRefs.slice(0, 4), ...state.staleCacheRefs.slice(0, 4)],
    });
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const watchCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  let overallStatus: EvChargingOverallStatus;
  if (isInsufficient) {
    overallStatus = "INCOMPLETE";
    warnings.push("Insufficient EV DC fast-charging / fleet-depot / NEVI infrastructure metrics detected for a full institutional audit.");
    if (state.formulaErrorCount > 0) warnings.push(`Workbook also contains ${state.formulaErrorCount} Excel formula error(s).`);
  } else if (failCount > 0) {
    overallStatus = "FAIL";
  } else if (watchCount > 0) {
    overallStatus = "WATCH";
  } else {
    overallStatus = "PASS";
  }

  let score = overallStatus === "INCOMPLETE" ? 0 : 100;
  if (overallStatus !== "INCOMPLETE") {
    score -= failCount * 22;
    score -= watchCount * 8;
    score = Math.max(0, Math.min(100, Math.round(score)));
  }
  const grade: EvChargingMetrics["evGrade"] =
    score >= 95 ? "A+" : score >= 88 ? "A" : score >= 76 ? "B" : score >= 62 ? "C" : score >= 45 ? "D" : "F";

  const metrics: EvChargingMetrics = {
    networkType: state.networkType,
    activeStalls: v("activeStalls"),
    nameplateKwPerStall: v("nameplateKwPerStall"),
    utilizationPct: v("utilizationPct"),
    kwhPerStallDay: v("kwhPerStallDay"),
    annualKwhDispensed: v("annualKwhDispensed"),
    networkUptimePct: v("networkUptimePct"),
    retailTariffPerKwh: v("retailTariffPerKwh"),
    utilityCostPerKwh: v("utilityCostPerKwh"),
    grossMarginPerKwh: grossMarginPerKwhVal,
    chargingGrossMarginPct: gmPctVal,
    chargingSessionRevenue: v("chargingSessionRevenue"),
    fleetSubscriptionRevenue: v("fleetSubscriptionRevenue"),
    creditIncentiveRevenue: v("creditIncentiveRevenue"),
    siteHostMediaRevenue: v("siteHostMediaRevenue"),
    totalRevenue: totalRevVal,
    utilityPowerDemandCost: v("utilityPowerDemandCost"),
    siteLeaseExpense: v("siteLeaseExpense"),
    chargerOmExpense: v("chargerOmExpense"),
    gaExpense: v("gaExpense"),
    totalOpex: v("totalOpex"),
    ebitda: ebitdaVal,
    ebitdaMarginPct: ebitdaMarginVal,
    maintenanceCapex: v("maintenanceCapex"),
    cashTaxes: v("cashTaxes"),
    cfads: cfadsVal,
    hardwareCapex: v("hardwareCapex"),
    civilGridCapex: v("civilGridCapex"),
    softPermittingCapex: v("softPermittingCapex"),
    grossProjectCapex: v("grossProjectCapex"),
    neviUtilityGrants: v("neviUtilityGrants"),
    netProjectCapex: netCapexVal,
    netCapexPerStall: netCapexPerStallVal,
    seniorDebt: v("seniorDebt"),
    ltcPct: ltcVal,
    annualDebtService: v("annualDebtService"),
    dscr: dscrVal,
    llcr: v("llcr"),
    dsraBalance: v("dsraBalance"),
    dsraMonths: dsraMonthsVal,
    siteLeaseTenorYrs: v("siteLeaseTenorYrs"),
    debtTenorYrs: v("debtTenorYrs"),
    fleetContractWaltYrs: v("fleetContractWaltYrs"),
    contractedFleetSharePct: contractedShareVal,
    igCounterpartySharePct: igShareVal,
    maxCounterpartySharePct: maxCpShareVal,
    maxCounterpartyName: maxCpName,
    evScore: score,
    evGrade: grade,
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
    counterparties: state.counterparties,
    checks,
    warnings,
    formulaErrorCount: state.formulaErrorCount,
    staleCacheCount: state.staleCacheCount,
  };
}

export function runEvChargingInfraAuditFromXlsx(
  wb: XlsxWorkbookModel,
  opts: EvChargingAuditOptions = {},
): EvChargingAuditReport {
  const state = extractFromXlsx(wb, opts);
  return evaluateEvCharging(state, wb.fileName || "ev_charging.xlsx", "xlsx", opts);
}

export function runEvChargingInfraAuditFromPdf(
  pdf: PdfExtractionResult,
  opts: EvChargingAuditOptions = {},
): EvChargingAuditReport {
  const state = extractFromPdf(pdf, opts);
  return evaluateEvCharging(state, pdf.fileName || "ev_charging.pdf", "pdf", opts);
}

export function formatEvChargingInfraAuditMarkdown(report: EvChargingAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    `# Crossfoot Institutional EV DC Fast-Charging, Fleet-Depot & NEVI Infrastructure Audit`,
    ``,
    `- **Source:** \`${report.sourceName}\` (${report.sourceType.toUpperCase()})`,
    `- **Network Type / Period / Currency:** ${m.networkType ?? "UNKNOWN"} · ${report.periodLabel} (${ccy})`,
    `- **Engine Version:** v${report.engineVersion}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Score **${m.evScore}/100 (${m.evGrade})** (${report.passCount} PASS · ${report.watchCount} WATCH · ${report.failCount} FAIL)`,
    ``,
    `## Key EV Charging Network & Project-Finance Metrics`,
    ``,
    `| Metric | Value |`,
    `|---|---:|`,
  ];
  if (m.activeStalls !== undefined) lines.push(`| Active DCFC Stalls | ${Math.round(m.activeStalls).toLocaleString("en-US")} |`);
  if (m.nameplateKwPerStall !== undefined) lines.push(`| Nameplate Power / Stall | ${m.nameplateKwPerStall.toFixed(0)} kW |`);
  if (m.networkUptimePct !== undefined) lines.push(`| NEVI Network Uptime | ${m.networkUptimePct.toFixed(1)}% |`);
  if (m.utilizationPct !== undefined) lines.push(`| Stall Utilization | ${m.utilizationPct.toFixed(1)}% |`);
  if (m.annualKwhDispensed !== undefined) lines.push(`| Annual Energy Dispensed | ${(m.annualKwhDispensed / 1e6).toFixed(2)}M kWh |`);
  if (m.chargingGrossMarginPct !== undefined) lines.push(`| Charging Gross Margin | ${m.chargingGrossMarginPct.toFixed(1)}% |`);
  if (m.totalRevenue !== undefined) lines.push(`| Total Charging Revenue | ${fmtMoney(m.totalRevenue, ccy)} |`);
  if (m.ebitda !== undefined) lines.push(`| Project EBITDA | ${fmtMoney(m.ebitda, ccy)} |`);
  if (m.ebitdaMarginPct !== undefined) lines.push(`| EBITDA Margin | ${m.ebitdaMarginPct.toFixed(1)}% |`);
  if (m.cfads !== undefined) lines.push(`| CFADS | ${fmtMoney(m.cfads, ccy)} |`);
  if (m.netProjectCapex !== undefined) lines.push(`| Net Project CapEx | ${fmtMoney(m.netProjectCapex, ccy)} |`);
  if (m.netCapexPerStall !== undefined) lines.push(`| Net CapEx / Stall | ${fmtMoney(m.netCapexPerStall, ccy)} |`);
  if (m.seniorDebt !== undefined) lines.push(`| Senior Debt | ${fmtMoney(m.seniorDebt, ccy)} |`);
  if (m.ltcPct !== undefined) lines.push(`| Loan-to-Cost (LTC) | ${m.ltcPct.toFixed(1)}% |`);
  if (m.dscr !== undefined) lines.push(`| Project DSCR | ${m.dscr.toFixed(2)}x |`);
  if (m.llcr !== undefined) lines.push(`| Project LLCR | ${m.llcr.toFixed(2)}x |`);
  if (m.dsraMonths !== undefined) lines.push(`| DSRA Runway | ${m.dsraMonths.toFixed(1)} months |`);
  if (m.siteLeaseTenorYrs !== undefined) lines.push(`| Site-Host Lease Tenor | ${m.siteLeaseTenorYrs.toFixed(1)} yrs |`);
  if (m.fleetContractWaltYrs !== undefined) lines.push(`| Fleet / OEM WALT | ${m.fleetContractWaltYrs.toFixed(1)} yrs |`);
  if (m.igCounterpartySharePct !== undefined) lines.push(`| Investment-Grade Partner Mix | ${m.igCounterpartySharePct.toFixed(1)}% |`);
  if (m.maxCounterpartySharePct !== undefined) lines.push(`| Top Partner Concentration | ${m.maxCounterpartyName ? `${m.maxCounterpartyName} · ` : ""}${m.maxCounterpartySharePct.toFixed(1)}% |`);

  lines.push(``, `## Audit Proofs`, ``, `| ID | Status | Check | Expected | Actual |`, `|---|---|---|---|---|`);
  for (const ch of report.checks) {
    lines.push(`| ${ch.id} | **${ch.status}** | ${ch.title} | ${ch.expected ?? "—"} | ${ch.actual ?? "—"} |`);
  }

  if (report.counterparties.length > 0) {
    lines.push(``, `## Site-Host & Fleet Partner Credit Schedule`, ``, `| Counterparty | Parent Group | Rating | IG | Stalls | Annual Revenue | Share |`, `|---|---|---|---|---:|---:|---:|`);
    for (const c of report.counterparties) {
      lines.push(
        `| ${c.counterparty} | ${c.counterpartyGroup} | ${c.creditRating ?? "—"} | ${c.isInvestmentGrade === true ? "Yes" : c.isInvestmentGrade === false && c.creditRating !== "NR" ? "No" : "Unrated"} | ${c.stalls !== undefined ? Math.round(c.stalls).toLocaleString("en-US") : "—"} | ${c.annualRevenue !== undefined ? fmtMoney(c.annualRevenue, ccy) : "—"} | ${c.sharePct !== undefined ? `${c.sharePct.toFixed(1)}%` : "—"} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings & Scope Notes`, ``);
    for (const w of report.warnings) lines.push(`- ${w}`);
  }
  return lines.join("\n") + "\n";
}
