/**
 * Crossfoot Institutional Commercial Airport, Passenger-Terminal PPP &
 * Regulated Aviation-Hub Concession Project-Finance Engine
 * (v21.7.0 — Enterprise Super-Engine #92 · 2,270 Canonical Functions!!)
 *
 * Audits institutional commercial airport, passenger-terminal PPP & regulated
 * aviation-hub concession project-finance models (Heathrow / Ferrovial, Aena,
 * Fraport, Groupe ADP, VINCI Airports, Sydney Airport, JFK New Terminal One,
 * LaGuardia Terminal B, Zurich / Schiphol / Changi):
 *  - Passenger Traffic & Terminal Capacity Physics: Terminal Design Capacity
 *    (PAX / MPPA / M PAX / k PAX), Annual Passengers (PAX), Terminal Utilization
 *    (65–95%; fail < 45% or > 105%, cross-checked vs PAX / Capacity!), Contact
 *    Gates (> 0), Air Transport Movements (ATM > 0), & Origin-Destination (O&D)
 *    Traffic Share (>= 55.0%; fail < 30.0%)
 *  - Aeronautical, Non-Aeronautical Commercial (Retail/Duty-Free/F&B), Parking/
 *    Ground-Access & Cargo/Real-Estate Revenue Stack Tie (single-stream > Total
 *    guard), Scoped PAX × Realized Revenue/PAX ($/PAX: aero vs commercial vs total),
 *    & Non-Aeronautical Commercial Revenue Share (>= 35.0%; fail < 18.0%)
 *  - Concession Fee / Authority Revenue-Share, Terminal Operations & Security,
 *    Maintenance/Utilities, EBITDA Margin (>= 50.0%; fail < 30.0%, non-positive
 *    Revenue guard) & Runway/Terminal Maintenance CapEx CFADS Bridge
 *  - Terminal Building + Runway/Apron/Airside + Automated Baggage/BHS/Jetbridge
 *    CapEx Tie & Loan-to-Cost / Debt-to-RAB (LTC <= 65.0%; fail > 75.0%, zero CapEx guard)
 *  - Project-Finance DSCR (>= 1.40x; fail < 1.15x), LLCR (>= 1.50x; fail < 1.25x) &
 *    DSRA Runway (>= 6.0 mos; fail < 3.0 mos) with reported-vs-derived & zero-DS guards
 *  - Airport Concession Remaining Life vs Senior Debt Tenor (>= Debt + 7.0y;
 *    fail < Debt or <= 0 or Debt Tenor <= 0) & Airline Use-and-Lease Agreement
 *    (AULA) WALT (>= 7.0y; fail < 3.0y)
 *  - Anchor Airline / Carrier Credit Quality (IG >= 60.0%, exact BBB- IG, full
 *    negative-IG & parenthetical-name-only guards) & Hub Concentration (<= 45.0%;
 *    fail > 65.0%) with airline-group alias canonicalization (IAG, Lufthansa,
 *    Air France-KLM, Delta, United, American, Emirates, Singapore Airlines, etc.),
 *    column-wide decimal-share consistency, [95%, 105%] sum check & zero-share fallback
 *  - Fail-closed Formula Error, Stale Cache & Non-Negativity Integrity Gates
 *    (skipped when INCOMPLETE so paired-mode PDF fallback triggers cleanly!)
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

export type AirportCheckStatus = "PASS" | "WATCH" | "FAIL";
export type AirportOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface AirportCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface AirportCarrierRow {
  carrier: string;
  carrierGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  enplanedPax?: number;
  annualRevenue?: number;
  sharePct?: number;
  refs: AirportCellRef[];
  paxRef?: AirportCellRef;
  revenueRef?: AirportCellRef;
  shareRef?: AirportCellRef;
}

export interface AirportCheck {
  id: string;
  category: string;
  title: string;
  status: AirportCheckStatus;
  expected?: string;
  actual?: string;
  detail: string;
  refs: AirportCellRef[];
}

export interface AirportMetrics {
  hubType?: "INTERNATIONAL_HUB" | "OD_GATEWAY" | "PASSENGER_TERMINAL_PPP" | "REGIONAL_AIRPORT" | "UNKNOWN";
  designCapacityPax?: number;
  annualPassengers?: number;
  terminalUtilizationPct?: number;
  contactGatesCount?: number;
  airTransportMovements?: number;
  odTrafficSharePct?: number;
  realizedRevPerPax?: number;
  nonAeroSharePct?: number;
  aeronauticalRevenue?: number;
  retailDutyFreeRevenue?: number;
  parkingGroundAccessRevenue?: number;
  cargoRealEstateRevenue?: number;
  totalRevenue?: number;
  concessionAuthorityFee?: number;
  terminalOpsSecurityExpense?: number;
  maintenanceUtilitiesExpense?: number;
  gaExpense?: number;
  totalOpex?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
  runwayMaintenanceCapex?: number;
  cashTaxes?: number;
  cfads?: number;
  terminalBuildingCapex?: number;
  runwayAirsideCapex?: number;
  baggageJetbridgeCapex?: number;
  totalProjectCapex?: number;
  seniorDebt?: number;
  ltcPct?: number;
  annualDebtService?: number;
  dscr?: number;
  llcr?: number;
  dsraBalance?: number;
  dsraMonths?: number;
  concessionLifeYrs?: number;
  debtTenorYrs?: number;
  aulaWaltYrs?: number;
  igCarrierSharePct?: number;
  maxCarrierSharePct?: number;
  maxCarrierName?: string;
  airportScore: number;
  airportGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface AirportAuditOptions {
  /** Minimum terminal utilization % (default 65.0%; fail < 45.0%) */
  minUtilizationPct?: number;
  failUtilizationPct?: number;
  /** Minimum Origin-Destination (O&D) traffic share % (default 55.0%; fail < 30.0%) */
  minOdSharePct?: number;
  failOdSharePct?: number;
  /** Minimum Non-Aeronautical commercial revenue share % (default 35.0%; fail < 18.0%) */
  minNonAeroSharePct?: number;
  failNonAeroSharePct?: number;
  /** Minimum EBITDA margin % (default 50.0%; fail < 30.0%) */
  minEbitdaMarginPct?: number;
  failEbitdaMarginPct?: number;
  /** Maximum Loan-to-Cost / Debt-to-RAB % (default 65.0%; fail > 75.0%) */
  maxLtcPct?: number;
  failLtcPct?: number;
  /** Minimum Project DSCR (default 1.40x; fail < 1.15x) */
  minDscr?: number;
  failDscr?: number;
  /** Minimum Project LLCR (default 1.50x; fail < 1.25x) */
  minLlcr?: number;
  failLlcr?: number;
  /** Minimum DSRA runway months (default 6.0; fail < 3.0) */
  minDsraMonths?: number;
  failDsraMonths?: number;
  /** Minimum Airport Concession buffer above Senior Debt Tenor in years (default 7.0y) */
  minConcessionBufferYrs?: number;
  /** Minimum Airline Use-and-Lease Agreement (AULA) WALT in years (default 7.0y; fail < 3.0y) */
  minAulaWaltYrs?: number;
  failAulaWaltYrs?: number;
  /** Minimum Investment-Grade anchor carrier share % (default 60.0%; fail < 30.0%) */
  minIgCarrierSharePct?: number;
  failIgCarrierSharePct?: number;
  /** Maximum single carrier / airline-group concentration % (default 45.0%; fail > 65.0%) */
  maxCarrierSharePct?: number;
  failCarrierSharePct?: number;
  /** Materiality threshold for reconciliation ties (default $50,000) */
  materiality?: number;
  /** Explicit ISO-4217 currency override */
  currency?: string;
}

export interface AirportAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceType: "xlsx" | "pdf";
  periodLabel: string;
  currency: string;
  overallStatus: AirportOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: AirportMetrics;
  carriers: AirportCarrierRow[];
  checks: AirportCheck[];
  warnings: string[];
  formulaErrorCount: number;
  staleCacheCount: number;
}

interface ExtractedNumber {
  value: number;
  ref: AirportCellRef;
  isSummarySheet: boolean;
  priority: number;
}

interface AirportExtractedState {
  hubType?: AirportMetrics["hubType"];
  designCapacityPax?: ExtractedNumber;
  annualPassengers?: ExtractedNumber;
  terminalUtilizationPct?: ExtractedNumber;
  contactGatesCount?: ExtractedNumber;
  airTransportMovements?: ExtractedNumber;
  odTrafficSharePct?: ExtractedNumber;
  realizedRevPerPax?: ExtractedNumber;
  realizedRevPerPaxScope?: "aero" | "commercial" | "total" | "ambiguous";
  nonAeroSharePct?: ExtractedNumber;
  aeronauticalRevenue?: ExtractedNumber;
  retailDutyFreeRevenue?: ExtractedNumber;
  parkingGroundAccessRevenue?: ExtractedNumber;
  cargoRealEstateRevenue?: ExtractedNumber;
  totalRevenue?: ExtractedNumber;
  concessionAuthorityFee?: ExtractedNumber;
  terminalOpsSecurityExpense?: ExtractedNumber;
  maintenanceUtilitiesExpense?: ExtractedNumber;
  gaExpense?: ExtractedNumber;
  totalOpex?: ExtractedNumber;
  ebitda?: ExtractedNumber;
  ebitdaMarginPct?: ExtractedNumber;
  runwayMaintenanceCapex?: ExtractedNumber;
  cashTaxes?: ExtractedNumber;
  cfads?: ExtractedNumber;
  terminalBuildingCapex?: ExtractedNumber;
  runwayAirsideCapex?: ExtractedNumber;
  baggageJetbridgeCapex?: ExtractedNumber;
  totalProjectCapex?: ExtractedNumber;
  seniorDebt?: ExtractedNumber;
  ltcPct?: ExtractedNumber;
  annualDebtService?: ExtractedNumber;
  dscr?: ExtractedNumber;
  llcr?: ExtractedNumber;
  dsraBalance?: ExtractedNumber;
  dsraMonths?: ExtractedNumber;
  concessionLifeYrs?: ExtractedNumber;
  debtTenorYrs?: ExtractedNumber;
  aulaWaltYrs?: ExtractedNumber;
  igCarrierSharePct?: ExtractedNumber;
  maxCarrierSharePct?: ExtractedNumber;
  carriers: AirportCarrierRow[];
  negativeFindings: Array<{ label: string; value: number; ref: AirportCellRef }>;
  warnings: string[];
  currency: string;
  currencyExplicit: boolean;
  periodLabel: string;
  formulaErrorCount: number;
  staleCacheCount: number;
  formulaErrorRefs: AirportCellRef[];
  staleCacheRefs: AirportCellRef[];
  retailDutyFreeExplicit?: boolean;
  nonAeroExplicit?: boolean;
  nonAirportDomainPenalty?: boolean;
  airportEvidenceScore: number;
}

const VALID_CCYS = new Set([
  "USD", "EUR", "GBP", "CAD", "AUD", "CHF", "JPY", "CNY", "HKD", "SGD",
  "INR", "SEK", "NOK", "DKK", "NZD", "MXN", "BRL", "KRW", "ZAR", "AED", "PLN", "TWD",
]);

const CCY_SYMBOLS: Record<string, string> = {
  USD: "$", EUR: "€", GBP: "£", CAD: "C$", AUD: "A$", CHF: "CHF ",
  JPY: "¥", CNY: "CN¥", HKD: "HK$", SGD: "S$", INR: "₹", SEK: "kr ",
  NOK: "kr ", DKK: "kr ", NZD: "NZ$", MXN: "MX$", BRL: "R$", KRW: "₩",
  ZAR: "R", AED: "AED ", PLN: "zł", TWD: "NT$",
};

const AIRPORT_ANCHOR_RE =
  /\b(commercial\s*airport|international\s*airport|airport\s*(?:concession|ppp|authority|terminal|hub|operator|infrastructure|project)|(?:airport|aviation)\s*passenger\s*terminal\s*(?:ppp|concession|project)|aeronautical\s*rev(?:enue)?|non[-\s]?aeronautical|landing\s*(?:&|and)\s*passenger\s*fees?|contact\s*gates?|air\s*transport\s*movements?|origin[-\s]?destination|\bmppa\b|\baula\b|airline\s*use[-\s]?and[-\s]?lease|duty[-\s]?free\s*(?:&|and|\s)\s*(?:retail|commercial)|runway\s*(?:&|and|\s)\s*(?:apron|airside)|baggage\s*handling\s*system|jetbridge|heathrow|aena\b|fraport|groupe\s*adp|vinci\s*airports|sydney\s*airport|schiphol|changi\s*airport|new\s*terminal\s*one)\b/i;

const NEGATED_AIRPORT_RE =
  /\b(?:no\s+|non-|not\s+|without\s+|excluding\s+|ex[-\s]+|zero\s+)(?:airport|aeronautical|runway|terminal\s*ppp|enplanement|duty[-\s]?free)\b/i;

const NON_AIRPORT_DOMAIN_RE =
  /\b(cruise\s*(?:port|terminal|ship|line|passenger)|train\s*station|rail(?:way)?\s*station|bus\s*terminal|ferry\s*terminal|airport\s*hotel|marriott|hilton|hyatt|retail\s*bank(?:ing)?|atm\s*cash\s*machines?|saas\s*platform|b2b\s*saas|commercial\s*airline\s*model)\b/i;

const UNRELATED_SHEET_RE =
  /^(?:_crossfoot_|instructions?|notes?|assumptions?_only|glossary|changelog|readme|toc|cover|disclaimer|index|contents)/i;

const SUMMARY_SHEET_RE =
  /(?:airport|terminal|aviation|aero|concession|summary|overview|dashboard|model|exec|financials?|cf|cash\s*flow|project|credit)/i;

const NON_METRIC_HEADER_RE =
  /^(?:metric|item|description|category|line\s*item|parameter|kpi|assumptions?|notes?|source|comments?|units?|status|check|verdict|rating|airline|carrier|tenant|customer|partner|region|fy\s*\d{2,4}|q[1-4]\s*\d{2,4}|20\d{2}e?|total)$/i;

const DATE_HEADER_RE =
  /\b((?:FY|CY|LTM|NTM|Q[1-4]|H[12])\s*['’]?(?:19|20)?\d{2}(?:\s*[–-]\s*(?:FY|CY|Q[1-4])?\s*['’]?(?:19|20)?\d{2})?|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{4})\b/i;

const IG_RATING_RE = /^(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?|Aaa|Aa[1-3]|A[1-3]|Baa[1-3])$/;
const HY_RATING_RE = /^(?:BB[+-]?|B[+-]?|CCC[+-]?|CC|C|D|SD|RD|Ba[1-3]|B[1-3]|Caa[1-3]|Ca)$/;

function cleanText(s: string): string {
  return s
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
  if (/(?<![A-Za-z])kr\.?\s*[+-]?\(?\d/i.test(text)) return /\b(oslo|norway|norwegian|avinor)\b/i.test(text) ? "NOK" : "SEK";
  if (/\$/.test(text)) return "USD";
  return undefined;
}

function detectUnitScaleFromBanner(text: string): number {
  if (!text) return 1;
  // RT204-01 & RT204-10: Strip negated scale statements ("not in millions") and BOTH "PAX (M)" and "(in M PAX)" / "k ATMs" physical unit phrases before matching monetary banner scale!
  const cleaned = text
    .replace(/\b(?:not|never|no\s+longer)\s+in\s+(?:(?:usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|sek|nok|dkk|nzd|mxn|brl|krw|zar|aed|pln|twd|us\$|c\$|a\$|nz\$|hk\$|s\$|mx\$|r\$|nt\$|[$€£¥₹₩])\s*)?(?:billions?|millions?|thousands?|bn|mm|mn|'?000s?|[bmk])\b/gi, " ")
    .replace(/\b(?:in\s+)?[km]\s*(?:pax|passengers?|enplanements?|mppa|atms?|movements?|flights?|gates?|stands?)\b/gi, " ")
    .replace(/\b(?:pax|passengers?|enplanements?|mppa|atms?|movements?|flights?|gates?|stands?|runways?|meters?|metres?|feet|ft|capacity|volume|traffic|throughput|area|sqm|sqft|carriers?|airlines?|contracts?|terminals?|airports?|projects?|units?)\s*\(\s*[km]\s*\)/gi, " ");
  const ccyReq = "(?:(?:usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|sek|nok|dkk|nzd|mxn|brl|krw|zar|aed|pln|twd|us\\$|c\\$|a\\$|nz\\$|hk\\$|s\\$|mx\\$|r\\$|nt\\$|[$€£¥₹₩])\\s*)";
  const ccyOpt = `${ccyReq}?`;
  if (new RegExp(`\\(\\s*(?:[^()]*?\\bin\\s+)?(?:${ccyOpt}(?:billions?|bn)|(?:\\bin\\s+${ccyOpt}|${ccyReq})b)(?:\\s*,[^()]*)?\\s*\\)`, "i").test(cleaned)) return 1e9;
  if (new RegExp(`\\(\\s*(?:[^()]*?\\bin\\s+)?(?:${ccyOpt}(?:millions?|mm|mn)|(?:\\bin\\s+${ccyOpt}|${ccyReq})m)(?:\\s*,[^()]*)?\\s*\\)`, "i").test(cleaned)) return 1e6;
  if (new RegExp(`\\(\\s*(?:[^()]*?\\bin\\s+)?(?:${ccyOpt}(?:thousands?|'?000s?)|(?:\\bin\\s+${ccyOpt}|${ccyReq})k)(?:\\s*,[^()]*)?\\s*\\)`, "i").test(cleaned)) return 1e3;
  if (new RegExp(`\\bin\\s+${ccyOpt}(?:billions?|bn|b)\\b`, "i").test(cleaned)) return 1e9;
  if (new RegExp(`\\bin\\s+${ccyOpt}(?:millions?|mm|mn|m)\\b`, "i").test(cleaned)) return 1e6;
  if (new RegExp(`\\bin\\s+${ccyOpt}(?:thousands?|'?000s?|k)\\b`, "i").test(cleaned)) return 1e3;
  if (/\$\s*(?!'?(?:000|000s)\b)\d/i.test(cleaned)) return 1;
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
  if (Math.abs(raw) > 0 && Math.abs(raw) <= 1.0) return raw * 100;
  return raw;
}

function classifyCreditRating(raw?: string, fromNameOnly = false): { rating?: string; isIg?: boolean } {
  if (!raw) return {};
  if (fromNameOnly) {
    const parenMatches = [...raw.matchAll(/\(([^)]+)\)/g)].map((m) => m[1]!).filter(Boolean);
    for (const seg of parenMatches) {
      const parsed = classifyCreditRating(seg, false);
      if (parsed.rating) return parsed;
    }
    return {};
  }
  if (/\b(?:(?:non|sub|ex|no|below|not|without|excluding|less)[-\s]+(?:investment[-\s]*grade|ig)|(?:non|sub|ex)[-\s]?ig|high\s*yield|sub[-\s]?investment|junk|speculative)\b/i.test(raw)) {
    return { rating: "Sub-IG", isIg: false };
  }
  const cleaned = cleanText(raw)
    .replace(/\b(S&P|Moody'?s|Fitch|DBRS|Kroll|KBRA|Outlook|Stable|Positive|Negative|Watch)\b/gi, "")
    .replace(/[()[\],;:]/g, " ")
    .trim();
  const tokens = cleaned.split(/\s+|\/+/).filter(Boolean);
  for (const tok of tokens) {
    if (IG_RATING_RE.test(tok)) return { rating: tok, isIg: true };
    if (HY_RATING_RE.test(tok)) return { rating: tok, isIg: false };
    const up = tok.toUpperCase();
    if (/^(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?)$/.test(up)) return { rating: up, isIg: true };
    if (/^(?:BB[+-]?|B[+-]?|CCC[+-]?|CC|C|D|SD|RD)$/.test(up)) return { rating: up, isIg: false };
    const moody = tok.charAt(0).toUpperCase() + tok.slice(1).toLowerCase();
    if (/^(?:Aaa|Aa[1-3]|A[1-3]|Baa[1-3])$/.test(moody)) return { rating: moody, isIg: true };
    if (/^(?:Ba[1-3]|B[1-3]|Caa[1-3]|Ca)$/.test(moody)) return { rating: moody, isIg: false };
  }
  if (/\b(unrated|not\s*rated|nr\b)\b/i.test(raw)) return { rating: "NR", isIg: undefined };
  if (/(?<![a-z-])(?:investment[-\s]*grade|ig)\b/i.test(raw)) return { rating: "IG", isIg: true };
  return {};
}

const AIRLINE_PARENT_ALIASES: Array<[RegExp, string]> = [
  [/\b(?:british\s*airways|iberia|aer\s*lingus|vueling|\biag\b)\b/i, "iag"],
  [/\b(?:lufthansa|swiss(?:\s*(?:international|air\s*lines?))?|austrian\s*airlines|brussels\s*airlines|eurowings)\b/i, "lufthansa"],
  [/\b(?:air\s*france|klm\b|transavia)\b/i, "air france klm"],
  [/\b(?:delta(?:\s*(?:air|connection)))\b/i, "delta"],
  [/\b(?:united\s*(?:airlines?|express))\b/i, "united"],
  [/\b(?:american\s*(?:airlines?|eagle))\b/i, "american"],
  [/\b(?:southwest\s*airlines?)\b/i, "southwest"],
  [/\b(?:emirates|flydubai)\b/i, "emirates"],
  [/\b(?:singapore\s*airlines?|scoot\b)\b/i, "singapore airlines"],
  [/\b(?:ryanair|lauda|malta\s*air)\b/i, "ryanair"],
  [/\b(?:qantas|jetstar)\b/i, "qantas"],
  [/\b(?:cathay\s*pacific|hk\s*express)\b/i, "cathay pacific"],
  [/\b(?:all\s*nippon|\bana\b)\b/i, "ana"],
  [/\b(?:japan\s*airlines|\bjal\b)\b/i, "jal"],
  [/\b(?:turkish\s*airlines)\b/i, "turkish airlines"],
  [/\b(?:qatar\s*airways)\b/i, "qatar airways"],
  [/\b(?:air\s*canada)\b/i, "air canada"],
  [/\b(?:easyjet)\b/i, "easyjet"],
];

const AMBIGUOUS_PREFIX_TOKENS = new Set([
  "air", "royal", "national", "pacific", "atlantic", "global", "american",
  "european", "asian", "china", "korean", "united", "trans", "virgin",
]);

function normalizeCarrierGroup(name: string): string {
  const nfd = cleanText(name)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase();
  for (const [re, canonical] of AIRLINE_PARENT_ALIASES) {
    if (re.test(nfd)) return canonical;
  }
  const stripped = nfd
    .replace(/\b(inc\.?|corp\.?|corporation|llc|ltd\.?|limited|plc|sa|ag|nv|holdings?|group|airlines?|airways?|air\s*lines?|aviation|cargo|express|regional|aula|lease|contract|terminal\s*[a-z0-9]+)\b/g, " ")
    .replace(/[^a-z0-9\s]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (!stripped) return cleanText(name).toLowerCase();
  const tokens = stripped.split(" ").filter(Boolean);
  if (tokens.length === 1 && tokens[0]!.length === 1) return cleanText(name).toLowerCase();
  if (tokens.length >= 2 && AMBIGUOUS_PREFIX_TOKENS.has(tokens[0]!)) {
    return tokens.slice(0, 3).join(" ");
  }
  return tokens.slice(0, 2).join(" ");
}

type MetricKey =
  | "designCapacityPax"
  | "annualPassengers"
  | "terminalUtilizationPct"
  | "contactGatesCount"
  | "airTransportMovements"
  | "odTrafficSharePct"
  | "realizedRevPerPax"
  | "nonAeroSharePct"
  | "aeronauticalRevenue"
  | "retailDutyFreeRevenue"
  | "parkingGroundAccessRevenue"
  | "cargoRealEstateRevenue"
  | "totalRevenue"
  | "concessionAuthorityFee"
  | "terminalOpsSecurityExpense"
  | "maintenanceUtilitiesExpense"
  | "gaExpense"
  | "totalOpex"
  | "ebitda"
  | "ebitdaMarginPct"
  | "runwayMaintenanceCapex"
  | "cashTaxes"
  | "cfads"
  | "terminalBuildingCapex"
  | "runwayAirsideCapex"
  | "baggageJetbridgeCapex"
  | "totalProjectCapex"
  | "seniorDebt"
  | "ltcPct"
  | "annualDebtService"
  | "dscr"
  | "llcr"
  | "dsraBalance"
  | "dsraMonths"
  | "concessionLifeYrs"
  | "debtTenorYrs"
  | "aulaWaltYrs"
  | "igCarrierSharePct"
  | "maxCarrierSharePct";

const MONETARY_KEYS = new Set<MetricKey>([
  "aeronauticalRevenue",
  "retailDutyFreeRevenue",
  "parkingGroundAccessRevenue",
  "cargoRealEstateRevenue",
  "totalRevenue",
  "concessionAuthorityFee",
  "terminalOpsSecurityExpense",
  "maintenanceUtilitiesExpense",
  "gaExpense",
  "totalOpex",
  "ebitda",
  "runwayMaintenanceCapex",
  "cashTaxes",
  "cfads",
  "terminalBuildingCapex",
  "runwayAirsideCapex",
  "baggageJetbridgeCapex",
  "totalProjectCapex",
  "seniorDebt",
  "annualDebtService",
  "dsraBalance",
]);

const PCT_KEYS = new Set<MetricKey>([
  "terminalUtilizationPct",
  "odTrafficSharePct",
  "nonAeroSharePct",
  "ebitdaMarginPct",
  "ltcPct",
  "igCarrierSharePct",
  "maxCarrierSharePct",
]);

const SIGNED_ALLOWED_KEYS = new Set<MetricKey>(["ebitda", "ebitdaMarginPct", "cfads", "dscr", "llcr"]);

function classifyMetricLabel(rawLabel: string, unitHint = ""): { key: MetricKey; priority: number } | null {
  const l = cleanText(rawLabel).toLowerCase();
  const u = cleanText(unitHint).toLowerCase();
  if (!l || l.length < 3 || NON_METRIC_HEADER_RE.test(l)) return null;
  if (/\b(target|covenant|minimum|maximum|threshold|limit|floor|cap|benchmark|guideline|budget\s*variance|delta|diff)\b/.test(l)) {
    return null;
  }

  const PCT_SFX = "(?:\\(?%(?=$|[\\s)/,])|\\b(?:pct|percent|share|mix)\\b)";
  const SLASH_RATIO_RE = /(?:\$|€|£|¥|₹|usd|eur|gbp)?\s*\/\s*(?:pax|passenger|enplanement|atm|flight|gate|mo|yr|month|year|day|ebitda|rev(?:enue)?s?|debt(?:\s*service)?|sales|capex|opex)\b|\b(?:net\s*debt|total\s*debt|debt|ev|cfads|capex|opex|ebitda|price)\s*\//i;
  const RATIO_GUARD_RE = new RegExp(`(?:${SLASH_RATIO_RE.source}|\\b(multiple|ratio|growth|ev|per\\s*pax|per\\s*passenger|per\\s*enplanement|pct|percent|margin)\\b|%)`, "i");

  // Ratios, percentages & per-PAX metrics FIRST!
  if (/\bebitda\s*margin\b/.test(l)) return { key: "ebitdaMarginPct", priority: 10 };
  if (/\b(realized|average|blended|total|aeronautical|commercial|non[-\s]?aero(?:nautical)?)\s*(?:airport\s*|terminal\s*)?(?:rev(?:enue)?|spend|yield|fee)\s*(?:per\s*(?:pax|passenger|enplanement)|\/pax)\b|\b(?:rev(?:enue)?|spend)\s*(?:per\s*(?:pax|passenger)|\(?\s*(?:[$€£]|usd|eur|gbp)?\s*\/pax)/i.test(l)) {
    return { key: "realizedRevPerPax", priority: 10 };
  }
  if (!/\b(revolver|rcf|credit|liquidity|borrowing|line\s*of\s*credit|letter\s*of\s*credit|\bloc\b|facility\s*limit|debt|loan|bank|commitment|grant|funding|undrawn|capital|bond|note|tranche|equity|ebitda|dsra|cash)\b/.test(l)) {
    if (/\b(terminal|airport|gate|runway|passenger\s*capacity)\s*(?:utilization|utilisation|occupancy)\b/.test(l)) {
      return { key: "terminalUtilizationPct", priority: 10 };
    }
  }
  if (new RegExp(`\\b(o&d|o\\s*&\\s*d|origin[-\\s]?destination)\\s*(?:(?:traffic|passenger|pax)\\s*)*${PCT_SFX}`, "i").test(l)) {
    return { key: "odTrafficSharePct", priority: 10 };
  }
  if (new RegExp(`\\b(non[-\\s]?aeronautical|non[-\\s]?aero|commercial)\\s*(?:(?:commercial|retail|rev(?:enue)?)\\s*)*${PCT_SFX}`, "i").test(l)) {
    return { key: "nonAeroSharePct", priority: 10 };
  }
  if (/\b(ltc|loan[-\s]?to[-\s]?cost|debt[-\s]?to[-\s]?(?:capex|rab))\b/.test(l)) return { key: "ltcPct", priority: 10 };
  if (!/\b(?:non|sub|ex|no|below|not|without|excluding|less|unrated|nr)[-\s]*(?:ig|investment[-\s]*grade)\b/.test(l)) {
    if (new RegExp(`(?<![a-z-])(?:ig|investment[-\\s]?grade)\\s*(?:(?:airline|carrier|tenant|anchor|customer|counterpart(?:y|ies))s?\\s*)*${PCT_SFX}`, "i").test(l)) {
      return { key: "igCarrierSharePct", priority: 10 };
    }
  }
  if (new RegExp(`\\b(max|top(?:[-\\s]?1)?|largest|single|hub)\\s*(?:(?:airline|carrier|tenant|anchor|customer|counterpart(?:y|ies))s?\\s*)+(?:concentration|exposure|${PCT_SFX})`, "i").test(l)) {
    return { key: "maxCarrierSharePct", priority: 10 };
  }

  // Coverage & Tenor
  if (/\b(dscr|debt\s*service\s*coverage)\b/.test(l)) return { key: "dscr", priority: 10 };
  if (/\b(llcr|loan\s*life\s*coverage)\b/.test(l)) return { key: "llcr", priority: 10 };
  if (
    /\b(?:dsra|debt\s*service\s*reserve)(?:\s+(?:account|coverage|balance))?[\s(-]*(?:runway|months?|mos\.?|years?|yrs?|coverage\s*months?)\b/.test(l) ||
    (/\b(?:dsra|debt\s*service\s*reserve)\b/.test(l) && /\b(?:months?|mos\.?|years?|yrs?)\b/.test(u) && !/[$€£¥₹₩]/.test(u))
  ) {
    return { key: "dsraMonths", priority: 10 };
  }
  if (/\b(dsra|debt\s*service\s*reserve\s*(?:account|balance|funded)?)\b/.test(l)) return { key: "dsraBalance", priority: 9 };
  if (!/\b(maturity\s*year|expiry\s*year|date|fee|royalty|cost|expense)\b/.test(l) && /\b(airport\s*concession|terminal\s*concession|aviation\s*concession|ppp\s*concession|concession)\s*(?:(?:remaining\s*)?(?:life|tenor|term|maturity|\(?\s*(?:years?|yrs?|months?|mos\.?)\s*\)?))\b/.test(l)) {
    return { key: "concessionLifeYrs", priority: 10 };
  }
  if (!/\b(maturity\s*year|expiry\s*year|year|date)\b/.test(l) && /\b(debt|senior\s*debt|loan|facility|bond|tranche)\s*(?:remaining\s*)?(?:tenor|term|maturity)\b/.test(l)) {
    return { key: "debtTenorYrs", priority: 10 };
  }
  if (!/\b(maturity\s*year|expiry\s*year|year|date)\b/.test(l) && /\b(aula|airline\s*(?:use[-\s]?and[-\s]?lease|lease)|terminal\s*lease)\s*(?:(?:agreement|contract)\s*)?(?:walt|weighted\s*avg\s*(?:life|term)|tenor|term)\b|\bwalt\b/.test(l)) {
    return { key: "aulaWaltYrs", priority: 10 };
  }

  // Airport & Terminal Physical Specs
  if (!/\b(rev(?:enue)?|capex|cost|expense|fee|tariff|rate|share|pct|percent|%)\b/.test(l)) {
    if (/\b(contact\s*gates?|boarding\s*gates?|airport\s*gates?|aircraft\s*stands?)\s*(?:count|installed|units|number)?\b|\bnumber\s*of\s*(?:contact\s*)?gates?\b/.test(l)) {
      return { key: "contactGatesCount", priority: 10 };
    }
    if (!/\b(cash\s*machines?|bank|branch|teller|dispens\w*|kiosk|pos|retail\s*bank)\b/.test(l) && /\b(air\s*transport\s*movements?|\batms?\b|annual\s*(?:aircraft|flight)\s*movements?)\b/.test(l)) {
      return { key: "airTransportMovements", priority: 10 };
    }
    if (/\b(terminal\s*design|design\s*annual|passenger|airport|terminal)\s*(?:passenger\s*|pax\s*|mppa\s*)?capacity\b/.test(l)) {
      return { key: "designCapacityPax", priority: 10 };
    }
    if (/\b(annual\s*)?(?:total\s*|enplaned\s*|airport\s*|terminal\s*)?(?:passengers?|enplanements?|\bpax\b(?:\s*traffic|\s*volume)?)\b/.test(l)) {
      return { key: "annualPassengers", priority: 10 };
    }
  }

  // Revenue Stack
  if (!SLASH_RATIO_RE.test(l) && !/\b(per\s*pax|per\s*passenger|per\s*enplanement|share|pct|percent|growth|deferred|multiple|ratio)\b|%|\bev\b/i.test(l)) {
    if (/\btotal\s+(?:airport\s*|terminal\s*|aviation\s*|project\s*|gross\s*|net\s*|operating\s*)?rev(?:enue|enues)\b/.test(l)) return { key: "totalRevenue", priority: 10 };
    if (!/\bnon[-\s]?aero/.test(l) && /\b(aeronautical|aero\s*(?:landing|pax)|landing\s*(?:&|and)\s*passenger\s*fees?|pax\s*service\s*charge)\s*(?:(?:\/|&|and)\s*(?:landing|passenger|fees?|charges?)\s*)?rev(?:enue)?\b/.test(l)) return { key: "aeronauticalRevenue", priority: 10 };
    if (/\b(retail|duty[-\s]?free|f&b|food\s*(?:&|and)\s*beverage|commercial\s*concessions?|non[-\s]?aero(?:nautical)?\s*retail)\s*(?:(?:\/|&|and)\s*(?:duty[-\s]?free|retail|f&b|commercial)\s*)?rev(?:enue)?\b/.test(l)) return { key: "retailDutyFreeRevenue", priority: 10 };
    if (/\b(non[-\s]?aeronautical|non[-\s]?aero|commercial)\s*rev(?:enue)?\b/.test(l)) return { key: "retailDutyFreeRevenue", priority: 8 };
    if (/\b(parking|car\s*park|ground\s*(?:access|transport)|rental\s*car)\s*(?:(?:\/|&|and)\s*(?:ground\s*(?:access|transport)|parking|car\s*park)\s*)?rev(?:enue)?\b/.test(l)) return { key: "parkingGroundAccessRevenue", priority: 10 };
    if (/\b(cargo|air\s*cargo|airport\s*real\s*estate|property\s*(?:&|and)\s*cargo|lounge|advertising)\s*(?:(?:\/|&|and)\s*(?:real\s*estate|property|cargo|lounge)\s*)?rev(?:enue)?\b/.test(l)) return { key: "cargoRealEstateRevenue", priority: 10 };
    if (/\b(?:airport|terminal|project|operating|gross|net)\s*rev(?:enue|enues)\b/.test(l)) return { key: "totalRevenue", priority: 9 };
  }

  // OpEx, EBITDA & CFADS
  if (!RATIO_GUARD_RE.test(l)) {
    if (/\btotal\s+(?:airport\s*|terminal\s*|project\s*)?(?:operating\s*(?:expenses?|costs?)|opex)\b/.test(l)) return { key: "totalOpex", priority: 10 };
    if (!/\bcapex\b/.test(l) && /\b(concession|airport\s*authority|authority\s*rev(?:enue)?[-\s]?share|ground\s*lease)\s*(?:(?:\/|&|and)\s*(?:authority|royalty|rev(?:enue)?[-\s]?share)\s*)?(?:fee|fees|royalty|rent|cost|expense|opex)\b/.test(l)) return { key: "concessionAuthorityFee", priority: 10 };
    if (!/\bcapex\b/.test(l) && /\b(airport|terminal|airside|aviation)\s*(?:(?:\/|&|and)\s*(?:security|ops|operations|staff|passenger)\s*)?(?:operations?|ops|security|staff|labor|payroll)\s*(?:cost|costs|expense|opex)?\b/.test(l)) return { key: "terminalOpsSecurityExpense", priority: 10 };
    if (!/\bcapex\b/.test(l) && /\b(runway|airside|terminal|baggage|bhs|airport)\s*(?:(?:\/|&|and)\s*(?:utilities|maintenance|power|hvac)\s*)?(?:maintenance|o&m|o\s*&\s*m|utilities|repairs?|expense|cost|opex)\b/.test(l)) return { key: "maintenanceUtilitiesExpense", priority: 10 };
    if (!/\b(capex|headcount|fte)\b/.test(l) && /\b(g&a|g\s*&\s*a|general\s*(?:&|and)\s*admin|insurance|admin(?:istrative)?)\s*(?:expense|cost|opex)\b/.test(l)) return { key: "gaExpense", priority: 9 };
    if (/\b(?:operating\s*(?:expenses?|costs?)|opex)\b/.test(l)) return { key: "totalOpex", priority: 9 };
    if (!/\b(debt|availability|coverage|headroom)\b/.test(l) && /\b(adjusted\s*|project\s*|airport\s*|operating\s*)?ebitda\b/.test(l)) return { key: "ebitda", priority: 10 };
    if (/\b(runway\s*(?:resurfacing|maintenance)|major\s*(?:overhaul|maintenance)|maintenance\s*(?:capex|reserve)|sustaining\s*capex|lifecycle\s*capex)\b/.test(l)) return { key: "runwayMaintenanceCapex", priority: 10 };
    if (/\b(cash\s*tax(?:es)?|income\s*tax(?:es)?|tax\s*paid)\b/.test(l)) return { key: "cashTaxes", priority: 9 };
    if (!/\bdebt\s*service\b/.test(l) && /\b(cfads|cash\s*flow\s*available\s*for\s*debt\s*service)\b/.test(l)) return { key: "cfads", priority: 10 };
  }

  // CapEx & Debt
  if (!RATIO_GUARD_RE.test(l)) {
    if (/\b(terminal\s*(?:(?:building|construction|concourse|expansion)\s*)?|concourse\s*)capex\b/.test(l)) return { key: "terminalBuildingCapex", priority: 10 };
    if (/\b(runway|apron|taxiway|airside|pavement)\s*(?:(?:\/|&|and)\s*(?:apron|taxiway|airside|runway)\s*)?capex\b/.test(l)) return { key: "runwayAirsideCapex", priority: 10 };
    if (/\b(baggage|bhs|jetbridge|boarding\s*bridge|security\s*screening|it\s*systems?)\s*(?:(?:\/|&|and)\s*(?:jetbridge|bhs|baggage|security)\s*)?capex\b/.test(l)) return { key: "baggageJetbridgeCapex", priority: 10 };
    if (/\btotal\s+(?:project\s*|development\s*|initial\s*|construction\s*|airport\s*)?capex\b|\btotal\s*project\s*cost\b/.test(l)) return { key: "totalProjectCapex", priority: 10 };
    if (/\b(?:project\s*|development\s*|initial\s*|construction\s*|airport\s*)?capex\b/.test(l)) return { key: "totalProjectCapex", priority: 8 };
  }
  if (!RATIO_GUARD_RE.test(l) && /\b(?:annual\s*|total\s*|senior\s*|project\s*)?debt\s*service\b|\bp&i\s*debt\s*service\b/.test(l)) return { key: "annualDebtService", priority: 10 };
  if (!/%|\b(rate|spread|coupon|yield|interest|amort\w*|fee|ebitda|pct|percent|multiple|ratio)\b/.test(l) && !SLASH_RATIO_RE.test(l) && /\b(senior\s*(?:secured\s*)?debt|project\s*debt|term\s*loan|total\s*debt|senior\s*notes|airport\s*bonds?|pab\s*bonds?|bonds?\s*outstanding)\b(?!\s*service)/.test(l)) {
    return { key: "seniorDebt", priority: 9 };
  }

  return null;
}

function applyAirportUnitConversion(key: MetricKey, rawVal: number, label: string, unitHint: string, sheetScale: number, alreadyScaled = false): number {
  const lbl = label.toLowerCase();
  const u = unitHint.toLowerCase();
  const ctx = `${lbl} ${u}`;
  const ISO_LIST = "usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|sek|nok|dkk|nzd|mxn|brl|krw|zar|aed|pln|twd";
  if (MONETARY_KEYS.has(key)) {
    if (alreadyScaled) return rawVal;
    const explicitScale = detectUnitScaleFromBanner(ctx);
    if (explicitScale !== 1) return rawVal * explicitScale;
    if (new RegExp(`(?:(?:us\\$|c\\$|a\\$|nz\\$|hk\\$|s\\$|mx\\$|r\\$|nt\\$|[$€£¥₹₩])\\s*(?:bn|b|billions?)|(?:${ISO_LIST})\\s+(?:bn|b|billions?)|\\b(?:bn|billions?)\\b)(?=$|[\\s)/,])`, "i").test(ctx)) return rawVal * 1e9;
    if (new RegExp(`(?:(?:us\\$|c\\$|a\\$|nz\\$|hk\\$|s\\$|mx\\$|r\\$|nt\\$|[$€£¥₹₩])\\s*(?:mm|mn|m|millions?)|(?:${ISO_LIST})\\s+(?:mm|mn|m|millions?)|\\b(?:mm|mn|millions?)\\b)(?=$|[\\s)/,])`, "i").test(ctx)) return rawVal * 1e6;
    if (new RegExp(`(?:(?:us\\$|c\\$|a\\$|nz\\$|hk\\$|s\\$|mx\\$|r\\$|nt\\$|[$€£¥₹₩])\\s*(?:k|'?000s?|thousands?)|(?:${ISO_LIST})\\s+(?:k|'?000s?|thousands?)|(?<![\\d.,])(?:'000s?|000s)\\b|\\bthousands?\\b)(?=$|[\\s)/,])`, "i").test(ctx)) return rawVal * 1e3;
    return rawVal * sheetScale;
  }
  if (key === "designCapacityPax" || key === "annualPassengers") {
    if (/\b(?:mppa|m\s*pax|million\s*(?:pax|passengers?)|mpax)\b|\(\s*(?:mppa|m\s*pax|m)\s*\)/i.test(ctx)) return rawVal * 1e6;
    if (/\b(?:k\s*pax|thousand\s*(?:pax|passengers?)|kpax|000\s*pax)\b|\(\s*(?:k\s*pax|k)\s*\)/i.test(ctx)) return rawVal * 1e3;
    return rawVal;
  }
  if (key === "airTransportMovements") {
    if (/\b(?:k\s*atms?|thousands?)\b|\(\s*k\s*\)/i.test(ctx)) return rawVal * 1e3;
    return rawVal;
  }
  if (key === "dsraMonths") {
    if (/\b(?:years?|yrs?)\b/i.test(ctx) && !/\b(?:months?|mos\.?)\b/i.test(ctx)) return rawVal * 12;
    return rawVal;
  }
  if (key === "concessionLifeYrs" || key === "debtTenorYrs" || key === "aulaWaltYrs") {
    if (/\b(?:months?|mos\.?)\b/i.test(ctx) && !/\b(?:years?|yrs?)\b/i.test(ctx)) return rawVal / 12;
    return rawVal;
  }
  return rawVal;
}

function fmtMoney(val: number, ccy: string): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const neg = val < 0;
  const abs = Math.abs(val);
  const sign = neg ? "-" : "";
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(0)}`;
}

function fmtPax(val: number): string {
  if (Math.abs(val) >= 1e6) return `${(val / 1e6).toFixed(2)}M PAX`;
  if (Math.abs(val) >= 1e3) return `${(val / 1e3).toFixed(0)}k PAX`;
  return `${Math.round(val).toLocaleString("en-US")} PAX`;
}

function recordMetric(
  state: AirportExtractedState,
  key: MetricKey,
  value: number,
  ref: AirportCellRef,
  isSummarySheet: boolean,
  priority: number,
): boolean {
  if (!Number.isFinite(value)) return false;
  const existing = state[key];
  if (!existing) {
    state[key] = { value, ref, isSummarySheet, priority };
    return true;
  }
  if ((isSummarySheet && !existing.isSummarySheet) || (isSummarySheet === existing.isSummarySheet && priority > existing.priority)) {
    state[key] = { value, ref, isSummarySheet, priority };
    return true;
  }
  return false;
}

function detectHubType(text: string): AirportMetrics["hubType"] {
  if (/\b(passenger\s*terminal\s*ppp|new\s*terminal\s*one|terminal\s*b\s*ppp|terminal\s*concession)\b/i.test(text)) return "PASSENGER_TERMINAL_PPP";
  if (/\b(international\s*hub|heathrow|changi|schiphol|fraport|groupe\s*adp|dubai\s*international)\b/i.test(text)) return "INTERNATIONAL_HUB";
  if (/\b(o&d\s*gateway|sydney\s*airport|aena|gatwick|commercial\s*airport|airport\s*concession)\b/i.test(text)) return "OD_GATEWAY";
  if (/\b(regional\s*airport|domestic\s*airport)\b/i.test(text)) return "REGIONAL_AIRPORT";
  return "UNKNOWN";
}

function normalizeMultiCcyNumericText(trimmed: string): string {
  let s = trimmed.replace(/(?<![A-Za-z])(?:US|NZ|HK|MX|NT|[ACSR])\$/gi, "$");
  s = s.replace(
    /^([+-]?\s*\(?)\s*(?:NOK|SEK|DKK|AED|PLN|TWD|KRW|INR|ZAR|BRL|MXN|SGD|HKD|NZD|CNY|JPY|CHF|CAD|AUD|USD|EUR|GBP)\s+(?=[+-]?\(?\d)/i,
    "$1",
  );
  s = s.replace(/^([+-]?\s*\(?)\s*(?:zł|kr|CN¥|RMB|₹|₩)\s*(?=[+-]?\(?\d)/i, "$1");
  s = s.replace(/^-\s*\(\s*([^()]+)\s*\)$/, "-$1");
  return s.trim();
}

function getNumericCellValue(cell: XlsxCellModel): { value: number; alreadyScaled: boolean; rawStr?: string } | null {
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return { value: v, alreadyScaled: false };
  if (typeof v === "string") {
    const trimmed = cleanText(v);
    if (!trimmed || /^#/.test(trimmed)) return null;
    const p = parseFinancialNumber(trimmed) ?? parseFinancialNumber(normalizeMultiCcyNumericText(trimmed));
    if (p !== null) {
      const n = Number(p.valueMicro) / 1_000_000;
      if (Number.isFinite(n)) return { value: n, alreadyScaled: p.scaleMultiplier > 1n, rawStr: trimmed };
    }
  }
  return null;
}

function extractFromXlsx(wb: XlsxWorkbookModel, opts: AirportAuditOptions): AirportExtractedState {
  const state: AirportExtractedState = {
    carriers: [],
    negativeFindings: [],
    warnings: [],
    currency: opts.currency && VALID_CCYS.has(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : "USD",
    currencyExplicit: Boolean(opts.currency && VALID_CCYS.has(opts.currency.toUpperCase())),
    periodLabel: "Current Period",
    formulaErrorCount: 0,
    staleCacheCount: 0,
    formulaErrorRefs: [],
    staleCacheRefs: [],
    airportEvidenceScore: 0,
  };

  let fullBannerText = "";
  const carrierSummaryMap = new Map<string, boolean>();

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
        (typeof effVal === "string" && /^#(REF|DIV\/0|VALUE|NAME\?|N\/A|NUM|NULL|SPILL|CALC|FIELD|BLOCKED|CONNECT|BUSY|UNKNOWN)!?$/i.test(effVal.trim())) ||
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

    const getCellStr = (cell?: XlsxCellModel): string => {
      if (!cell) return "";
      const eff = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
      return typeof eff === "string" ? cleanText(eff) : "";
    };
    const pushNegUnique = (label: string, value: number, ref: AirportCellRef) => {
      if (!state.negativeFindings.some((f) => f.ref.sheet === ref.sheet && f.ref.address === ref.address)) {
        state.negativeFindings.push({ label, value, ref });
      }
    };

    let sheetScale = 1;
    for (let r = 1; r <= Math.min(8, maxRow); r++) {
      const cells = rowsMap.get(r);
      if (!cells) continue;
      for (const c of cells) {
        const txt = getCellStr(c);
        if (!txt) {
          if (!state.currencyExplicit && c.numFmt) {
            const det = detectCurrencyFromText(c.numFmt);
            if (det) { state.currency = det; state.currencyExplicit = true; }
          }
          continue;
        }
        fullBannerText += " " + txt;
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
        if (NON_AIRPORT_DOMAIN_RE.test(txt) || NEGATED_AIRPORT_RE.test(txt)) {
          state.nonAirportDomainPenalty = true;
          continue;
        }
        const rowRightNum = cells.find((rc) => rc.col > c.col && getNumericCellValue(rc) !== null);
        const isZeroGateBannerCell =
          /\b(?:contact\s*gates?|air\s*transport\s*movements?)\b/i.test(txt) &&
          rowRightNum !== undefined &&
          getNumericCellValue(rowRightNum)?.value === 0;
        if (AIRPORT_ANCHOR_RE.test(txt) && !isZeroGateBannerCell) state.airportEvidenceScore += 3;
      }
    }
    if (AIRPORT_ANCHOR_RE.test(sheet.name) && !NEGATED_AIRPORT_RE.test(sheet.name)) state.airportEvidenceScore += 2;
    fullBannerText += " " + sheet.name;

    // Anchor Airline / Carrier Schedule Detection
    let carrierHeaderRow = -1;
    let carrierCol = -1;
    let ratingCol = -1;
    let paxCol = -1;
    let revCol = -1;
    let shareCol = -1;

    for (let r = 1; r <= maxRow; r++) {
      const cells = rowsMap.get(r);
      if (!cells || cells.length < 2) continue;
      let tmpCar = -1, tmpRat = -1, tmpPax = -1, tmpRev = -1, tmpSh = -1;
      for (const c of cells) {
        const s = getCellStr(c).toLowerCase();
        if (!s) continue;
        if (/\b(airline|anchor\s*carrier|carrier|signatory\s*airline|tenant\s*airline|counterparty|customer)\b/.test(s) && !/\b(share|pct|%|rating|rev|pax|passenger)\b/.test(s)) tmpCar = c.col;
        else if (/\b(credit\s*rating|rating|s&p|moody|fitch|ig\s*status)\b/.test(s)) tmpRat = c.col;
        else if (/\b(enplaned\s*pax|passengers?|pax|enplanements?|mppa)\b/.test(s) && !/\b(rev|fee|share|pct|%)\b/.test(s)) tmpPax = c.col;
        else if (/\b(annual\s*rev|revenue|aero\s*rev|aula\s*rev)\b/.test(s) && !/\b(share|pct|%)\b/.test(s)) tmpRev = c.col;
        else if (/\b(share|%|pct|weight|mix|allocation)\b/.test(s) || /\(\s*%\s*\)/.test(s)) tmpSh = c.col;
      }
      if (tmpCar > 0 && (tmpRat > 0 || tmpPax > 0 || tmpRev > 0 || tmpSh > 0)) {
        carrierHeaderRow = r;
        carrierCol = tmpCar;
        ratingCol = tmpRat;
        paxCol = tmpPax;
        revCol = tmpRev;
        shareCol = tmpSh;
        break;
      }
    }

    let carrierEndRow = carrierHeaderRow;
    if (carrierHeaderRow > 0) {
      const sheetCarrierStartIdx = state.carriers.length;
      const hdrCells = rowsMap.get(carrierHeaderRow) ?? [];
      const paxHdrStr = getCellStr(hdrCells.find((c) => c.col === paxCol));
      const revHdrStr = getCellStr(hdrCells.find((c) => c.col === revCol));
      const revColScale = detectUnitScaleFromBanner(revHdrStr) !== 1 ? detectUnitScaleFromBanner(revHdrStr) : sheetScale;
      const paxMul = /\b(?:mppa|m\s*pax|million|mpax)\b|\b(?:pax|passengers?)\s*\(\s*m\s*\)/i.test(paxHdrStr)
        ? 1e6
        : /\b(?:k\s*pax|thousand|kpax)\b|\b(?:pax|passengers?)\s*\(\s*k\s*\)/i.test(paxHdrStr)
          ? 1e3
          : 1;
      for (let r = carrierHeaderRow + 1; r <= maxRow; r++) {
        const cells = rowsMap.get(r);
        if (!cells || cells.length === 0) {
          if (r > carrierHeaderRow + 1) break;
          continue;
        }
        const nameCell = cells.find((c) => c.col === carrierCol);
        const nameStr = getCellStr(nameCell);
        if (!nameStr || /^(?:total|subtotal|sum|portfolio\s*total|weighted\s*average|average|notes?)\b/i.test(nameStr)) {
          if (nameStr && /^(?:total|subtotal|sum|portfolio\s*total)\b/i.test(nameStr)) {
            carrierEndRow = r;
            break;
          }
          continue;
        }
        const ratCell = ratingCol > 0 ? cells.find((c) => c.col === ratingCol) : undefined;
        const paxCell = paxCol > 0 ? cells.find((c) => c.col === paxCol) : undefined;
        const revCell = revCol > 0 ? cells.find((c) => c.col === revCol) : undefined;
        const shCell = shareCol > 0 ? cells.find((c) => c.col === shareCol) : undefined;

        const ratStr = getCellStr(ratCell);
        const ratInfo = ratStr ? classifyCreditRating(ratStr, false) : classifyCreditRating(nameStr, true);
        const paxNum = paxCell ? getNumericCellValue(paxCell) : null;
        const revNum = revCell ? getNumericCellValue(revCell) : null;
        const shNum = shCell ? getNumericCellValue(shCell) : null;

        if (!ratInfo.rating && paxNum === null && revNum === null && shNum === null) break;
        carrierEndRow = r;

        const refs: AirportCellRef[] = [];
        if (nameCell) refs.push({ sheet: sheet.name, address: nameCell.address, label: nameStr });
        const paxVal = paxNum !== null ? paxNum.value * paxMul : undefined;
        const revVal = revNum !== null ? (revNum.alreadyScaled ? revNum.value : revNum.value * revColScale) : undefined;
        const shVal = shNum !== null
          ? (isLiteralPercentFmt(shCell?.numFmt) || isTrueExcelPercentFmt(shCell?.numFmt) || (shNum.rawStr && /%/.test(shNum.rawStr))
              ? normalizePctValue(shNum.value, shCell?.numFmt, shNum.rawStr)
              : shNum.value)
          : undefined;

        const paxRef = paxCell ? { sheet: sheet.name, address: paxCell.address, label: `${nameStr} PAX` } : undefined;
        const revenueRef = revCell ? { sheet: sheet.name, address: revCell.address, label: `${nameStr} Rev` } : undefined;
        const shareRef = shCell ? { sheet: sheet.name, address: shCell.address, label: `${nameStr} Share` } : undefined;
        if (paxRef) refs.push(paxRef);
        if (revenueRef) refs.push(revenueRef);
        if (shareRef) refs.push(shareRef);

        if (paxVal !== undefined && paxVal < 0 && paxRef) pushNegUnique(`${nameStr} Enplaned PAX`, paxVal, paxRef);
        if (revVal !== undefined && revVal < 0 && revenueRef) pushNegUnique(`${nameStr} Annual Revenue`, revVal, revenueRef);
        if (shVal !== undefined && shVal < 0 && shareRef) pushNegUnique(`${nameStr} Share`, shVal, shareRef);

        const cleanName = nameStr.replace(/\s*\([^)]*\)\s*$/, "").trim() || nameStr;
        const dedupKey = cleanName.toLowerCase();
        const prevWasSum = carrierSummaryMap.get(dedupKey);
        if (prevWasSum === undefined) {
          carrierSummaryMap.set(dedupKey, isSummarySheet);
          state.carriers.push({
            carrier: cleanName,
            carrierGroup: normalizeCarrierGroup(cleanName),
            creditRating: ratInfo.rating,
            isInvestmentGrade: ratInfo.isIg,
            enplanedPax: paxVal,
            annualRevenue: revVal,
            sharePct: shVal,
            refs,
            paxRef,
            revenueRef,
            shareRef,
          });
        } else if (isSummarySheet && !prevWasSum) {
          carrierSummaryMap.set(dedupKey, true);
          const idx = state.carriers.findIndex((x) => x.carrier.toLowerCase() === dedupKey);
          if (idx >= 0) {
            state.carriers[idx] = {
              carrier: cleanName,
              carrierGroup: normalizeCarrierGroup(cleanName),
              creditRating: ratInfo.rating,
              isInvestmentGrade: ratInfo.isIg,
              enplanedPax: paxVal,
              annualRevenue: revVal,
              sharePct: shVal,
              refs,
              paxRef,
              revenueRef,
              shareRef,
            };
          }
        }
      }
      const sheetCarriers = state.carriers.slice(sheetCarrierStartIdx);
      if (sheetCarriers.length > 0) {
        const shVals = sheetCarriers.map((x) => x.sharePct).filter((x): x is number => x !== undefined && Number.isFinite(x));
        if (shVals.length > 0) {
          const sumRaw = shVals.reduce((a, b) => a + b, 0);
          const maxAbs = Math.max(...shVals.map(Math.abs));
          if (maxAbs <= 1.5 && Math.abs(sumRaw) > 0 && Math.abs(sumRaw) <= 2.5) {
            for (const x of sheetCarriers) {
              if (x.sharePct !== undefined) x.sharePct *= 100;
            }
          }
        }
      }
    }

    // KPI Row Extraction
    for (let r = 1; r <= maxRow; r++) {
      if (carrierHeaderRow > 0 && r >= carrierHeaderRow && r <= carrierEndRow) continue;
      const cells = rowsMap.get(r);
      if (!cells || cells.length < 2) continue;
      const sorted = [...cells].sort((a, b) => a.col - b.col);

      let labelCell: XlsxCellModel | undefined;
      for (const c of sorted) {
        const s = getCellStr(c);
        if (s && s.length >= 3 && !/^[+-]?[$€£¥₹₩]?\s*[\d,.\s]+%?$/.test(s)) {
          labelCell = c;
          break;
        }
      }
      if (!labelCell) continue;
      const labelText = getCellStr(labelCell);

      const rightCells = sorted.filter((c) => c.col > labelCell!.col);
      let unitHint = "";
      for (const rc of rightCells) {
        const s = getCellStr(rc);
        if (s && /^(?:pax|mppa|m\s*pax|k\s*pax|mpax|kpax|atms?|k\s*atms?|m\s*atms?|gates?|yrs?|years?|mos\.?|months?|%|\$|£|€|¥|₹|₩|kr|usd|eur|gbp|sgd|aed|hkd|aud|cad|nok|sek|dkk|chf|jpy|cny|nzd|zar|pln|brl|mxn|twd|krw|\$m|€m|£m|a\$m|\$\/pax|usd\/pax|eur\/pax)$/i.test(s)) {
          unitHint += " " + s;
        }
      }

      const classified = classifyMetricLabel(labelText, unitHint);

      let chosenCell: XlsxCellModel | undefined;
      let chosenNum: { value: number; alreadyScaled: boolean; rawStr?: string } | null = null;
      for (const rc of rightCells) {
        const num = getNumericCellValue(rc);
        if (num !== null) {
          chosenCell = rc;
          chosenNum = num;
          break;
        }
      }

      if (!NEGATED_AIRPORT_RE.test(labelText) && AIRPORT_ANCHOR_RE.test(labelText)) {
        const isZeroPhysRow =
          (classified?.key === "contactGatesCount" || classified?.key === "airTransportMovements") &&
          chosenNum !== null &&
          chosenNum.value === 0;
        if (!isZeroPhysRow) state.airportEvidenceScore += 2;
      }

      if (!classified || !chosenCell || chosenNum === null) continue;

      if (!state.currencyExplicit) {
        const det =
          (chosenNum.rawStr ? detectCurrencyFromText(chosenNum.rawStr) : undefined) ??
          (chosenCell.numFmt ? detectCurrencyFromText(chosenCell.numFmt) : undefined) ??
          detectCurrencyFromText(labelText);
        if (det) { state.currency = det; state.currencyExplicit = true; }
      }

      let finalVal = chosenNum.value;
      if (PCT_KEYS.has(classified.key)) {
        finalVal = normalizePctValue(finalVal, chosenCell.numFmt, chosenNum.rawStr);
      } else {
        finalVal = applyAirportUnitConversion(
          classified.key,
          finalVal,
          labelText,
          `${unitHint} ${chosenCell.numFmt ?? ""}`,
          sheetScale,
          chosenNum.alreadyScaled,
        );
      }

      const ref: AirportCellRef = { sheet: sheet.name, address: chosenCell.address, label: labelText };
      if (!SIGNED_ALLOWED_KEYS.has(classified.key) && finalVal < 0) {
        pushNegUnique(labelText, finalVal, ref);
      }
      if (classified.key === "retailDutyFreeRevenue" && /\b(duty[-\s]?free|non[-\s]?aero(?:nautical)?|airport\s*retail|terminal\s*retail)\b/i.test(labelText)) {
        state.retailDutyFreeExplicit = true;
      }
      if (classified.key === "nonAeroSharePct" && /\bnon[-\s]?aero(?:nautical)?\b/i.test(labelText)) {
        state.nonAeroExplicit = true;
      }
      const recorded = recordMetric(state, classified.key, finalVal, ref, isSummarySheet, classified.priority);
      if (recorded && classified.key === "realizedRevPerPax") {
        const ll = labelText.toLowerCase();
        state.realizedRevPerPaxScope = /\b(non[-\s]?aero(?:nautical)?|commercial|retail|duty[-\s]?free)\b/.test(ll)
          ? "commercial"
          : !/\bnon[-\s]?aero/.test(ll) && /\b(aeronautical|aero\b|landing)\b/.test(ll)
            ? "aero"
            : /\b(total|all[-\s]?in|blended|airport)\b/.test(ll)
              ? "total"
              : "ambiguous";
      }
    }
  }

  state.hubType = detectHubType(fullBannerText);
  return state;
}

function extractFromPdf(pdf: PdfExtractionResult, opts: AirportAuditOptions): AirportExtractedState {
  const state: AirportExtractedState = {
    carriers: [],
    negativeFindings: [],
    warnings: [...(pdf.warnings ?? [])],
    currency: opts.currency && VALID_CCYS.has(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : "USD",
    currencyExplicit: Boolean(opts.currency && VALID_CCYS.has(opts.currency.toUpperCase())),
    periodLabel: "Current Period",
    formulaErrorCount: 0,
    staleCacheCount: 0,
    formulaErrorRefs: [],
    staleCacheRefs: [],
    airportEvidenceScore: 0,
  };

  let allBanner = pdf.fileName || "";
  if (AIRPORT_ANCHOR_RE.test(allBanner) && !NEGATED_AIRPORT_RE.test(allBanner)) state.airportEvidenceScore += 2;

  const pushPdfNegUnique = (label: string, value: number, ref: AirportCellRef) => {
    if (!state.negativeFindings.some((f) => f.ref.sheet === ref.sheet && f.ref.address === ref.address)) {
      state.negativeFindings.push({ label, value, ref });
    }
  };

  for (const tbl of pdf.tables) {
    const tBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    allBanner += " " + tBanner;
    if (NON_AIRPORT_DOMAIN_RE.test(tBanner) || NEGATED_AIRPORT_RE.test(tBanner)) {
      state.nonAirportDomainPenalty = true;
    } else if (AIRPORT_ANCHOR_RE.test(tBanner)) {
      state.airportEvidenceScore += 3;
    }
    if (!state.currencyExplicit) {
      const det = detectCurrencyFromText(tBanner);
      if (det) { state.currency = det; state.currencyExplicit = true; }
    }
    if (state.periodLabel === "Current Period") {
      const pm = tBanner.match(DATE_HEADER_RE);
      if (pm) state.periodLabel = pm[1]!.trim();
    }

    const rawBs = Number(tbl.bannerScale ?? 1n);
    const bannerScale = rawBs > 1 ? rawBs : detectUnitScaleFromBanner(tBanner);
    const hdrs = (tbl.headers ?? []).map((h) => cleanText(h).toLowerCase());

    const isCarrierTable =
      hdrs.some((h) => /\b(airline|anchor\s*carrier|carrier|signatory|tenant\s*airline|counterparty|customer)\b/.test(h)) &&
      hdrs.some((h) => /\b(pax|passenger|enplanement|rev|revenue|share|%|rating)\b/.test(h));

    if (isCarrierTable) {
      const pdfCarrierStartIdx = state.carriers.length;
      const paxIdx = hdrs.findIndex((h) => /\b(enplaned\s*pax|passengers?|pax|enplanements?|mppa)\b/.test(h) && !/\b(rev|fee|share|%)\b/.test(h));
      const revIdx = hdrs.findIndex((h) => /\b(annual\s*rev|revenue|aero\s*rev|aula\s*rev)\b/.test(h) && !/\b(share|%|pct)\b/.test(h));
      const shIdx = hdrs.findIndex((h) => /\b(share|%|pct|mix|weight)\b/.test(h) || /\(\s*%\s*\)/.test(h));
      const paxMul =
        paxIdx >= 0 && /\b(?:mppa|m\s*pax|million|mpax)\b|\b(?:pax|passengers?)\s*\(\s*m\s*\)/i.test(hdrs[paxIdx]!)
          ? 1e6
          : paxIdx >= 0 && /\b(?:k\s*pax|thousand|kpax)\b|\b(?:pax|passengers?)\s*\(\s*k\s*\)/i.test(hdrs[paxIdx]!)
            ? 1e3
            : 1;
      const revHdrScale = revIdx >= 0 ? detectUnitScaleFromBanner(tbl.headers?.[revIdx] ?? "") : 1;

      for (const row of tbl.rows) {
        const lbl = cleanText(row.label);
        if (!lbl || /^(?:total|subtotal|sum|average)\b/i.test(lbl)) continue;
        const ratInfo = classifyCreditRating(lbl, true);
        const cleanName = lbl.replace(/\s*\([^)]*\)\s*$/, "").trim() || lbl;
        const refs: AirportCellRef[] = [{ sheet: `Page ${tbl.page}`, address: `R${row.rowIndex + 1}`, label: cleanName }];
        let paxVal: number | undefined;
        let revVal: number | undefined;
        let shVal: number | undefined;
        let shWasExplicitPct = false;

        for (const c of row.cells) {
          const v = Number(c.parsed.valueMicro) / 1_000_000;
          if (!Number.isFinite(v)) continue;
          const ch = cleanText(c.colHeader).toLowerCase();
          const cRef: AirportCellRef = { sheet: `Page ${tbl.page}`, address: `R${row.rowIndex + 1}C${c.colIndex + 1}`, label: `${cleanName} ${c.colHeader}` };
          if (c.colIndex === shIdx || c.parsed.isPercent || /\b(share|%|pct)\b/.test(ch)) {
            shWasExplicitPct = Boolean(c.parsed.isPercent || /%/.test(c.rawText));
            shVal = v;
            if (shVal < 0) pushPdfNegUnique(`${cleanName} Share`, shVal, cRef);
          } else if (c.colIndex === revIdx || /\b(rev|revenue)\b/.test(ch)) {
            const cScale = detectUnitScaleFromBanner(c.colHeader) !== 1 ? detectUnitScaleFromBanner(c.colHeader) : revHdrScale !== 1 ? revHdrScale : bannerScale;
            revVal = c.parsed.scaleMultiplier > 1n ? v : v * cScale;
            if (revVal < 0) pushPdfNegUnique(`${cleanName} Annual Revenue`, revVal, cRef);
          } else if (c.colIndex === paxIdx || /\b(pax|passenger|enplanement)\b/.test(ch)) {
            paxVal = v * paxMul;
            if (paxVal < 0) pushPdfNegUnique(`${cleanName} Enplaned PAX`, paxVal, cRef);
          }
        }
        state.carriers.push({
          carrier: cleanName,
          carrierGroup: normalizeCarrierGroup(cleanName),
          creditRating: ratInfo.rating,
          isInvestmentGrade: ratInfo.isIg,
          enplanedPax: paxVal,
          annualRevenue: revVal,
          sharePct: shVal,
          refs,
        });
        void shWasExplicitPct;
      }
      // RT204-07: Column-wide decimal share normalization for PDF carrier tables
      const pdfCarriers = state.carriers.slice(pdfCarrierStartIdx);
      const pdfShVals = pdfCarriers.map((x) => x.sharePct).filter((x): x is number => x !== undefined && Number.isFinite(x));
      if (pdfShVals.length > 0) {
        const sumRaw = pdfShVals.reduce((a, b) => a + b, 0);
        const maxAbs = Math.max(...pdfShVals.map(Math.abs));
        if (maxAbs <= 1.5 && Math.abs(sumRaw) > 0 && Math.abs(sumRaw) <= 2.5) {
          for (const x of pdfCarriers) {
            if (x.sharePct !== undefined) x.sharePct *= 100;
          }
        }
      }
      continue;
    }

    // RT204-07: Detect ascending period headers (e.g. FY2024, FY2025) so multi-period PDF tables select the LATEST period column!
    const periodYears = (tbl.headers ?? []).map((h) => {
      const m = h.match(/\b(20\d{2})\b/);
      return m ? Number(m[1]) : -1;
    });
    let bestPeriodColIdx = -1;
    let bestPeriodYr = -1;
    for (let hi = 0; hi < periodYears.length; hi++) {
      if (periodYears[hi]! >= bestPeriodYr && periodYears[hi]! > 0) {
        bestPeriodYr = periodYears[hi]!;
        bestPeriodColIdx = hi;
      }
    }

    for (const row of tbl.rows) {
      const lbl = cleanText(row.label);
      if (!lbl || row.cells.length === 0) continue;
      if (!NEGATED_AIRPORT_RE.test(lbl) && AIRPORT_ANCHOR_RE.test(lbl)) state.airportEvidenceScore += 2;
      const classified = classifyMetricLabel(lbl);
      if (!classified) continue;

      const cell =
        (bestPeriodColIdx >= 0 ? row.cells.find((c) => c.colIndex === bestPeriodColIdx) : undefined) ??
        row.cells[row.cells.length - 1]!;
      const rawV = Number(cell.parsed.valueMicro) / 1_000_000;
      if (!Number.isFinite(rawV)) continue;

      if (!state.currencyExplicit) {
        const det = detectCurrencyFromText(cell.rawText) ?? detectCurrencyFromText(lbl);
        if (det) { state.currency = det; state.currencyExplicit = true; }
      }
      const alreadyScaled = cell.parsed.scaleMultiplier > 1n || Number(cell.appliedScale ?? 1n) > 1;
      let finalVal = rawV;
      if (PCT_KEYS.has(classified.key)) {
        finalVal = cell.parsed.isPercent ? rawV : normalizePctValue(rawV, undefined, cell.rawText);
      } else {
        finalVal = applyAirportUnitConversion(classified.key, rawV, lbl, cell.colHeader, bannerScale, alreadyScaled);
      }
      const ref: AirportCellRef = { sheet: `Page ${tbl.page}`, address: `R${row.rowIndex + 1}C${cell.colIndex + 1}`, label: lbl };
      if (!SIGNED_ALLOWED_KEYS.has(classified.key) && finalVal < 0) {
        pushPdfNegUnique(lbl, finalVal, ref);
      }
      if (classified.key === "retailDutyFreeRevenue" && /\b(duty[-\s]?free|non[-\s]?aero(?:nautical)?|airport\s*retail|terminal\s*retail)\b/i.test(lbl)) {
        state.retailDutyFreeExplicit = true;
      }
      if (classified.key === "nonAeroSharePct" && /\bnon[-\s]?aero(?:nautical)?\b/i.test(lbl)) {
        state.nonAeroExplicit = true;
      }
      const recorded = recordMetric(state, classified.key, finalVal, ref, true, classified.priority);
      if (recorded && classified.key === "realizedRevPerPax") {
        const ll = lbl.toLowerCase();
        state.realizedRevPerPaxScope = /\b(non[-\s]?aero(?:nautical)?|commercial|retail|duty[-\s]?free)\b/.test(ll)
          ? "commercial"
          : !/\bnon[-\s]?aero/.test(ll) && /\b(aeronautical|aero\b|landing)\b/.test(ll)
            ? "aero"
            : /\b(total|all[-\s]?in|blended|airport)\b/.test(ll)
              ? "total"
              : "ambiguous";
      }
    }
  }

  for (const nc of pdf.narrativeClaims ?? []) {
    const txt = nc.contextSnippet ?? "";
    if (!NEGATED_AIRPORT_RE.test(txt) && AIRPORT_ANCHOR_RE.test(txt)) state.airportEvidenceScore += 2;
  }

  state.hubType = detectHubType(allBanner);
  return state;
}

function evaluateAirport(
  state: AirportExtractedState,
  sourceName: string,
  sourceType: "xlsx" | "pdf",
  opts: AirportAuditOptions,
): AirportAuditReport {
  const minUtil = opts.minUtilizationPct ?? 65.0;
  const failUtil = opts.failUtilizationPct ?? Math.min(45.0, minUtil);
  const minOd = opts.minOdSharePct ?? 55.0;
  const failOd = opts.failOdSharePct ?? Math.min(30.0, minOd);
  const minNonAero = opts.minNonAeroSharePct ?? 35.0;
  const failNonAero = opts.failNonAeroSharePct ?? Math.min(18.0, minNonAero);
  const minEbitdaMargin = opts.minEbitdaMarginPct ?? 50.0;
  const failEbitdaMargin = opts.failEbitdaMarginPct ?? Math.min(30.0, minEbitdaMargin);
  const maxLtc = opts.maxLtcPct ?? 65.0;
  const failLtc = opts.failLtcPct ?? Math.max(75.0, maxLtc);
  const minDscr = opts.minDscr ?? 1.40;
  const failDscr = opts.failDscr ?? Math.min(1.15, minDscr);
  const minLlcr = opts.minLlcr ?? 1.50;
  const failLlcr = opts.failLlcr ?? Math.min(1.25, minLlcr);
  const minDsraMonths = opts.minDsraMonths ?? 6.0;
  const failDsraMonths = opts.failDsraMonths ?? Math.min(3.0, minDsraMonths);
  const minConcBuf = opts.minConcessionBufferYrs ?? 7.0;
  const minWalt = opts.minAulaWaltYrs ?? 7.0;
  const failWalt = opts.failAulaWaltYrs ?? Math.min(3.0, minWalt);
  const minIg = opts.minIgCarrierSharePct ?? 60.0;
  const failIg = opts.failIgCarrierSharePct ?? Math.min(30.0, minIg);
  const maxCar = opts.maxCarrierSharePct ?? 45.0;
  const failCar = opts.failCarrierSharePct ?? Math.max(65.0, maxCar);
  const materiality = opts.materiality ?? 50_000;
  const ccy = state.currency;

  const v = (k: MetricKey): number | undefined => state[k]?.value;
  const refOf = (...keys: MetricKey[]): AirportCellRef[] =>
    keys.map((k) => state[k]?.ref).filter((r): r is AirportCellRef => Boolean(r));

  const checks: AirportCheck[] = [];
  const warnings = [...state.warnings];

  const capPaxVal = v("designCapacityPax");
  const paxVal = v("annualPassengers");
  const utilVal =
    v("terminalUtilizationPct") ??
    (capPaxVal !== undefined && paxVal !== undefined && capPaxVal > 0 ? (paxVal / capPaxVal) * 100 : undefined);

  const totalRevVal = v("totalRevenue");
  const nonAeroSum =
    (v("retailDutyFreeRevenue") ?? 0) + (v("parkingGroundAccessRevenue") ?? 0) + (v("cargoRealEstateRevenue") ?? 0);
  const hasAnyNonAero =
    v("retailDutyFreeRevenue") !== undefined || v("parkingGroundAccessRevenue") !== undefined || v("cargoRealEstateRevenue") !== undefined;
  const nonAeroShareVal =
    v("nonAeroSharePct") ??
    (hasAnyNonAero && totalRevVal !== undefined && totalRevVal > 0 ? (nonAeroSum / totalRevVal) * 100 : undefined);

  const ebitdaVal =
    v("ebitda") ??
    (totalRevVal !== undefined && v("totalOpex") !== undefined ? totalRevVal - v("totalOpex")! : undefined);
  const ebitdaMarginVal =
    v("ebitdaMarginPct") ??
    (ebitdaVal !== undefined && totalRevVal !== undefined && totalRevVal > 0 ? (ebitdaVal / totalRevVal) * 100 : undefined);

  const cfadsVal =
    v("cfads") ??
    (ebitdaVal !== undefined && (v("runwayMaintenanceCapex") !== undefined || v("cashTaxes") !== undefined)
      ? ebitdaVal - (v("runwayMaintenanceCapex") ?? 0) - (v("cashTaxes") ?? 0)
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

  // Carrier schedule aggregation
  const repIgShareVal = v("igCarrierSharePct");
  const repMaxCarShareVal = v("maxCarrierSharePct");
  let igShareVal = repIgShareVal;
  let maxCarShareVal = repMaxCarShareVal;
  let maxCarName: string | undefined;
  let derivedIgShareVal: number | undefined;
  let derivedTopShareVal: number | undefined;
  let carHasExplicitShares = false;
  let carTotalShare = 0;

  if (state.carriers.length > 0) {
    carHasExplicitShares = state.carriers.some((c) => c.sharePct !== undefined);
    const totRev = state.carriers.reduce((a, c) => a + (c.annualRevenue && c.annualRevenue > 0 ? c.annualRevenue : 0), 0);
    const totPax = state.carriers.reduce((a, c) => a + (c.enplanedPax && c.enplanedPax > 0 ? c.enplanedPax : 0), 0);

    for (const c of state.carriers) {
      if (c.sharePct === undefined) {
        if (totRev > 0 && c.annualRevenue !== undefined && c.annualRevenue >= 0) c.sharePct = (c.annualRevenue / totRev) * 100;
        else if (totPax > 0 && c.enplanedPax !== undefined && c.enplanedPax >= 0) c.sharePct = (c.enplanedPax / totPax) * 100;
      }
    }

    carTotalShare = state.carriers.reduce((a, c) => a + (c.sharePct && c.sharePct > 0 ? c.sharePct : 0), 0);
    if (carHasExplicitShares && Math.abs(carTotalShare - 100) > 2.5) {
      warnings.push(`Anchor airline schedule shares sum to ${carTotalShare.toFixed(1)}% (expected ~100.0%).`);
    }

    const groupTotals = new Map<string, { share: number; display: string }>();
    let igSum = 0;
    let ratedOrNr = 0;
    let igCount = 0;
    let ratedCount = 0;
    for (const c of state.carriers) {
      const posSh = c.sharePct !== undefined && c.sharePct > 0 ? c.sharePct : 0;
      const g = groupTotals.get(c.carrierGroup);
      if (g) g.share += posSh;
      else groupTotals.set(c.carrierGroup, { share: posSh, display: c.carrier });
      if (c.isInvestmentGrade === true) { igSum += posSh; ratedOrNr += posSh; igCount++; ratedCount++; }
      else if (c.isInvestmentGrade === false || c.creditRating === "NR") { ratedOrNr += posSh; ratedCount++; }
    }
    if (carTotalShare > 0 && ratedOrNr > 0) {
      derivedIgShareVal = (igSum / carTotalShare) * 100;
      if (igShareVal === undefined) igShareVal = derivedIgShareVal;
    } else if (carTotalShare === 0 && ratedCount > 0) {
      derivedIgShareVal = (igCount / ratedCount) * 100;
      if (igShareVal === undefined) igShareVal = derivedIgShareVal;
    }
    let topShare = -1;
    let topDisplay = "";
    for (const g of groupTotals.values()) {
      if (g.share > topShare) { topShare = g.share; topDisplay = g.display; }
    }
    if (topShare >= 0) {
      derivedTopShareVal = topShare;
      if (maxCarShareVal === undefined) maxCarShareVal = topShare;
      maxCarName = topDisplay;
    }
  }

  const coreMetricCount = [
    capPaxVal, paxVal, utilVal, v("contactGatesCount"), v("airTransportMovements"),
    v("odTrafficSharePct"), totalRevVal, v("totalOpex"), ebitdaVal, cfadsVal,
    v("totalProjectCapex"), v("seniorDebt"), dscrVal, v("llcr"), dsraMonthsVal,
    v("concessionLifeYrs"), v("aulaWaltYrs"),
  ].filter((x) => x !== undefined).length;

  // RT204-03: Strictly airport-exclusive metrics (ignore zero-valued Gates/ATMs and generic non-airport Retail/Commercial labels!)
  const airportSpecificCount = [
    v("contactGatesCount") !== undefined && v("contactGatesCount")! > 0 ? 1 : undefined,
    v("airTransportMovements") !== undefined && v("airTransportMovements")! > 0 ? 1 : undefined,
    v("odTrafficSharePct"),
    state.nonAeroExplicit ? v("nonAeroSharePct") : undefined,
    v("aeronauticalRevenue"),
    state.retailDutyFreeExplicit ? v("retailDutyFreeRevenue") : undefined,
    v("runwayAirsideCapex"),
    v("baggageJetbridgeCapex"),
  ].filter((x) => x !== undefined).length;

  const isInsufficient =
    coreMetricCount < 3 ||
    (state.nonAirportDomainPenalty && state.airportEvidenceScore < 3 && airportSpecificCount < 2) ||
    (state.airportEvidenceScore === 0 && airportSpecificCount < 2);

  // 1. APT-01: Passenger Traffic, Terminal Capacity Utilization, Gates, ATM & O&D Share
  const gatesCnt = v("contactGatesCount");
  const atmCnt = v("airTransportMovements");
  const odVal = v("odTrafficSharePct");
  if (capPaxVal !== undefined || paxVal !== undefined || utilVal !== undefined || gatesCnt !== undefined || atmCnt !== undefined || odVal !== undefined) {
    let status: AirportCheckStatus = "PASS";
    const notes: string[] = [];

    if (capPaxVal !== undefined && capPaxVal <= 0) {
      status = "FAIL";
      notes.push(`Design Capacity ${capPaxVal} PAX (<= 0)`);
    }
    if (gatesCnt !== undefined) {
      if (gatesCnt <= 0) {
        status = "FAIL";
        notes.push(`Contact Gates ${gatesCnt} (<= 0)`);
      } else {
        notes.push(`Gates ${Math.round(gatesCnt)}`);
      }
    }
    if (atmCnt !== undefined) {
      if (atmCnt <= 0) {
        status = "FAIL";
        notes.push(`ATMs ${atmCnt} (<= 0)`);
      } else {
        notes.push(`ATMs ${Math.round(atmCnt).toLocaleString("en-US")}`);
      }
    }
    if (capPaxVal !== undefined && paxVal !== undefined && capPaxVal > 0) {
      const calcUtil = (paxVal / capPaxVal) * 100;
      notes.push(`Traffic ${fmtPax(paxVal)} / ${fmtPax(capPaxVal)} (${calcUtil.toFixed(1)}%)`);
      if (v("terminalUtilizationPct") !== undefined && Math.abs(calcUtil - v("terminalUtilizationPct")!) > 1.0) {
        status = "FAIL";
        notes.push(`Reported Util ${v("terminalUtilizationPct")!.toFixed(1)}% vs PAX/Cap ${calcUtil.toFixed(1)}%`);
      }
    } else if (utilVal !== undefined) {
      notes.push(`Terminal Util ${utilVal.toFixed(1)}%`);
    }
    if (utilVal !== undefined) {
      if (utilVal > 105.0 || utilVal < failUtil) status = "FAIL";
      else if ((utilVal > 95.0 || utilVal < minUtil) && status === "PASS") status = "WATCH";
    }
    if (odVal !== undefined) {
      notes.push(`O&D Share ${odVal.toFixed(1)}%`);
      if (odVal > 100.5 || odVal < failOd) status = "FAIL";
      else if (odVal < minOd && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "APT-01",
      category: "Passenger Traffic & Terminal Physics",
      title: "Airport Passenger Traffic, Terminal Utilization, Gates & O&D Share",
      status,
      expected: `Util ${minUtil.toFixed(0)}–95%, O&D >= ${minOd.toFixed(0)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Airport passenger volume, terminal utilization, and Origin-Destination traffic mix satisfy institutional aviation-hub benchmarks (${notes.join("; ")}).`
          : `Terminal utilization shortfall, severe congestion, invalid gate/ATM count, or low O&D traffic share (${notes.join("; ")}).`,
      refs: refOf("designCapacityPax", "annualPassengers", "terminalUtilizationPct", "contactGatesCount", "airTransportMovements", "odTrafficSharePct"),
    });
  }

  // 2. APT-02: Aeronautical, Retail/Duty-Free, Parking & Cargo Revenue Stack Tie
  const revComps = [
    { label: "Aeronautical", val: v("aeronauticalRevenue") },
    { label: "Retail & Duty-Free", val: v("retailDutyFreeRevenue") },
    { label: "Parking & Ground Access", val: v("parkingGroundAccessRevenue") },
    { label: "Cargo & Real Estate", val: v("cargoRealEstateRevenue") },
  ].filter((x) => x.val !== undefined);

  const canCheckPaxRev = paxVal !== undefined && v("realizedRevPerPax") !== undefined && (totalRevVal !== undefined || v("aeronauticalRevenue") !== undefined || hasAnyNonAero);
  if ((totalRevVal !== undefined && revComps.length > 0) || canCheckPaxRev) {
    const sumRev = revComps.reduce((a, b) => a + b.val!, 0);
    let status: AirportCheckStatus = "PASS";
    let detail = "";
    let hasTotalRevPart = false;

    if (totalRevVal !== undefined && revComps.length > 0) {
      hasTotalRevPart = true;
      const diff = sumRev - totalRevVal;
      const singleExceeds = revComps.some((c) => c.val! - totalRevVal > materiality);
      if (singleExceeds) {
        status = "FAIL";
        detail = `Single airport revenue stream exceeds Total Airport Revenue (${fmtMoney(totalRevVal, ccy)}).`;
      } else if (revComps.length >= 2) {
        if (Math.abs(diff) > materiality) {
          status = "FAIL";
          detail = `Sum of airport revenue streams (${fmtMoney(sumRev, ccy)}) differs from Total Revenue (${fmtMoney(totalRevVal, ccy)}) by ${fmtMoney(diff, ccy)}.`;
        } else {
          detail = `Airport revenue stack ties cleanly (${revComps.map((c) => `${c.label} ${fmtMoney(c.val!, ccy)}`).join(" + ")} = ${fmtMoney(totalRevVal, ccy)}).`;
        }
      } else {
        detail = `Reported stream ${revComps[0]!.label} (${fmtMoney(revComps[0]!.val!, ccy)}) is bounded within Total Revenue (${fmtMoney(totalRevVal, ccy)}).`;
      }
    }
    let paxMismatch = false;
    let paxExpectedStr: string | undefined;
    let paxActualStr: string | undefined;
    if (canCheckPaxRev) {
      const calcRev = paxVal! * v("realizedRevPerPax")!;
      const scope = state.realizedRevPerPaxScope ?? "ambiguous";
      const tolOf = (refV: number) => Math.max(materiality, 0.05 * Math.max(Math.abs(refV), Math.abs(calcRev)));
      const matchesTotal = totalRevVal !== undefined && Math.abs(calcRev - totalRevVal) <= tolOf(totalRevVal);
      const matchesAero = v("aeronauticalRevenue") !== undefined && Math.abs(calcRev - v("aeronauticalRevenue")!) <= tolOf(v("aeronauticalRevenue")!);
      const matchesComm = hasAnyNonAero && Math.abs(calcRev - nonAeroSum) <= tolOf(nonAeroSum);
      let okTie: boolean;
      let targetRev: number;
      if (scope === "aero" && v("aeronauticalRevenue") !== undefined) {
        okTie = matchesAero;
        targetRev = v("aeronauticalRevenue")!;
      } else if (scope === "commercial" && hasAnyNonAero) {
        okTie = matchesComm;
        targetRev = nonAeroSum;
      } else if (scope === "total" && totalRevVal !== undefined) {
        okTie = matchesTotal;
        targetRev = totalRevVal;
      } else {
        okTie = matchesTotal || matchesAero || matchesComm;
        targetRev = totalRevVal ?? v("aeronauticalRevenue") ?? nonAeroSum;
      }
      if (!okTie) {
        status = "FAIL";
        paxMismatch = true;
        paxExpectedStr = fmtMoney(calcRev, ccy);
        paxActualStr = fmtMoney(targetRev, ccy);
        const paxMsg = `Implied PAX × Revenue/PAX (${paxExpectedStr}) diverges from reported ${scope === "aero" ? "aeronautical" : scope === "commercial" ? "non-aeronautical" : "total airport"} revenue (${paxActualStr}).`;
        detail = hasTotalRevPart ? `${detail} ${paxMsg}` : paxMsg;
      } else if (!hasTotalRevPart) {
        detail = `Passengers × realized Revenue/PAX reconciliation verified (${fmtMoney(calcRev, ccy)}).`;
      }
    }
    checks.push({
      id: "APT-02",
      category: "Aeronautical & Commercial Revenue",
      title: "Aeronautical, Retail/Duty-Free, Parking & Cargo Revenue Reconciliation",
      status,
      expected: paxMismatch && paxExpectedStr ? paxExpectedStr : totalRevVal !== undefined ? fmtMoney(totalRevVal, ccy) : fmtMoney(paxVal! * v("realizedRevPerPax")!, ccy),
      actual: paxMismatch && paxActualStr ? paxActualStr : totalRevVal !== undefined && revComps.length > 0 ? fmtMoney(sumRev, ccy) : fmtMoney(totalRevVal ?? v("aeronauticalRevenue") ?? nonAeroSum, ccy),
      detail,
      refs: refOf("aeronauticalRevenue", "retailDutyFreeRevenue", "parkingGroundAccessRevenue", "cargoRealEstateRevenue", "totalRevenue", "annualPassengers", "realizedRevPerPax"),
    });
  }

  // 3. APT-02B: Non-Aeronautical Commercial Revenue Share
  if (nonAeroShareVal !== undefined) {
    let status: AirportCheckStatus = "PASS";
    const notes: string[] = [`Non-Aero ${nonAeroShareVal.toFixed(1)}%`];
    if (v("nonAeroSharePct") !== undefined && hasAnyNonAero && totalRevVal !== undefined && totalRevVal > 0) {
      const calcNa = (nonAeroSum / totalRevVal) * 100;
      const isFullNonAero =
        (v("aeronauticalRevenue") !== undefined && Math.abs(v("aeronauticalRevenue")! + nonAeroSum - totalRevVal) <= materiality) ||
        (v("retailDutyFreeRevenue") !== undefined && v("parkingGroundAccessRevenue") !== undefined && v("cargoRealEstateRevenue") !== undefined);
      if (isFullNonAero ? Math.abs(calcNa - v("nonAeroSharePct")!) > 1.0 : calcNa > v("nonAeroSharePct")! + 1.0) {
        status = "FAIL";
        notes.push(`Reported ${v("nonAeroSharePct")!.toFixed(1)}% vs Commercial/Rev ${calcNa.toFixed(1)}%`);
      }
    }
    if (nonAeroShareVal > 100.5 || nonAeroShareVal < failNonAero) status = "FAIL";
    else if (nonAeroShareVal < minNonAero && status === "PASS") status = "WATCH";
    checks.push({
      id: "APT-02B",
      category: "Aeronautical & Commercial Revenue",
      title: "Non-Aeronautical Commercial Revenue Share (Duty-Free, Retail & Parking)",
      status,
      expected: `Non-Aero Share >= ${minNonAero.toFixed(0)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `High-margin non-aeronautical retail, duty-free, and parking revenue (${nonAeroShareVal.toFixed(1)}%) diversifies regulated landing-fee exposure.`
          : `Low non-aeronautical commercial revenue share or reported-vs-derived mismatch (${notes.join("; ")}).`,
      refs: refOf("nonAeroSharePct", "retailDutyFreeRevenue", "parkingGroundAccessRevenue", "cargoRealEstateRevenue", "totalRevenue"),
    });
  }

  // 4. APT-03: Concession Fee, Terminal Ops/Security, EBITDA Margin & Runway-Maintenance CFADS
  const opexComps = [
    { label: "Concession Authority Fee", val: v("concessionAuthorityFee") },
    { label: "Terminal Ops & Security", val: v("terminalOpsSecurityExpense") },
    { label: "Maintenance & Utilities", val: v("maintenanceUtilitiesExpense") },
    { label: "G&A", val: v("gaExpense") },
  ].filter((x) => x.val !== undefined);

  if (v("totalOpex") !== undefined || ebitdaVal !== undefined || cfadsVal !== undefined) {
    let status: AirportCheckStatus = "PASS";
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
    if (totalRevVal !== undefined && totalRevVal <= 0 && ((ebitdaVal !== undefined && ebitdaVal < 0) || (totOpex !== undefined && totOpex > 0))) {
      status = "FAIL";
      notes.push(`Non-positive Total Revenue (${fmtMoney(totalRevVal, ccy)}) with operating deficit`);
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
    if (ebitdaVal !== undefined && v("cfads") !== undefined) {
      if (v("runwayMaintenanceCapex") !== undefined || v("cashTaxes") !== undefined) {
        const calcCfads = ebitdaVal - (v("runwayMaintenanceCapex") ?? 0) - (v("cashTaxes") ?? 0);
        if (Math.abs(calcCfads - v("cfads")!) > materiality) {
          status = "FAIL";
          notes.push(`EBITDA - Runway Maint - Taxes (${fmtMoney(calcCfads, ccy)}) != CFADS (${fmtMoney(v("cfads")!, ccy)})`);
        } else {
          notes.push(`CFADS ${fmtMoney(v("cfads")!, ccy)} tied`);
        }
      } else if (v("cfads")! > ebitdaVal + materiality) {
        status = "FAIL";
        notes.push(`CFADS (${fmtMoney(v("cfads")!, ccy)}) exceeds EBITDA (${fmtMoney(ebitdaVal, ccy)})`);
      }
    }

    const noteSuffix = notes.length > 0 ? ` (${notes.join("; ")})` : "";
    checks.push({
      id: "APT-03",
      category: "Airport OpEx & CFADS",
      title: "Concession Fee, Terminal Ops/Security, EBITDA Margin & Maintenance CFADS Bridge",
      status,
      expected: `EBITDA Margin >= ${minEbitdaMargin.toFixed(1)}%, Exact CFADS Tie`,
      actual: notes.join(" · ") || (ebitdaVal !== undefined ? fmtMoney(ebitdaVal, ccy) : "—"),
      detail:
        status === "PASS"
          ? `Airport concession fees, terminal security ops, EBITDA margin, and maintenance CFADS bridge reconcile cleanly${noteSuffix}.`
          : `OpEx/CFADS reconciliation mismatch or sub-threshold airport EBITDA margin${noteSuffix}.`,
      refs: refOf("totalRevenue", "concessionAuthorityFee", "terminalOpsSecurityExpense", "maintenanceUtilitiesExpense", "gaExpense", "totalOpex", "ebitda", "ebitdaMarginPct", "runwayMaintenanceCapex", "cashTaxes", "cfads"),
    });
  }

  // 5. APT-04: Terminal + Runway/Airside + Baggage/BHS CapEx Tie & LTC
  const capexComps = [
    { label: "Terminal Building", val: v("terminalBuildingCapex") },
    { label: "Runway & Airside", val: v("runwayAirsideCapex") },
    { label: "Baggage & Jetbridges", val: v("baggageJetbridgeCapex") },
  ].filter((x) => x.val !== undefined);

  if (v("totalProjectCapex") !== undefined || ltcVal !== undefined) {
    let status: AirportCheckStatus = "PASS";
    const notes: string[] = [];
    const totCapex = v("totalProjectCapex");

    if (totCapex !== undefined && totCapex <= 0 && ((v("seniorDebt") ?? 0) > 0 || (ltcVal ?? 0) > 0)) {
      status = "FAIL";
      notes.push(`Total CapEx (${fmtMoney(totCapex, ccy)}) <= 0 with positive Senior Debt / LTC`);
    }
    if (totCapex !== undefined && capexComps.length > 0) {
      const sumC = capexComps.reduce((a, b) => a + b.val!, 0);
      if (capexComps.some((c) => c.val! - totCapex > materiality)) {
        status = "FAIL";
        notes.push(`Single CapEx segment exceeds Total CapEx (${fmtMoney(totCapex, ccy)})`);
      } else if (capexComps.length >= 2 && Math.abs(sumC - totCapex) > materiality) {
        status = "FAIL";
        notes.push(`CapEx sum ${fmtMoney(sumC, ccy)} vs Total CapEx ${fmtMoney(totCapex, ccy)}`);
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
      id: "APT-04",
      category: "Terminal & Airside CapEx & Leverage",
      title: "Terminal, Runway/Airside & BHS/Jetbridge CapEx Tie & Loan-to-Cost (LTC)",
      status,
      expected: `CapEx Tie & LTC <= ${maxLtc.toFixed(1)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Terminal building, airside runway, and baggage-handling CapEx tie cleanly and senior debt leverage fits airport PPP guidelines (${notes.join("; ")}).`
          : `Airport CapEx tie break or elevated Loan-to-Cost leverage (${notes.join("; ")}).`,
      refs: refOf("terminalBuildingCapex", "runwayAirsideCapex", "baggageJetbridgeCapex", "totalProjectCapex", "seniorDebt", "ltcPct"),
    });
  }

  // 6. APT-05: Project DSCR, LLCR & DSRA Runway
  if (dscrVal !== undefined || v("llcr") !== undefined || dsraMonthsVal !== undefined) {
    let status: AirportCheckStatus = "PASS";
    const notes: string[] = [];

    if (v("annualDebtService") !== undefined && v("annualDebtService")! <= 0 && ((dscrVal !== undefined && dscrVal > 0) || (dsraMonthsVal !== undefined && dsraMonthsVal > 0))) {
      status = "FAIL";
      notes.push(`Annual Debt Service (${fmtMoney(v("annualDebtService")!, ccy)}) <= 0 contradicts positive DSCR/DSRA runway`);
    }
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
      id: "APT-05",
      category: "Debt Service Coverage",
      title: "Project DSCR, LLCR & Debt Service Reserve Runway",
      status,
      expected: `DSCR >= ${minDscr.toFixed(2)}x, LLCR >= ${minLlcr.toFixed(2)}x, DSRA >= ${minDsraMonths.toFixed(0)} mos`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Airport concession coverage ratios and DSRA liquidity satisfy investment-grade infrastructure covenants (${notes.join("; ")}).`
          : `Coverage ratio mismatch or DSRA shortfall breaches aviation-hub project-finance covenants (${notes.join("; ")}).`,
      refs: refOf("cfads", "annualDebtService", "dscr", "llcr", "dsraBalance", "dsraMonths"),
    });
  }

  // 7. APT-06: Airport Concession Tail & Airline Use-and-Lease Agreement (AULA) WALT
  if (v("concessionLifeYrs") !== undefined || v("aulaWaltYrs") !== undefined || v("debtTenorYrs") !== undefined) {
    let status: AirportCheckStatus = "PASS";
    const notes: string[] = [];
    const concYrs = v("concessionLifeYrs");
    const debtYrs = v("debtTenorYrs");
    const waltYrs = v("aulaWaltYrs");

    if (debtYrs !== undefined && debtYrs <= 0) {
      status = "FAIL";
      notes.push(`Senior Debt Tenor ${debtYrs.toFixed(1)}y (<= 0)`);
    }
    if (concYrs !== undefined && concYrs <= 0) {
      status = "FAIL";
      notes.push(`Airport Concession ${concYrs.toFixed(1)}y (expired/non-positive)`);
    } else if (concYrs !== undefined && debtYrs !== undefined) {
      const tail = concYrs - debtYrs;
      notes.push(`Concession ${concYrs.toFixed(1)}y vs Debt ${debtYrs.toFixed(1)}y (Tail ${tail >= 0 ? "+" : ""}${tail.toFixed(1)}y)`);
      if (tail < 0) status = "FAIL";
      else if (tail < minConcBuf && status === "PASS") status = "WATCH";
    } else if (concYrs !== undefined) {
      notes.push(`Concession ${concYrs.toFixed(1)}y`);
    }
    if (waltYrs !== undefined) {
      notes.push(`AULA WALT ${waltYrs.toFixed(1)}y`);
      if (waltYrs < failWalt) status = "FAIL";
      else if (waltYrs < minWalt && status === "PASS") status = "WATCH";
      if (concYrs !== undefined && concYrs > 0 && waltYrs > concYrs + 0.5) {
        status = "FAIL";
        notes.push(`AULA WALT (${waltYrs.toFixed(1)}y) exceeds Airport Concession (${concYrs.toFixed(1)}y)`);
      }
    }

    checks.push({
      id: "APT-06",
      category: "Airport Concession & AULA Tenor",
      title: "Airport Concession Tail & Airline Use-and-Lease Agreement (AULA) WALT",
      status,
      expected: `Concession >= Debt + ${minConcBuf.toFixed(0)}y, AULA WALT >= ${minWalt.toFixed(1)}y`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Airport concession tail cushion and signatory-airline AULA WALT eliminate refinancing tail risk (${notes.join("; ")}).`
          : `Airport concession tail buffer or AULA WALT falls below institutional standards (${notes.join("; ")}).`,
      refs: refOf("concessionLifeYrs", "debtTenorYrs", "aulaWaltYrs"),
    });
  }

  // 8. APT-07: Anchor Airline / Carrier Credit Quality & Hub Concentration
  if (igShareVal !== undefined || maxCarShareVal !== undefined || (carHasExplicitShares && Math.abs(carTotalShare - 100) > 2.5)) {
    let status: AirportCheckStatus = "PASS";
    const notes: string[] = [];
    if (carHasExplicitShares && Math.abs(carTotalShare - 100) > 2.5) {
      notes.push(`Schedule Shares Sum ${carTotalShare.toFixed(1)}%`);
      if (carTotalShare > 105 || carTotalShare < 95) status = "FAIL";
      else if (status === "PASS") status = "WATCH";
    }
    if (igShareVal !== undefined) {
      notes.push(`IG Mix ${igShareVal.toFixed(1)}%`);
      if (repIgShareVal !== undefined && derivedIgShareVal !== undefined && Math.abs(derivedIgShareVal - repIgShareVal) > 1.0) {
        status = "FAIL";
        notes.push(`Reported IG ${repIgShareVal.toFixed(1)}% vs Schedule IG ${derivedIgShareVal.toFixed(1)}%`);
      }
      const effIg = derivedIgShareVal !== undefined ? Math.min(igShareVal, derivedIgShareVal) : igShareVal;
      if (igShareVal > 100.5 || effIg < failIg) status = "FAIL";
      else if (effIg < minIg && status === "PASS") status = "WATCH";
    }
    if (maxCarShareVal !== undefined) {
      notes.push(`Top Carrier ${maxCarName ? `${maxCarName} ` : ""}${maxCarShareVal.toFixed(1)}%`);
      if (repMaxCarShareVal !== undefined && derivedTopShareVal !== undefined && Math.abs(derivedTopShareVal - repMaxCarShareVal) > 1.0) {
        status = "FAIL";
        notes.push(`Reported Top ${repMaxCarShareVal.toFixed(1)}% vs Schedule Top ${derivedTopShareVal.toFixed(1)}%`);
      }
      const effMax = derivedTopShareVal !== undefined ? Math.max(maxCarShareVal, derivedTopShareVal) : maxCarShareVal;
      if (effMax > failCar) status = "FAIL";
      else if (effMax > maxCar && status === "PASS") status = "WATCH";
    }
    const cRefs = [
      ...refOf("igCarrierSharePct", "maxCarrierSharePct"),
      ...state.carriers.slice(0, 6).flatMap((c) => c.refs.slice(0, 1)),
    ];
    checks.push({
      id: "APT-07",
      category: "Anchor Carrier Credit Mix",
      title: "Signatory Airline IG Credit Mix & Single-Carrier Hub Concentration",
      status,
      expected: `IG >= ${minIg.toFixed(0)}%, Max Carrier <= ${maxCar.toFixed(0)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Signatory airlines exhibit resilient credit quality and diversified hub passenger share (${notes.join("; ")}).`
          : `Elevated single-airline hub concentration, sub-IG carrier exposure, or schedule mismatch (${notes.join("; ")}).`,
      refs: cRefs,
    });
  }

  // 9. APT-NEG: Non-Negativity Gate (skipped when INCOMPLETE)
  if (state.negativeFindings.length > 0 && !isInsufficient) {
    const sample = state.negativeFindings
      .slice(0, 4)
      .map((f) => `${f.label}=${f.value}`)
      .join(", ");
    checks.push({
      id: "APT-NEG",
      category: "Model Integrity",
      title: "Passenger Capacity, Revenue, CapEx & Debt Non-Negativity Gate",
      status: "FAIL",
      expected: "All physical PAX, revenue, OpEx, CapEx & debt lines >= 0",
      actual: `${state.negativeFindings.length} negative line(s): ${sample}`,
      detail: `Negative values detected in non-negative airport/concession fields (${sample}).`,
      refs: state.negativeFindings.slice(0, 6).map((f) => f.ref),
    });
  }

  // 10. APT-INTEGRITY: Formula Error & Stale Cache Gate (skipped when INCOMPLETE)
  if (sourceType === "xlsx" && !isInsufficient) {
    const hasErr = state.formulaErrorCount > 0;
    const hasStale = state.staleCacheCount > 0;
    const status: AirportCheckStatus = hasErr ? "FAIL" : hasStale ? "WATCH" : "PASS";
    checks.push({
      id: "APT-INTEGRITY",
      category: "Model Integrity",
      title: "Formula Error & Stale Cached Value Integrity Gate",
      status,
      expected: "0 Formula Errors, 0 Stale Caches",
      actual: `${state.formulaErrorCount} error(s), ${state.staleCacheCount} stale cache(s)`,
      detail:
        status === "PASS"
          ? "Zero Excel formula errors and zero stale cached values across the Commercial Airport / Terminal PPP workbook."
          : `Workbook integrity issue: ${state.formulaErrorCount} formula error(s) and ${state.staleCacheCount} stale cached value(s) detected.`,
      refs: [...state.formulaErrorRefs.slice(0, 6), ...state.staleCacheRefs.slice(0, 4)],
    });
  }

  if (isInsufficient) {
    checks.length = 0;
  }

  let passCount = 0;
  let watchCount = 0;
  let failCount = 0;
  for (const ch of checks) {
    if (ch.status === "PASS") passCount++;
    else if (ch.status === "WATCH") watchCount++;
    else failCount++;
  }

  let overallStatus: AirportOverallStatus;
  if (isInsufficient || checks.length === 0) {
    overallStatus = "INCOMPLETE";
    warnings.push("Insufficient commercial airport / terminal PPP metrics detected. Provide passenger capacity/traffic (PAX/MPPA), aeronautical & non-aero revenue, CapEx, DSCR, or concession life.");
  } else if (failCount > 0) {
    overallStatus = "FAIL";
  } else if (watchCount > 0) {
    overallStatus = "WATCH";
  } else {
    overallStatus = "PASS";
  }

  let airportScore = overallStatus === "INCOMPLETE" ? 0 : Math.max(0, 100 - failCount * 20 - watchCount * 8);
  if (state.formulaErrorCount > 0 && overallStatus !== "INCOMPLETE") airportScore = Math.min(airportScore, 45);
  const airportGrade: AirportMetrics["airportGrade"] =
    overallStatus === "INCOMPLETE"
      ? "F"
      : airportScore >= 95
        ? "A+"
        : airportScore >= 85
          ? "A"
          : airportScore >= 75
            ? "B"
            : airportScore >= 65
              ? "C"
              : airportScore >= 50
                ? "D"
                : "F";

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
    metrics: {
      hubType: state.hubType,
      designCapacityPax: capPaxVal,
      annualPassengers: paxVal,
      terminalUtilizationPct: utilVal,
      contactGatesCount: gatesCnt,
      airTransportMovements: atmCnt,
      odTrafficSharePct: odVal,
      realizedRevPerPax: v("realizedRevPerPax"),
      nonAeroSharePct: nonAeroShareVal,
      aeronauticalRevenue: v("aeronauticalRevenue"),
      retailDutyFreeRevenue: v("retailDutyFreeRevenue"),
      parkingGroundAccessRevenue: v("parkingGroundAccessRevenue"),
      cargoRealEstateRevenue: v("cargoRealEstateRevenue"),
      totalRevenue: totalRevVal,
      concessionAuthorityFee: v("concessionAuthorityFee"),
      terminalOpsSecurityExpense: v("terminalOpsSecurityExpense"),
      maintenanceUtilitiesExpense: v("maintenanceUtilitiesExpense"),
      gaExpense: v("gaExpense"),
      totalOpex: v("totalOpex"),
      ebitda: ebitdaVal,
      ebitdaMarginPct: ebitdaMarginVal,
      runwayMaintenanceCapex: v("runwayMaintenanceCapex"),
      cashTaxes: v("cashTaxes"),
      cfads: cfadsVal,
      terminalBuildingCapex: v("terminalBuildingCapex"),
      runwayAirsideCapex: v("runwayAirsideCapex"),
      baggageJetbridgeCapex: v("baggageJetbridgeCapex"),
      totalProjectCapex: v("totalProjectCapex"),
      seniorDebt: v("seniorDebt"),
      ltcPct: ltcVal,
      annualDebtService: v("annualDebtService"),
      dscr: dscrVal,
      llcr: v("llcr"),
      dsraBalance: v("dsraBalance"),
      dsraMonths: dsraMonthsVal,
      concessionLifeYrs: v("concessionLifeYrs"),
      debtTenorYrs: v("debtTenorYrs"),
      aulaWaltYrs: v("aulaWaltYrs"),
      igCarrierSharePct: igShareVal,
      maxCarrierSharePct: maxCarShareVal,
      maxCarrierName: maxCarName,
      airportScore,
      airportGrade,
    },
    carriers: state.carriers,
    checks,
    warnings,
    formulaErrorCount: state.formulaErrorCount,
    staleCacheCount: state.staleCacheCount,
  };
}

export function runAirportInfraConcessionAuditFromXlsx(
  wb: XlsxWorkbookModel,
  opts: AirportAuditOptions = {},
): AirportAuditReport {
  const state = extractFromXlsx(wb, opts);
  return evaluateAirport(state, wb.fileName || "airport_infra.xlsx", "xlsx", opts);
}

export function runAirportInfraConcessionAuditFromPdf(
  pdf: PdfExtractionResult,
  opts: AirportAuditOptions = {},
): AirportAuditReport {
  const state = extractFromPdf(pdf, opts);
  return evaluateAirport(state, pdf.fileName || "airport_infra.pdf", "pdf", opts);
}

export function formatAirportInfraConcessionAuditMarkdown(report: AirportAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const escMd = (s: string) => s.replace(/\|/g, "\\|").replace(/\r?\n/g, " ");
  const escCode = (s: string) => escMd(s).replace(/`/g, "'");
  const lines: string[] = [
    `# Crossfoot Institutional Commercial Airport & Passenger-Terminal PPP Concession Audit`,
    ``,
    `- **Source:** \`${escCode(report.sourceName)}\` (${report.sourceType.toUpperCase()})`,
    `- **Hub Type / Period / Currency:** ${m.hubType ?? "UNKNOWN"} · ${escMd(report.periodLabel)} (${ccy})`,
    `- **Engine Version:** v${report.engineVersion}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Score **${m.airportScore}/100 (${m.airportGrade})** (${report.passCount} PASS · ${report.watchCount} WATCH · ${report.failCount} FAIL)`,
    ``,
    `## Key Commercial Airport & Project-Finance Metrics`,
    ``,
    `| Metric | Value |`,
    `|---|---:|`,
  ];
  if (m.designCapacityPax !== undefined) lines.push(`| Terminal Design Capacity | ${fmtPax(m.designCapacityPax)} |`);
  if (m.annualPassengers !== undefined) lines.push(`| Annual Passengers (PAX) | ${fmtPax(m.annualPassengers)} |`);
  if (m.terminalUtilizationPct !== undefined) lines.push(`| Terminal Utilization | ${m.terminalUtilizationPct.toFixed(1)}% |`);
  if (m.contactGatesCount !== undefined) lines.push(`| Contact Gates | ${Math.round(m.contactGatesCount)} |`);
  if (m.airTransportMovements !== undefined) lines.push(`| Air Transport Movements (ATM) | ${Math.round(m.airTransportMovements).toLocaleString("en-US")} |`);
  if (m.odTrafficSharePct !== undefined) lines.push(`| Origin-Destination (O&D) Share | ${m.odTrafficSharePct.toFixed(1)}% |`);
  if (m.nonAeroSharePct !== undefined) lines.push(`| Non-Aeronautical Commercial Share | ${m.nonAeroSharePct.toFixed(1)}% |`);
  if (m.totalRevenue !== undefined) lines.push(`| Total Airport Revenue | ${fmtMoney(m.totalRevenue, ccy)} |`);
  if (m.ebitda !== undefined) lines.push(`| Project EBITDA | ${fmtMoney(m.ebitda, ccy)} |`);
  if (m.ebitdaMarginPct !== undefined) lines.push(`| EBITDA Margin | ${m.ebitdaMarginPct.toFixed(1)}% |`);
  if (m.cfads !== undefined) lines.push(`| CFADS | ${fmtMoney(m.cfads, ccy)} |`);
  if (m.totalProjectCapex !== undefined) lines.push(`| Total Project CapEx | ${fmtMoney(m.totalProjectCapex, ccy)} |`);
  if (m.seniorDebt !== undefined) lines.push(`| Senior Debt | ${fmtMoney(m.seniorDebt, ccy)} |`);
  if (m.ltcPct !== undefined) lines.push(`| Loan-to-Cost (LTC) | ${m.ltcPct.toFixed(1)}% |`);
  if (m.dscr !== undefined) lines.push(`| Project DSCR | ${m.dscr.toFixed(2)}x |`);
  if (m.llcr !== undefined) lines.push(`| Project LLCR | ${m.llcr.toFixed(2)}x |`);
  if (m.dsraMonths !== undefined) lines.push(`| DSRA Runway | ${m.dsraMonths.toFixed(1)} months |`);
  if (m.concessionLifeYrs !== undefined) lines.push(`| Airport Concession Remaining Life | ${m.concessionLifeYrs.toFixed(1)} yrs |`);
  if (m.debtTenorYrs !== undefined) lines.push(`| Senior Debt Tenor | ${m.debtTenorYrs.toFixed(1)} yrs |`);
  if (m.aulaWaltYrs !== undefined) lines.push(`| Airline AULA WALT | ${m.aulaWaltYrs.toFixed(1)} yrs |`);
  if (m.igCarrierSharePct !== undefined) lines.push(`| Investment-Grade Carrier Mix | ${m.igCarrierSharePct.toFixed(1)}% |`);
  if (m.maxCarrierSharePct !== undefined) lines.push(`| Top Carrier Concentration | ${m.maxCarrierName ? `${escMd(m.maxCarrierName)} · ` : ""}${m.maxCarrierSharePct.toFixed(1)}% |`);

  lines.push(``, `## Audit Proofs`, ``, `| ID | Status | Check | Expected | Actual |`, `|---|---|---|---|---|`);
  for (const ch of report.checks) {
    lines.push(`| ${escMd(ch.id)} | **${ch.status}** | ${escMd(ch.title)} | ${escMd(ch.expected ?? "—")} | ${escMd(ch.actual ?? "—")} |`);
  }

  if (report.carriers.length > 0) {
    lines.push(``, `## Signatory Airline & Carrier Schedule`, ``, `| Carrier | Airline Group | Rating | IG | Enplaned PAX | Annual Revenue | Share |`, `|---|---|---|---|---:|---:|---:|`);
    for (const row of report.carriers) {
      lines.push(
        `| ${escMd(row.carrier)} | ${escMd(row.carrierGroup)} | ${escMd(row.creditRating ?? "—")} | ${row.isInvestmentGrade === true ? "Yes" : row.isInvestmentGrade === false && row.creditRating !== "NR" ? "No" : "Unrated"} | ${row.enplanedPax !== undefined ? Math.round(row.enplanedPax).toLocaleString("en-US") : "—"} | ${row.annualRevenue !== undefined ? fmtMoney(row.annualRevenue, ccy) : "—"} | ${row.sharePct !== undefined ? `${row.sharePct.toFixed(1)}%` : "—"} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings & Scope Notes`, ``);
    for (const w of report.warnings) lines.push(`- ${escMd(w)}`);
  }
  return lines.join("\n") + "\n";
}
