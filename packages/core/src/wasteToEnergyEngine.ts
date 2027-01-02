/**
 * Crossfoot Institutional Waste-to-Energy (WtE), Municipal Solid Waste (MSW)
 * Tipping-Fee & Carbon-Neutral Thermal Recovery Project-Finance Engine
 * (v21.3.0 — Enterprise Super-Engine #88 · 2,230 Canonical Functions!)
 *
 * Audits institutional Waste-to-Energy / Energy-from-Waste (EfW) municipal concession &
 * project-finance models (Reworld / Covanta, Hitachi Zosen Inova, Encyclis UK, Enfinium,
 * EEW Energy from Waste, WIN Waste Innovations, Suez / Veolia EfW P3 Concessions):
 *  - MSW Thermal Recovery Physics: Annual Waste Processed (tpy), Design Capacity (tpy) &
 *    Plant Utilization (>= 88.0%; fail < 75.0%), Boiler / Grate Availability (>= 88.0%;
 *    fail < 78.0%), Annual Net Electricity Exported (MWh) & Power Yield (MWh/ton in
 *    realistic physical band 0.45–0.90 MWh/ton, cross-checked vs MWh / Tons!)
 *  - Tipping-Fee, Power/Steam PPA & Metals Recovery Revenue Tie: Municipal Tipping-Fee +
 *    Electricity/Steam PPA + Ferrous/Non-Ferrous Metals Recovery + Carbon/ROC Credits =
 *    Total WtE Revenue (single-component > Total guard), Tipping Fee ($/ton) × Tons cross-check,
 *    & Contracted Put-or-Pay Tipping Share (>= 65.0%; fail < 45.0%)
 *  - Ash Disposal, Flue-Gas / Emissions Compliance, Boiler O&M, EBITDA Margin (>= 32.0%;
 *    fail < 18.0%) & CFADS Bridge (with component-vs-reported EBITDA Margin cross-check)
 *  - Grate/Boiler EPC + Flue-Gas Scrubbing + Grid/Steam Interconnect CapEx Tie &
 *    Loan-to-Cost (LTC <= 65.0%; fail > 75.0%, reconciled vs Senior Debt / CapEx)
 *  - Project-Finance DSCR (>= 1.35x; fail < 1.15x), LLCR (>= 1.45x; fail < 1.20x) &
 *    DSRA (>= 6.0 months; fail < 3.0 months) with reported-vs-derived cross-checks
 *  - Municipal Put-or-Pay Waste-Supply WALT (>= 12.0 yrs; fail < 5.0 yrs) &
 *    Site/Concession Tenor vs Debt Tenor (Zero Tail Risk >= Debt + 5 yrs; fail < Debt)
 *  - Host-Municipality / Waste Authority Credit Quality (IG >= 75.0%, exact BBB- IG,
 *    Non-IG/Sub-IG immune!) & Concentration (<= 40.0%; fail > 60.0%)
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

export type WasteToEnergyCheckStatus = "PASS" | "WATCH" | "FAIL";
export type WasteToEnergyOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface WasteToEnergyCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface WteMunicipalityRow {
  municipality: string;
  municipalityGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  annualTons?: number;
  annualTippingRevenue?: number;
  sharePct?: number;
  refs: WasteToEnergyCellRef[];
  tonsRef?: WasteToEnergyCellRef;
  revenueRef?: WasteToEnergyCellRef;
  shareRef?: WasteToEnergyCellRef;
}

export interface WasteToEnergyCheck {
  id: string;
  category: string;
  title: string;
  status: WasteToEnergyCheckStatus;
  expected?: string;
  actual?: string;
  detail: string;
  refs: WasteToEnergyCellRef[];
}

export interface WasteToEnergyMetrics {
  facilityType?: "MASS_BURN_GRATE" | "RDF_GASIFICATION" | "MUNICIPAL_EFW_P3" | "CHP_WTE" | "UNKNOWN";
  designCapacityTpy?: number;
  annualWasteTons?: number;
  plantUtilizationPct?: number;
  boilerAvailabilityPct?: number;
  netCalorificValueMjKg?: number;
  annualPowerExportMwh?: number;
  powerYieldMwhPerTon?: number;
  avgTippingFeePerTon?: number;
  putOrPaySharePct?: number;
  tippingFeeRevenue?: number;
  powerSteamPpaRevenue?: number;
  metalsRecoveryRevenue?: number;
  carbonCreditRevenue?: number;
  totalRevenue?: number;
  ashDisposalCost?: number;
  emissionsComplianceCost?: number;
  boilerOmExpense?: number;
  gaExpense?: number;
  totalOpex?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
  maintenanceCapex?: number;
  cashTaxes?: number;
  cfads?: number;
  boilerEpcCapex?: number;
  flueGasScrubbingCapex?: number;
  gridInterconnectCapex?: number;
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
  wasteSupplyWaltYrs?: number;
  igMunicipalitySharePct?: number;
  maxMunicipalitySharePct?: number;
  maxMunicipalityName?: string;
  wteScore: number;
  wteGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface WasteToEnergyAuditOptions {
  /** Minimum plant waste utilization % (default 88.0%; fail < 75.0%) */
  minUtilizationPct?: number;
  failUtilizationPct?: number;
  /** Minimum boiler/grate availability % (default 88.0%; fail < 78.0%) */
  minBoilerAvailabilityPct?: number;
  failBoilerAvailabilityPct?: number;
  /** Minimum put-or-pay contracted tipping share % (default 65.0%; fail < 45.0%) */
  minPutOrPaySharePct?: number;
  failPutOrPaySharePct?: number;
  /** Minimum EBITDA margin % (default 32.0%; fail < 18.0%) */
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
  /** Minimum waste-supply put-or-pay WALT yrs (default 12.0; fail < 5.0) */
  minSupplyWaltYrs?: number;
  failSupplyWaltYrs?: number;
  /** Minimum IG host-municipality share % (default 75.0%; fail < 50.0%) */
  minIgSharePct?: number;
  failIgSharePct?: number;
  /** Maximum single municipality concentration % (default 40.0%; fail > 60.0%) */
  maxMunicipalitySharePct?: number;
  failMunicipalitySharePct?: number;
  /** Currency tie materiality threshold (default 1.0) */
  materiality?: number;
  currency?: string;
}

export interface WasteToEnergyAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceType: "xlsx" | "pdf";
  periodLabel: string;
  currency: string;
  overallStatus: WasteToEnergyOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: WasteToEnergyMetrics;
  municipalities: WteMunicipalityRow[];
  checks: WasteToEnergyCheck[];
  warnings: string[];
  formulaErrorCount: number;
  staleCacheCount: number;
}

interface ExtractedNumber {
  value: number;
  ref: WasteToEnergyCellRef;
  isSummarySheet: boolean;
  priority: number;
}

interface WteExtractedState {
  facilityType?: WasteToEnergyMetrics["facilityType"];
  designCapacityTpy?: ExtractedNumber;
  annualWasteTons?: ExtractedNumber;
  plantUtilizationPct?: ExtractedNumber;
  boilerAvailabilityPct?: ExtractedNumber;
  netCalorificValueMjKg?: ExtractedNumber;
  annualPowerExportMwh?: ExtractedNumber;
  powerYieldMwhPerTon?: ExtractedNumber;
  avgTippingFeePerTon?: ExtractedNumber;
  putOrPaySharePct?: ExtractedNumber;
  tippingFeeRevenue?: ExtractedNumber;
  powerSteamPpaRevenue?: ExtractedNumber;
  metalsRecoveryRevenue?: ExtractedNumber;
  carbonCreditRevenue?: ExtractedNumber;
  totalRevenue?: ExtractedNumber;
  ashDisposalCost?: ExtractedNumber;
  emissionsComplianceCost?: ExtractedNumber;
  boilerOmExpense?: ExtractedNumber;
  gaExpense?: ExtractedNumber;
  totalOpex?: ExtractedNumber;
  ebitda?: ExtractedNumber;
  ebitdaMarginPct?: ExtractedNumber;
  maintenanceCapex?: ExtractedNumber;
  cashTaxes?: ExtractedNumber;
  cfads?: ExtractedNumber;
  boilerEpcCapex?: ExtractedNumber;
  flueGasScrubbingCapex?: ExtractedNumber;
  gridInterconnectCapex?: ExtractedNumber;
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
  wasteSupplyWaltYrs?: ExtractedNumber;
  igMunicipalitySharePct?: ExtractedNumber;
  maxMunicipalitySharePct?: ExtractedNumber;
  municipalities: WteMunicipalityRow[];
  negativeFindings: Array<{ label: string; value: number; ref: WasteToEnergyCellRef }>;
  warnings: string[];
  currency: string;
  currencyExplicit: boolean;
  periodLabel: string;
  formulaErrorCount: number;
  staleCacheCount: number;
  formulaErrorRefs: WasteToEnergyCellRef[];
  staleCacheRefs: WasteToEnergyCellRef[];
  wteEvidenceScore: number;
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

const SUMMARY_SHEET_RE = /wte|efw|waste|msw|tipping|incinerat|grate|boiler|thermal\s*recovery|summary|exec|dashboard|model|cash\s*flow|project|credit|overview/i;
const UNRELATED_SHEET_RE = /\b(rng|biogas|ev\s*charg|dcfc|nevi|desalination|cold\s*storage|railcar|aircraft|aviation|district\s*energy|satellite|mining|mortgage|rmbs|c-?pace)\b/i;
const NEGATED_WTE_RE = /\b(?:(?:no|without|excluding|excludes?|not\s+an?)\s+|non[-\s]?)(?:waste[-\s]?to[-\s]?energy|\bwte\b|\befw\b|energy[-\s]?from[-\s]?waste|msw\s*(?:incinerat|thermal|tipping)|mass[-\s]?burn)\b/i;
const WTE_ANCHOR_RE = /\b(waste[-\s]?to[-\s]?energy|\bwte\b|\befw\b|energy[-\s]?from[-\s]?waste|municipal\s*solid\s*waste|\bmsw\b|tipping[-\s]?fee|mass[-\s]?burn|moving\s*grate|flue[-\s]?gas\s*(?:scrub|treat|clean)|bottom\s*ash|fly\s*ash|ferrous\s*(?:&|and)\s*non[-\s]?ferrous|put[-\s]?or[-\s]?pay\s*waste|reworld|covanta|encyclis|enfinium|hitachi\s*zosen|eew)\b/i;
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
  const ccyOpt = "(?:(?:usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|sek|nok|dkk|nzd|mxn|brl|krw|zar|aed|pln|twd|us\\$|c\\$|a\\$|nt\\$|[$€£¥₹₩])\\s*)?";
  // Check explicit parenthetical/phrase scale banners FIRST so prose like "($85/ton, in $M)" still resolves 1e6!
  if (new RegExp(`\\(\\s*(?:[^()]*?\\bin\\s+)?${ccyOpt}(?:billions?|bn|b)\\s*\\)`, "i").test(text)) return 1e9;
  if (new RegExp(`\\(\\s*(?:[^()]*?\\bin\\s+)?${ccyOpt}(?:millions?|mm|mn|m)\\s*\\)`, "i").test(text)) return 1e6;
  if (new RegExp(`\\(\\s*(?:[^()]*?\\bin\\s+)?${ccyOpt}(?:thousands?|'?000s?|k)\\s*\\)`, "i").test(text)) return 1e3;
  if (new RegExp(`\\bin\\s+${ccyOpt}(?:billions?|bn|b)\\b`, "i").test(text)) return 1e9;
  if (new RegExp(`\\bin\\s+${ccyOpt}(?:millions?|mm|mn|m)\\b`, "i").test(text)) return 1e6;
  if (new RegExp(`\\bin\\s+${ccyOpt}(?:thousands?|'?000s?|k)\\b`, "i").test(text)) return 1e3;
  if (/\$\s*(?!'?(?:000|000s)\b)\d/i.test(text)) return 1;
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
    const up = tok.toUpperCase();
    if (/^(?:AAA|AA[+-]?|A[+-]?|BBB[+-]?)$/.test(up)) return { rating: up, isIg: true };
    if (/^(?:BB[+-]?|B[+-]?|CCC[+-]?|CC|C|D|SD|RD)$/.test(up)) return { rating: up, isIg: false };
    const moody = tok.charAt(0).toUpperCase() + tok.slice(1).toLowerCase();
    if (/^(?:Aaa|Aa[1-3]|A[1-3]|Baa[1-3])$/.test(moody)) return { rating: moody, isIg: true };
    if (/^(?:Ba[1-3]|B[1-3]|Caa[1-3]|Ca)$/.test(moody)) return { rating: moody, isIg: false };
  }
  if (/\b(unrated|not\s*rated|nr\b)\b/i.test(raw)) return { rating: "NR", isIg: undefined };
  if (/\b(?:(?:non|sub|ex|no|below|not)[-\s]+(?:investment\s*grade|ig)|(?:non|sub|ex)[-\s]?ig|high\s*yield|sub[-\s]?investment|junk|speculative)\b/i.test(raw)) {
    return { rating: "Sub-IG", isIg: false };
  }
  if (/(?<![a-z-])(?:investment\s*grade|ig)\b/i.test(raw)) return { rating: "IG", isIg: true };
  return {};
}

const AMBIGUOUS_PREFIX_TOKENS = new Set([
  "city", "town", "county", "borough", "district", "regional", "metro", "metropolitan",
  "municipal", "state", "greater", "north", "south", "east", "west", "new", "royal",
  "london", "york", "essex", "kent", "surrey", "waste", "solid", "public",
]);

function normalizeMunicipalityGroup(name: string): string {
  const nfd = cleanText(name)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase();
  const stripped = nfd
    .replace(/^(?:the\s+)?(?:city|town|borough|county|municipality|district)\s+of\s+/g, "")
    .replace(/\b(inc\.?|corp\.?|llc|ltd\.?|limited|plc|holdings?|group|city\s*council|county\s*council|waste\s*(?:authority|disposal|services|partnership|management)|municipal\s*services|regional\s*disposal|solid\s*waste|sanitation|transfer\s*station|zone\s*[0-9a-z]+|phase\s*[0-9ivx]+)\b/g, " ")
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
  | "designCapacityTpy"
  | "annualWasteTons"
  | "plantUtilizationPct"
  | "boilerAvailabilityPct"
  | "netCalorificValueMjKg"
  | "annualPowerExportMwh"
  | "powerYieldMwhPerTon"
  | "avgTippingFeePerTon"
  | "putOrPaySharePct"
  | "tippingFeeRevenue"
  | "powerSteamPpaRevenue"
  | "metalsRecoveryRevenue"
  | "carbonCreditRevenue"
  | "totalRevenue"
  | "ashDisposalCost"
  | "emissionsComplianceCost"
  | "boilerOmExpense"
  | "gaExpense"
  | "totalOpex"
  | "ebitda"
  | "ebitdaMarginPct"
  | "maintenanceCapex"
  | "cashTaxes"
  | "cfads"
  | "boilerEpcCapex"
  | "flueGasScrubbingCapex"
  | "gridInterconnectCapex"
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
  | "wasteSupplyWaltYrs"
  | "igMunicipalitySharePct"
  | "maxMunicipalitySharePct";

const MONETARY_KEYS = new Set<MetricKey>([
  "tippingFeeRevenue",
  "powerSteamPpaRevenue",
  "metalsRecoveryRevenue",
  "carbonCreditRevenue",
  "totalRevenue",
  "ashDisposalCost",
  "emissionsComplianceCost",
  "boilerOmExpense",
  "gaExpense",
  "totalOpex",
  "ebitda",
  "maintenanceCapex",
  "cashTaxes",
  "cfads",
  "boilerEpcCapex",
  "flueGasScrubbingCapex",
  "gridInterconnectCapex",
  "totalProjectCapex",
  "seniorDebt",
  "annualDebtService",
  "dsraBalance",
]);

const PCT_KEYS = new Set<MetricKey>([
  "plantUtilizationPct",
  "boilerAvailabilityPct",
  "putOrPaySharePct",
  "ebitdaMarginPct",
  "ltcPct",
  "igMunicipalitySharePct",
  "maxMunicipalitySharePct",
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
  const PER_TON = "(?:\\(?\\s*(?:(?:us|c|a|nz|hk|s|mx|r|nt)?\\$|[€£¥₹₩]|[a-z]{3})?\\s*\\/(?:ton(?:ne)?|t)\\b\\s*\\)?|\\bper\\s*ton(?:ne)?\\b)";
  const PER_TON_RE = new RegExp(PER_TON, "i");
  const RATIO_GUARD_RE = /\/|\b(multiple|ratio|growth|ev|per\s*ton(?:ne)?|per\s*mwh|pct|percent|margin)\b|%/;

  // Ratios, percentages & per-ton metrics FIRST!
  if (/\bebitda\s*margin\b/.test(l)) return { key: "ebitdaMarginPct", priority: 10 };
  if (/\b(power|electricity|energy)\s*(?:conversion\s*)?yield\b|\b(?:mwh|kwh)\s*(?:per\s*ton(?:ne)?|\/ton(?:ne)?)\b/.test(l)) return { key: "powerYieldMwhPerTon", priority: 10 };
  if (
    new RegExp(`\\b(?:avg\\s*|average\\s*)?(?:tipping|gate)[-\\s]?fee\\s*${PER_TON}`, "i").test(l) ||
    (/\b(?:avg\s*|average\s*)?(?:tipping|gate)[-\s]?fee\b/.test(l) && !/\brev(?:enue)?\b/.test(l) && PER_TON_RE.test(u))
  ) {
    return { key: "avgTippingFeePerTon", priority: 10 };
  }
  if (/\b(net\s*calorific\s*value|\bncv\b|heating\s*value)\b/.test(l)) return { key: "netCalorificValueMjKg", priority: 10 };
  if (!/\b(revolver|rcf|credit|liquidity|borrowing|line\s*of\s*credit|facility\s*limit|debt|land)\b/.test(l)) {
    if (/\b(boiler|grate|turbine|plant|efw|wte)\s*availability\b|\bavailability\b/.test(l)) return { key: "boilerAvailabilityPct", priority: 10 };
    if (/\b(plant|waste|capacity|facility|grate|boiler)?\s*utilization\b/.test(l)) return { key: "plantUtilizationPct", priority: 10 };
  }
  if (new RegExp(`\\b(put[-\\s]?or[-\\s]?pay|contracted\\s*(?:waste|tipping|msw))\\s*(?:(?:tipping(?:-?fee)?|waste|supply|msw|rev(?:enue)?|tonnage)\\s*)*${PCT_SFX}`, "i").test(l)) return { key: "putOrPaySharePct", priority: 10 };
  if (/\b(ltc|loan[-\s]?to[-\s]?cost|debt[-\s]?to[-\s]?capex)\b/.test(l)) return { key: "ltcPct", priority: 10 };
  if (!/\b(?:non|sub|ex|below|not)[-\s]*(?:ig|investment[-\s]?grade)\b/.test(l)) {
    if (new RegExp(`(?<![a-z-])(?:ig|investment[-\\s]?grade)\\s*(?:(?:host|municipalit(?:y|ies)|municipal|authorit(?:y|ies)|councils?|counterpart(?:y|ies)|customers?)\\s*)*${PCT_SFX}`, "i").test(l)) {
      return { key: "igMunicipalitySharePct", priority: 10 };
    }
  }
  if (new RegExp(`\\b(max|top|largest|single)\\s*(?:(?:host|municipalit(?:y|ies)|municipal|authorit(?:y|ies)|councils?|counterpart(?:y|ies)|customers?)\\s*)+(?:concentration|exposure|${PCT_SFX})`, "i").test(l)) {
    return { key: "maxMunicipalitySharePct", priority: 10 };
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
  if (!/\b(year|date)\b/.test(l) && /\b(concession|site|ground\s*lease|p3|efw\s*franchise)\s*(?:remaining\s*)?(?:tenor|term|life|walt|maturity)\b/.test(l)) return { key: "concessionTenorYrs", priority: 10 };
  if (!/\b(year|date)\b/.test(l) && /\b(debt|senior\s*debt|loan|facility|bond)\s*(?:remaining\s*)?(?:tenor|term|maturity)\b/.test(l)) return { key: "debtTenorYrs", priority: 10 };
  if (!/\b(year|date)\b/.test(l) && /\b(waste[-\s]?supply|put[-\s]?or[-\s]?pay|municipal|tipping)\s*(?:contract\s*)?(?:walt|weighted\s*avg\s*(?:life|term)|tenor|term)\b|\bwalt\b/.test(l)) return { key: "wasteSupplyWaltYrs", priority: 10 };

  // Physical Capacities & Output
  if (/\b(design|nameplate|permitted|rated)\s*(?:waste\s*|msw\s*|processing\s*)?capacity\b/.test(l)) return { key: "designCapacityTpy", priority: 10 };
  if (/\b(annual\s*)?(?:msw|waste)\s*(?:processed|throughput|intake|tonnage|volume|combusted)\b/.test(l) && !/\brev(?:enue)?\b/.test(l)) return { key: "annualWasteTons", priority: 10 };
  if (/\b(annual\s*)?(?:net\s*)?(?:power|electricity|energy)\s*(?:exported|generated|output|sales\s*volume|mwh|gwh)\b/.test(l) && !/\brev(?:enue)?\b/.test(l)) return { key: "annualPowerExportMwh", priority: 10 };

  // Revenue Stack (explicit Total FIRST; exclude per-ton, ratios, growth & % share!)
  if (!/\b(per\s*ton(?:ne)?|share|pct|percent|growth|deferred|multiple|ratio)\b|\/ton(?:ne)?|%|\/|\bev\b/i.test(l)) {
    if (/\btotal\s+(?:wte\s*|efw\s*|facility\s*|project\s*|gross\s*|net\s*|operating\s*)?rev(?:enue|enues)\b/.test(l)) return { key: "totalRevenue", priority: 10 };
    if (/\b(municipal\s*|msw\s*)?tipping(?:[-\s]?fee)?\s*rev(?:enue)?\b|\bwaste\s*disposal\s*rev(?:enue)?\b/.test(l)) return { key: "tippingFeeRevenue", priority: 10 };
    if (/\b(power|electricity|steam|heat|ppa|energy)\s*(?:(?:&|and)\s*steam\s*)?(?:ppa\s*)?(?:sales?\s*)?rev(?:enue)?\b/.test(l)) return { key: "powerSteamPpaRevenue", priority: 10 };
    if (/\b(metals?|ferrous|non[-\s]?ferrous|scrap|ash\s*(?:disposal|aggregate)|recycl\w*)\s*(?:recovery\s*)?rev(?:enue)?\b/.test(l)) return { key: "metalsRecoveryRevenue", priority: 10 };
    if (/\b(carbon|roc|rec|renewable|green|emission)\s*(?:credits?\s*|certificates?\s*)?rev(?:enue)?\b/.test(l)) return { key: "carbonCreditRevenue", priority: 10 };
    if (/\b(?:wte|efw|project|facility|operating|gross|net)\s*rev(?:enue|enues)\b/.test(l)) return { key: "totalRevenue", priority: 9 };
  }

  // OpEx, EBITDA & CFADS
  if (!RATIO_GUARD_RE.test(l)) {
    if (/\btotal\s+(?:wte\s*|efw\s*|plant\s*|boiler\s*|project\s*)?(?:operating\s*(?:expenses?|costs?)|opex)\b/.test(l)) return { key: "totalOpex", priority: 10 };
    if (/\b(ash|bottom\s*ash|fly\s*ash|residue)\s*(?:disposal|management|handling|landfill)?\s*(?:cost|costs|expense|opex)\b/.test(l)) return { key: "ashDisposalCost", priority: 10 };
    if (/\b(flue[-\s]?gas|emissions?|scrubb\w*|reagent|lime|urea|environmental)\s*(?:compliance\s*|treatment\s*)?(?:cost|costs|expense|opex)\b/.test(l)) return { key: "emissionsComplianceCost", priority: 10 };
    if (!/\bcapex\b/.test(l) && /\b(boiler|grate|turbine|plant|efw|wte)\s*(?:o&m|o\s*&\s*m|maintenance|operations?\s*(?:&|and)\s*maintenance|opex|operating\s*expense)\b/.test(l)) return { key: "boilerOmExpense", priority: 10 };
    if (!/\b(capex|headcount|fte)\b/.test(l) && /\b(g&a|g\s*&\s*a|general\s*(?:&|and)\s*admin|insurance|admin(?:istrative)?)\s*(?:expense|cost|opex)\b/.test(l)) return { key: "gaExpense", priority: 9 };
    if (/\b(?:operating\s*(?:expenses?|costs?)|opex)\b/.test(l)) return { key: "totalOpex", priority: 9 };
    if (!/\bdebt\b/.test(l) && /\b(adjusted\s*|project\s*|operating\s*)?ebitda\b/.test(l)) return { key: "ebitda", priority: 10 };
    if (/\b(?:boiler\s*|plant\s*)?(?:maintenance|sustaining|major\s*maintenance|boiler\s*overhaul|lifecycle)\s*capex\b|\bmaintenance\s*reserve\b/.test(l)) return { key: "maintenanceCapex", priority: 10 };
    if (/\b(cash\s*tax(?:es)?|income\s*tax(?:es)?|tax\s*paid)\b/.test(l)) return { key: "cashTaxes", priority: 9 };
    if (!/\bdebt\s*service\b/.test(l) && /\b(cfads|cash\s*flow\s*available\s*for\s*debt\s*service)\b/.test(l)) return { key: "cfads", priority: 10 };
  }

  // CapEx & Debt
  if (!RATIO_GUARD_RE.test(l)) {
    if (/\b(boiler|grate|epc|combustion|turbine|power\s*island)\s*capex\b/.test(l)) return { key: "boilerEpcCapex", priority: 10 };
    if (/\b(flue[-\s]?gas|emissions?\s*control|scrubb\w*|apc|baghouse|carbon\s*capture)\s*capex\b/.test(l)) return { key: "flueGasScrubbingCapex", priority: 10 };
    if (/\b(grid|steam|electrical|substation|interconnect(?:ion)?|civil)\s*capex\b/.test(l)) return { key: "gridInterconnectCapex", priority: 10 };
    if (/\btotal\s+(?:project\s*|development\s*|initial\s*|construction\s*)?capex\b|\btotal\s*project\s*cost\b/.test(l)) return { key: "totalProjectCapex", priority: 10 };
    if (/\b(?:project\s*|development\s*|initial\s*|construction\s*)?capex\b/.test(l)) return { key: "totalProjectCapex", priority: 8 };
  }
  if (!RATIO_GUARD_RE.test(l) && /\b(?:annual\s*|total\s*|senior\s*|project\s*)?debt\s*service\b|\bp&i\s*debt\s*service\b/.test(l)) return { key: "annualDebtService", priority: 10 };
  if (!/%|\/|\b(rate|spread|coupon|yield|interest|amort\w*|fee|ebitda|pct|percent|multiple|ratio)\b/.test(l) && /\b(senior\s*(?:secured\s*)?debt|project\s*debt|term\s*loan|total\s*debt|senior\s*notes|bonds?\s*outstanding|pab\s*bonds?)\b(?!\s*service)/.test(l)) return { key: "seniorDebt", priority: 9 };

  return null;
}

function applyWteUnitConversion(key: MetricKey, rawVal: number, label: string, unitHint: string, sheetScale: number, alreadyScaled = false): number {
  const lbl = label.toLowerCase();
  const u = unitHint.toLowerCase();
  const ctx = `${lbl} ${u}`;
  if (MONETARY_KEYS.has(key)) {
    if (alreadyScaled) return rawVal;
    const explicitScale = detectUnitScaleFromBanner(ctx);
    if (explicitScale !== 1) return rawVal * explicitScale;
    if (/(?:(?:us\$|c\$|a\$|nt\$|[$€£¥₹₩])\s*(?:mm|mn|m|millions?)|(?:usd|eur|gbp|cad|aud|chf)\s+(?:mm|mn|m|millions?)|\b(?:mm|mn|millions?)\b)(?=$|[\s)/,])/i.test(ctx)) return rawVal * 1e6;
    if (/(?:(?:us\$|c\$|a\$|nt\$|[$€£¥₹₩])\s*(?:k|'?000s?|thousands?)|\(\s*(?:k|'?000s?|thousands?)\s*\)|(?<![\d.,])(?:'000s?|000s)\b|\bthousands?\b)/i.test(ctx)) return rawVal * 1e3;
    return rawVal * sheetScale;
  }
  if (key === "designCapacityTpy" || key === "annualWasteTons") {
    if (alreadyScaled) return rawVal;
    const src = /\b(ktpy|ktpa|kt\/yr|kt\b|k\s*tons?|k\s*tonnes?|000s?\s*ton(?:ne)?s?|thousand\s*ton(?:ne)?s?|mtpy|mtpa|mt\/yr|mm\s*tons?|million\s*ton(?:ne)?s?|tpd|t\/d|t\/day|ton\/d|tons?\s*per\s*day|tonnes?\s*per\s*day|\/day)\b/.test(lbl) ? lbl : u;
    if (/\b(ktpy|ktpa|kt\/yr|kt|k\s*tons?|k\s*tonnes?|000s?\s*ton(?:ne)?s?|thousand\s*ton(?:ne)?s?)\b/.test(src)) return rawVal * 1e3;
    if (/\b(mtpy|mtpa|mt\/yr|mm\s*tons?|million\s*ton(?:ne)?s?)\b/.test(src)) return rawVal * 1e6;
    if (/\b(tpd|t\/d|t\/day|ton\/d|tons?\s*per\s*day|tonnes?\s*per\s*day)\b|\/day\b/.test(src)) return rawVal * 365;
    return rawVal;
  }
  if (key === "annualPowerExportMwh") {
    const src = /\b(twh|gwh|kwh|mwh)\b/.test(lbl) ? lbl : u;
    if (/\btwh\b/.test(src)) return rawVal * 1e6;
    if (/\bgwh\b/.test(src)) return rawVal * 1e3;
    if (/\bkwh\b/.test(src) && !/\bmwh\b/.test(src)) return rawVal / 1e3;
    return rawVal;
  }
  if (key === "powerYieldMwhPerTon") {
    const src = /\b(kwh|mwh)\b/.test(lbl) ? lbl : u;
    if (/\bkwh\b/.test(src) && !/\bmwh\b/.test(src)) return rawVal / 1e3;
    return rawVal;
  }
  if (key === "concessionTenorYrs" || key === "debtTenorYrs" || key === "wasteSupplyWaltYrs") {
    const src = /\b(months?|mos\.?|years?|yrs?)\b/.test(lbl) ? lbl : u;
    if (/\bmonths?\b|\bmos\.?\b/.test(src) && !/\byears?\b|\byrs?\b/.test(src)) return rawVal / 12;
    return rawVal;
  }
  if (key === "dsraMonths") {
    const src = /\b(months?|mos\.?|years?|yrs?)\b/.test(lbl) ? lbl : u;
    if (/\byears?\b|\byrs?\b/.test(src) && !/\bmonths?\b|\bmos\.?\b/.test(src)) return rawVal * 12;
    return rawVal;
  }
  return rawVal;
}

function recordExtracted(
  state: WteExtractedState,
  key: MetricKey,
  value: number,
  ref: WasteToEnergyCellRef,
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

function detectFacilityType(text: string): WasteToEnergyMetrics["facilityType"] {
  if (/\b(rdf|gasification|pyrolysis|fluidized\s*bed)\b/i.test(text)) return "RDF_GASIFICATION";
  if (/\b(chp|district\s*heating|combined\s*heat|steam\s*export)\b/i.test(text)) return "CHP_WTE";
  if (/\b(mass[-\s]?burn|moving\s*grate)\b/i.test(text)) return "MASS_BURN_GRATE";
  if (/\b(municipal\s*(?:efw|wte|p3|energy[-\s]?from[-\s]?waste|waste[-\s]?to[-\s]?energy)|council\s*concession|p3\s*waste|public[-\s]?private)\b/i.test(text)) return "MUNICIPAL_EFW_P3";
  if (/\b(waste[-\s]?to[-\s]?energy|energy[-\s]?from[-\s]?waste|\bwte\b|\befw\b)\b/i.test(text)) return "MASS_BURN_GRATE";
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

function extractFromXlsx(wb: XlsxWorkbookModel, opts: WasteToEnergyAuditOptions): WteExtractedState {
  const state: WteExtractedState = {
    municipalities: [],
    negativeFindings: [],
    warnings: [],
    currency: opts.currency && VALID_CCYS.has(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : "USD",
    currencyExplicit: Boolean(opts.currency && VALID_CCYS.has(opts.currency.toUpperCase())),
    periodLabel: "Current Period",
    formulaErrorCount: 0,
    staleCacheCount: 0,
    formulaErrorRefs: [],
    staleCacheRefs: [],
    wteEvidenceScore: 0,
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
    const pushNegUnique = (label: string, value: number, ref: WasteToEnergyCellRef) => {
      if (!state.negativeFindings.some((f) => f.ref.sheet === ref.sheet && f.ref.address === ref.address)) {
        state.negativeFindings.push({ label, value, ref });
      }
    };
    const muniSummaryMap = new Map<string, boolean>();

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
        if (NEGATED_WTE_RE.test(txt)) continue;
        if (WTE_ANCHOR_RE.test(txt)) state.wteEvidenceScore += 3;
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

    let muniHeaderRow = -1;
    let muniCols = { name: -1, rating: -1, tons: -1, rev: -1, share: -1, tonsHdr: "", revHdr: "" };
    const sortedRows = [...rowsMap.keys()].sort((a, b) => a - b);

    for (const r of sortedRows) {
      const cells = (rowsMap.get(r) ?? []).slice().sort((a, b) => a.col - b.col);
      let nameCol = -1, ratingCol = -1, tonsCol = -1, revCol = -1, shareCol = -1;
      let tonsHdr = "", revHdr = "";
      for (const c of cells) {
        const t = getCellStr(c).toLowerCase();
        if (!t) continue;
        if (/\b(municipality|municipal\s*authority|waste\s*authority|council|host\s*community|county|city|town|borough|district|counterparty|customer|supplier)\b/.test(t) && !/\b(share|%|concentration|mix|rev|revenue)\b/.test(t)) {
          nameCol = c.col;
        } else if (/\b(credit\s*rating|rating|s&p|moody|fitch)\b/.test(t)) {
          ratingCol = c.col;
        } else if (/\b(annual\s*)?(tons?|tonnes?|tonnage|tpy|volume|waste)\b/.test(t) && !/\b(rev|revenue|fee|price|rate|per\s*ton)\b|\/ton|\/t\b/.test(t)) {
          tonsCol = c.col;
          tonsHdr = t;
        } else if (/\b(annual\s*)?(tipping\s*)?(rev|revenue|billing|fees?)\b/.test(t) && !/\b(share|%|pct|per\s*ton|\/ton|\/t)\b/.test(t)) {
          revCol = c.col;
          revHdr = t;
        } else if (/\b(share|%|pct|weight|allocation|mix)\b/.test(t)) {
          shareCol = c.col;
        }
      }
      if (nameCol >= 0 && (ratingCol >= 0 || tonsCol >= 0 || revCol >= 0 || shareCol >= 0)) {
        muniHeaderRow = r;
        muniCols = { name: nameCol, rating: ratingCol, tons: tonsCol, rev: revCol, share: shareCol, tonsHdr, revHdr };
        continue;
      }

      if (muniHeaderRow > 0 && r > muniHeaderRow) {
        const nameCell = cells.find((c) => c.col === muniCols.name);
        const nameTxt = getCellStr(nameCell);
        if (!nameTxt || /^(total|subtotal|weighted\s*avg|summary|check|metric|notes?|warnings?)/i.test(nameTxt)) {
          muniHeaderRow = -1;
        } else {
          const ratingCell = muniCols.rating >= 0 ? cells.find((c) => c.col === muniCols.rating) : undefined;
          const tonsCell = muniCols.tons >= 0 ? cells.find((c) => c.col === muniCols.tons) : undefined;
          const revCell = muniCols.rev >= 0 ? cells.find((c) => c.col === muniCols.rev) : undefined;
          const shareCell = muniCols.share >= 0 ? cells.find((c) => c.col === muniCols.share) : undefined;

          const ratingTxtRaw = getCellStr(ratingCell);
          const ratingTxt = ratingTxtRaw || undefined;
          const parsedRat = classifyCreditRating(ratingTxt);
          const rawTons = tonsCell ? getNumericCellValue(tonsCell) : null;
          const rawRev = revCell ? getNumericCellValue(revCell) : null;
          const rawShare = shareCell ? getNumericCellValue(shareCell) : null;

          if (parsedRat.rating || rawTons !== null || rawRev !== null || rawShare !== null) {
            const refs: WasteToEnergyCellRef[] = [];
            if (nameCell) refs.push({ sheet: sheet.name, address: nameCell.address, label: nameTxt });
            let tonsVal: number | undefined;
            let tonsRef: WasteToEnergyCellRef | undefined;
            if (rawTons !== null && tonsCell) {
              tonsVal = applyWteUnitConversion("annualWasteTons", rawTons.value, muniCols.tonsHdr, "", 1, rawTons.alreadyScaled);
              tonsRef = { sheet: sheet.name, address: tonsCell.address, label: `${nameTxt} Annual Tonnage` };
              refs.push(tonsRef);
              if (tonsVal < 0) pushNegUnique(`${nameTxt} Annual Tonnage`, tonsVal, tonsRef);
            }
            let revVal: number | undefined;
            let revRef: WasteToEnergyCellRef | undefined;
            if (rawRev !== null && revCell) {
              revVal = applyWteUnitConversion("totalRevenue", rawRev.value, muniCols.revHdr, "", sheetScale, rawRev.alreadyScaled);
              revRef = { sheet: sheet.name, address: revCell.address, label: `${nameTxt} Tipping Revenue` };
              refs.push(revRef);
              if (revVal < 0) pushNegUnique(`${nameTxt} Tipping Revenue`, revVal, revRef);
            }
            let shareVal: number | undefined;
            let shareRef: WasteToEnergyCellRef | undefined;
            if (rawShare !== null && shareCell) {
              shareVal = normalizePctValue(rawShare.value, shareCell.numFmt, rawShare.rawStr);
              shareRef = { sheet: sheet.name, address: shareCell.address, label: `${nameTxt} Share` };
              refs.push(shareRef);
              if (shareVal < 0) pushNegUnique(`${nameTxt} Share (%)`, shareVal, shareRef);
            }
            const normKey = cleanText(nameTxt).toLowerCase();
            const exIdx = state.municipalities.findIndex((ex) => cleanText(ex.municipality).toLowerCase() === normKey);
            const cand: WteMunicipalityRow = {
              municipality: nameTxt,
              municipalityGroup: normalizeMunicipalityGroup(nameTxt),
              creditRating: parsedRat.rating ?? (ratingTxt && !/^[-—–]+$/.test(ratingTxt) ? ratingTxt : undefined),
              isInvestmentGrade: parsedRat.isIg,
              annualTons: tonsVal,
              annualTippingRevenue: revVal,
              sharePct: shareVal,
              refs,
              tonsRef,
              revenueRef: revRef,
              shareRef,
            };
            if (exIdx < 0) {
              state.municipalities.push(cand);
              muniSummaryMap.set(normKey, isSummarySheet);
            } else {
              const ex = state.municipalities[exIdx]!;
              const preferCand = isSummarySheet && !muniSummaryMap.get(normKey);
              const merged: WteMunicipalityRow = {
                municipality: preferCand ? cand.municipality : ex.municipality,
                municipalityGroup: preferCand ? cand.municipalityGroup : ex.municipalityGroup,
                creditRating: preferCand ? (cand.creditRating ?? ex.creditRating) : (ex.creditRating ?? cand.creditRating),
                isInvestmentGrade: preferCand ? (cand.isInvestmentGrade ?? ex.isInvestmentGrade) : (ex.isInvestmentGrade ?? cand.isInvestmentGrade),
                annualTons: preferCand ? (cand.annualTons ?? ex.annualTons) : (ex.annualTons ?? cand.annualTons),
                annualTippingRevenue: preferCand ? (cand.annualTippingRevenue ?? ex.annualTippingRevenue) : (ex.annualTippingRevenue ?? cand.annualTippingRevenue),
                sharePct: preferCand ? (cand.sharePct ?? ex.sharePct) : (ex.sharePct ?? cand.sharePct),
                refs: [...ex.refs, ...cand.refs],
                tonsRef: preferCand ? (cand.tonsRef ?? ex.tonsRef) : (ex.tonsRef ?? cand.tonsRef),
                revenueRef: preferCand ? (cand.revenueRef ?? ex.revenueRef) : (ex.revenueRef ?? cand.revenueRef),
                shareRef: preferCand ? (cand.shareRef ?? ex.shareRef) : (ex.shareRef ?? cand.shareRef),
              };
              state.municipalities[exIdx] = merged;
              if (isSummarySheet) muniSummaryMap.set(normKey, true);
            }
            continue;
          } else {
            muniHeaderRow = -1;
          }
        }
      }

      for (let i = 0; i < cells.length; i++) {
        const labelCell = cells[i]!;
        const labelTxt = getCellStr(labelCell);
        if (!labelTxt || NEGATED_WTE_RE.test(labelTxt)) continue;
        if (WTE_ANCHOR_RE.test(labelTxt)) state.wteEvidenceScore += 2;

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
          } else {
            const ct = getCellStr(cand);
            if (ct && ct.length <= 28) unitHint += " " + ct;
          }
        }
        if (!valueCell || numParsed === null) continue;

        const afterCell = cells.find((c) => c.col === valueCell!.col + 1);
        const afterStr = getCellStr(afterCell);
        if (afterStr && afterStr.length <= 24) {
          unitHint += " " + afterStr;
        }

        const cls = classifyMetricLabel(labelTxt, unitHint);
        if (!cls) continue;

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
          finalVal = applyWteUnitConversion(cls.key, numParsed.value, labelTxt, unitHint, sheetScale, numParsed.alreadyScaled);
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

  state.facilityType = detectFacilityType(fullBannerText + " " + wb.sheets.map((s) => s.name).join(" "));
  return state;
}

function extractFromPdf(pdf: PdfExtractionResult, opts: WasteToEnergyAuditOptions): WteExtractedState {
  const state: WteExtractedState = {
    municipalities: [],
    negativeFindings: [],
    warnings: [],
    currency: opts.currency && VALID_CCYS.has(opts.currency.toUpperCase()) ? opts.currency.toUpperCase() : "USD",
    currencyExplicit: Boolean(opts.currency && VALID_CCYS.has(opts.currency.toUpperCase())),
    periodLabel: "Current Period",
    formulaErrorCount: 0,
    staleCacheCount: 0,
    formulaErrorRefs: [],
    staleCacheRefs: [],
    wteEvidenceScore: 0,
  };

  let allText = `${pdf.fileName} `;

  for (let tIdx = 0; tIdx < pdf.tables.length; tIdx++) {
    const tbl = pdf.tables[tIdx]!;
    const hdrText = `${tbl.title || ""} ${tbl.bannerText || ""} ${tbl.headers.join(" ")}`;
    allText += " " + hdrText;
    if (!NEGATED_WTE_RE.test(hdrText) && WTE_ANCHOR_RE.test(hdrText)) {
      state.wteEvidenceScore += 3;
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

    let ratingCol = -1, tonsCol = -1, revCol = -1, shareCol = -1;
    let tonsHdr = "", revHdr = "";
    let isMuniTable = false;
    for (let hi = 0; hi < headersLower.length; hi++) {
      const h = headersLower[hi]!;
      if (/\b(municipality|municipal\s*authority|waste\s*authority|council|host\s*community|county|city|town|borough|district|counterparty|customer|supplier)\b/.test(h) && !/\b(share|%|mix)\b/.test(h)) isMuniTable = true;
      else if (/\b(credit\s*rating|rating)\b/.test(h)) ratingCol = hi;
      else if (/\b(tons?|tonnes?|tonnage|tpy|volume)\b/.test(h) && !/\b(rev|revenue|fee|price|rate|per\s*ton)\b|\/ton|\/t\b/.test(h)) { tonsCol = hi; tonsHdr = h; }
      else if (/\b(tipping\s*)?(rev|revenue|billing|fees?)\b/.test(h) && !/\b(share|%|per\s*ton|\/ton|\/t)\b/.test(h)) { revCol = hi; revHdr = h; }
      else if (/\b(share|%|pct|mix)\b/.test(h)) shareCol = hi;
    }

    if (isMuniTable && (ratingCol >= 0 || tonsCol >= 0 || revCol >= 0 || shareCol >= 0)) {
      for (const row of tbl.rows) {
        const nameTxt = cleanText(row.label);
        if (!nameTxt || row.isTotal || /^(total|subtotal|summary|weighted\s*avg)/i.test(nameTxt)) continue;
        let ratingTxt: string | undefined;
        let tonsVal: number | undefined;
        let revVal: number | undefined;
        let shVal: number | undefined;
        let tonsRef: WasteToEnergyCellRef | undefined;
        let revRef: WasteToEnergyCellRef | undefined;
        let shRef: WasteToEnergyCellRef | undefined;
        const refs: WasteToEnergyCellRef[] = [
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
          const cellRef: WasteToEnergyCellRef = {
            sheet: `PDF p.${tbl.page}`,
            address: `T${tIdx + 1}R${row.rowIndex + 1}C${ci + 1}`,
            label: `${cleanName} ${colHdr || "value"}`,
          };
          if ((ci === ratingCol || /\brating\b/.test(colHdr)) && cell.rawText) {
            const cellRat = classifyCreditRating(cell.rawText);
            if (cellRat.rating) ratingTxt = cellRat.rating;
            continue;
          }
          if (!cell.parsed) continue;
          const numVal = Number(cell.parsed.valueMicro) / 1_000_000;
          const isPerTonHdr = /\b(fee|price|rate|per\s*ton(?:ne)?)\b|\/ton(?:ne)?|\/t\b/.test(colHdr);
          const isTonsHdr = /\b(tons?|tonnes?|tonnage|tpy|volume)\b/.test(colHdr) && !/\b(rev|revenue)\b/.test(colHdr) && !isPerTonHdr;
          const isRevHdr = /\b(rev|revenue|billing|fees?)\b/.test(colHdr) && !/\b(share|%)\b/.test(colHdr) && !/\b(per\s*ton(?:ne)?|price|rate)\b|\/ton(?:ne)?|\/t\b/.test(colHdr);
          const isShHdr = /\b(share|%|pct|mix)\b/.test(colHdr) || cell.parsed.isPercent;
          if (isTonsHdr || (!isPerTonHdr && !isRevHdr && !isShHdr && ci === tonsCol)) {
            tonsVal = applyWteUnitConversion("annualWasteTons", numVal, tonsHdr || colHdr, cell.rawText, 1, cell.parsed.scaleMultiplier > 1n);
            tonsRef = cellRef;
            refs.push(cellRef);
            if (tonsVal < 0) state.negativeFindings.push({ label: `${cleanName} Annual Tonnage`, value: tonsVal, ref: cellRef });
          } else if (isRevHdr || (!isPerTonHdr && !isShHdr && ci === revCol)) {
            revVal = applyWteUnitConversion("totalRevenue", numVal, revHdr || colHdr, cell.rawText, bannerScaleNum, cell.parsed.scaleMultiplier > 1n);
            revRef = cellRef;
            refs.push(cellRef);
            if (revVal < 0) state.negativeFindings.push({ label: `${cleanName} Tipping Revenue`, value: revVal, ref: cellRef });
          } else if (isShHdr || ci === shareCol) {
            shVal = cell.parsed.isPercent ? numVal : normalizePctValue(numVal, undefined, cell.rawText);
            shRef = cellRef;
            refs.push(cellRef);
            if (shVal < 0) state.negativeFindings.push({ label: `${cleanName} Share (%)`, value: shVal, ref: cellRef });
          }
        }
        const parsedRat = classifyCreditRating(ratingTxt);
        const effRating = parsedRat.rating ?? (ratingTxt && !/^[-—–]+$/.test(ratingTxt) ? ratingTxt : undefined);
        if (!effRating && tonsVal === undefined && revVal === undefined && shVal === undefined) continue;
        const normKey = cleanText(cleanName).toLowerCase();
        const cand: WteMunicipalityRow = {
          municipality: cleanName,
          municipalityGroup: normalizeMunicipalityGroup(cleanName),
          creditRating: effRating,
          isInvestmentGrade: parsedRat.isIg,
          annualTons: tonsVal,
          annualTippingRevenue: revVal,
          sharePct: shVal,
          refs,
          tonsRef,
          revenueRef: revRef,
          shareRef: shRef,
        };
        const exIdx = state.municipalities.findIndex((ex) => cleanText(ex.municipality).toLowerCase() === normKey);
        if (exIdx < 0) {
          state.municipalities.push(cand);
        } else {
          const ex = state.municipalities[exIdx]!;
          state.municipalities[exIdx] = {
            municipality: ex.municipality,
            municipalityGroup: ex.municipalityGroup,
            creditRating: ex.creditRating ?? cand.creditRating,
            isInvestmentGrade: ex.isInvestmentGrade ?? cand.isInvestmentGrade,
            annualTons: ex.annualTons ?? cand.annualTons,
            annualTippingRevenue: ex.annualTippingRevenue ?? cand.annualTippingRevenue,
            sharePct: ex.sharePct ?? cand.sharePct,
            refs: [...ex.refs, ...cand.refs],
            tonsRef: ex.tonsRef ?? cand.tonsRef,
            revenueRef: ex.revenueRef ?? cand.revenueRef,
            shareRef: ex.shareRef ?? cand.shareRef,
          };
        }
      }
      continue;
    }

    for (const row of tbl.rows) {
      const lbl = cleanText(row.label);
      if (!lbl || NEGATED_WTE_RE.test(lbl)) continue;
      allText += " " + lbl;
      if (WTE_ANCHOR_RE.test(lbl)) state.wteEvidenceScore += 2;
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
        finalVal = applyWteUnitConversion(cls.key, numVal, lbl, `${cell.colHeader} ${cell.rawText}`, bannerScaleNum, cell.parsed.scaleMultiplier > 1n);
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
    if (NEGATED_WTE_RE.test(snippet)) continue;
    if (WTE_ANCHOR_RE.test(snippet)) state.wteEvidenceScore += 2;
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
      finalVal = applyWteUnitConversion(cls.key, numVal, nc.label, nc.rawText, 1, nc.parsed.scaleMultiplier > 1n);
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

  state.facilityType = detectFacilityType(allText);
  return state;
}

function fmtMoney(v: number, ccy: string): string {
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const isZeroDec = ccy === "JPY" || ccy === "KRW";
  const neg = v < 0;
  const a = Math.abs(v);
  const sign = neg ? "-" : "";
  if (a >= 1e12) return `${sign}${sym}${(a / 1e12).toFixed(2)}T`;
  if (a >= 1e9) return `${sign}${sym}${(a / 1e9).toFixed(2)}B`;
  if (a >= 1e6) return `${sign}${sym}${(a / 1e6).toFixed(2)}M`;
  if (a >= 1e3) return `${sign}${sym}${a.toLocaleString("en-US", { maximumFractionDigits: 0 })}`;
  return `${sign}${sym}${isZeroDec ? Math.round(a).toLocaleString("en-US") : a.toFixed(2)}`;
}

function evaluateWasteToEnergy(
  state: WteExtractedState,
  sourceName: string,
  sourceType: "xlsx" | "pdf",
  opts: WasteToEnergyAuditOptions,
): WasteToEnergyAuditReport {
  const minUtil = opts.minUtilizationPct ?? 88.0;
  const failUtil = Math.min(opts.failUtilizationPct ?? 75.0, minUtil);
  const minAvail = opts.minBoilerAvailabilityPct ?? 88.0;
  const failAvail = Math.min(opts.failBoilerAvailabilityPct ?? 78.0, minAvail);
  const minPutOrPay = opts.minPutOrPaySharePct ?? 65.0;
  const failPutOrPay = Math.min(opts.failPutOrPaySharePct ?? 45.0, minPutOrPay);
  const minEbitdaMargin = opts.minEbitdaMarginPct ?? 32.0;
  const failEbitdaMargin = Math.min(opts.failEbitdaMarginPct ?? 18.0, minEbitdaMargin);
  const maxLtc = opts.maxLtcPct ?? 65.0;
  const failLtc = Math.max(opts.failLtcPct ?? 75.0, maxLtc);
  const minDscr = opts.minDscr ?? 1.35;
  const failDscr = Math.min(opts.failDscr ?? 1.15, minDscr);
  const minLlcr = opts.minLlcr ?? 1.45;
  const failLlcr = Math.min(opts.failLlcr ?? 1.20, minLlcr);
  const minDsraMonths = opts.minDsraMonths ?? 6.0;
  const failDsraMonths = Math.min(opts.failDsraMonths ?? 3.0, minDsraMonths);
  const minConcBuf = opts.minConcessionBufferYrs ?? 5.0;
  const minWalt = opts.minSupplyWaltYrs ?? 12.0;
  const failWalt = Math.min(opts.failSupplyWaltYrs ?? 5.0, minWalt);
  const minIg = opts.minIgSharePct ?? 75.0;
  const failIg = Math.min(opts.failIgSharePct ?? 50.0, minIg);
  const maxMuni = opts.maxMunicipalitySharePct ?? 40.0;
  const failMuni = Math.max(opts.failMunicipalitySharePct ?? 60.0, maxMuni);
  const materiality = Math.max(0, opts.materiality ?? 1.0);
  const ccy = state.currency;

  const checks: WasteToEnergyCheck[] = [];
  const warnings = [...state.warnings];
  const v = (k: MetricKey) => state[k]?.value;
  const refOf = (...ks: MetricKey[]): WasteToEnergyCellRef[] =>
    ks.map((k) => state[k]?.ref).filter((r): r is WasteToEnergyCellRef => Boolean(r));

  const utilVal =
    v("plantUtilizationPct") ??
    (v("annualWasteTons") !== undefined && v("designCapacityTpy") !== undefined && v("designCapacityTpy")! > 0
      ? (v("annualWasteTons")! / v("designCapacityTpy")!) * 100
      : undefined);

  const yieldVal =
    v("powerYieldMwhPerTon") ??
    (v("annualPowerExportMwh") !== undefined && v("annualWasteTons") !== undefined && v("annualWasteTons")! > 0
      ? v("annualPowerExportMwh")! / v("annualWasteTons")!
      : undefined);

  const totalRevVal = v("totalRevenue");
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

  // Municipality table aggregation
  const repIgShareVal = v("igMunicipalitySharePct");
  const repMaxMuniShareVal = v("maxMunicipalitySharePct");
  let igShareVal = repIgShareVal;
  let maxMuniShareVal = repMaxMuniShareVal;
  let maxMuniName: string | undefined;
  let derivedIgShareVal: number | undefined;
  let derivedTopShareVal: number | undefined;
  let muniHasExplicitShares = false;
  let muniTotalShare = 0;

  if (state.municipalities.length > 0) {
    muniHasExplicitShares = state.municipalities.some((m) => m.sharePct !== undefined && m.sharePct > 0);
    const totRev = state.municipalities.reduce((a, m) => a + (m.annualTippingRevenue && m.annualTippingRevenue > 0 ? m.annualTippingRevenue : 0), 0);
    const totTons = state.municipalities.reduce((a, m) => a + (m.annualTons && m.annualTons > 0 ? m.annualTons : 0), 0);

    for (const m of state.municipalities) {
      if (m.sharePct === undefined) {
        if (totRev > 0 && m.annualTippingRevenue !== undefined && m.annualTippingRevenue >= 0) m.sharePct = (m.annualTippingRevenue / totRev) * 100;
        else if (totTons > 0 && m.annualTons !== undefined && m.annualTons >= 0) m.sharePct = (m.annualTons / totTons) * 100;
      }
    }

    muniTotalShare = state.municipalities.reduce((a, m) => a + (m.sharePct && m.sharePct > 0 ? m.sharePct : 0), 0);
    if (muniHasExplicitShares && Math.abs(muniTotalShare - 100) > 2.5) {
      warnings.push(`Municipality schedule shares sum to ${muniTotalShare.toFixed(1)}% (expected ~100.0%).`);
    }

    const groupTotals = new Map<string, { share: number; display: string }>();
    let igSum = 0;
    let ratedOrNr = 0;
    for (const m of state.municipalities) {
      const sh = m.sharePct ?? 0;
      const g = groupTotals.get(m.municipalityGroup);
      if (g) g.share += sh;
      else groupTotals.set(m.municipalityGroup, { share: sh, display: m.municipality });
      if (m.isInvestmentGrade === true) { igSum += sh; ratedOrNr += sh; }
      else if (m.isInvestmentGrade === false || m.creditRating === "NR") { ratedOrNr += sh; }
    }
    if (muniTotalShare > 0 && ratedOrNr > 0) {
      derivedIgShareVal = (igSum / muniTotalShare) * 100;
      if (igShareVal === undefined) igShareVal = derivedIgShareVal;
    }
    let topShare = -1;
    let topDisplay = "";
    for (const g of groupTotals.values()) {
      if (g.share > topShare) { topShare = g.share; topDisplay = g.display; }
    }
    if (topShare >= 0) {
      derivedTopShareVal = topShare;
      if (maxMuniShareVal === undefined) maxMuniShareVal = topShare;
      maxMuniName = topDisplay;
    }
  }

  const coreMetricCount = [
    v("designCapacityTpy"), v("annualWasteTons"), utilVal, v("boilerAvailabilityPct"),
    v("annualPowerExportMwh"), yieldVal, v("tippingFeeRevenue"), totalRevVal,
    v("totalOpex"), ebitdaVal, cfadsVal, v("totalProjectCapex"), v("seniorDebt"),
    dscrVal, v("llcr"), dsraMonthsVal, v("concessionTenorYrs"), v("wasteSupplyWaltYrs"),
  ].filter((x) => x !== undefined).length;

  const wteSpecificCount = [
    v("designCapacityTpy"), v("annualWasteTons"), v("boilerAvailabilityPct"), yieldVal,
    v("tippingFeeRevenue"), v("ashDisposalCost"), v("emissionsComplianceCost"),
    v("putOrPaySharePct"), v("avgTippingFeePerTon"), v("netCalorificValueMjKg"),
  ].filter((x) => x !== undefined).length;

  const isInsufficient = coreMetricCount < 3 || (state.wteEvidenceScore === 0 && wteSpecificCount < 2);

  // 1. WTE-01: MSW Throughput, Boiler Availability, NCV & Power Conversion Physics
  const ncvVal = v("netCalorificValueMjKg");
  if (utilVal !== undefined || v("boilerAvailabilityPct") !== undefined || yieldVal !== undefined || ncvVal !== undefined) {
    const avail = v("boilerAvailabilityPct");
    let status: WasteToEnergyCheckStatus = "PASS";
    const notes: string[] = [];

    if (utilVal !== undefined) {
      notes.push(`Plant Util ${utilVal.toFixed(1)}%`);
      if (v("plantUtilizationPct") !== undefined && v("annualWasteTons") !== undefined && v("designCapacityTpy") !== undefined && v("designCapacityTpy")! > 0) {
        const calcU = (v("annualWasteTons")! / v("designCapacityTpy")!) * 100;
        if (Math.abs(calcU - v("plantUtilizationPct")!) > 0.5) {
          status = "FAIL";
          notes.push(`Reported Util ${v("plantUtilizationPct")!.toFixed(1)}% vs Tons/Cap ${calcU.toFixed(1)}%`);
        }
      }
      if (utilVal > 105 || utilVal < failUtil) status = "FAIL";
      else if ((utilVal > 100 || utilVal < minUtil) && status === "PASS") status = "WATCH";
    }
    if (avail !== undefined) {
      notes.push(`Boiler Avail ${avail.toFixed(1)}%`);
      if (avail > 100 || avail < failAvail) status = "FAIL";
      else if (avail < minAvail && status === "PASS") status = "WATCH";
    }
    if (yieldVal !== undefined) {
      notes.push(`Power Yield ${yieldVal.toFixed(3)} MWh/ton`);
      if (v("powerYieldMwhPerTon") !== undefined && v("annualPowerExportMwh") !== undefined && v("annualWasteTons") !== undefined && v("annualWasteTons")! > 0) {
        const calcY = v("annualPowerExportMwh")! / v("annualWasteTons")!;
        if (Math.abs(calcY - v("powerYieldMwhPerTon")!) > 0.02) {
          status = "FAIL";
          notes.push(`Reported Yield ${v("powerYieldMwhPerTon")!.toFixed(3)} vs MWh/Tons ${calcY.toFixed(3)}`);
        }
      }
      if (yieldVal < 0.30 || yieldVal > 1.05) status = "FAIL";
      else if ((yieldVal < 0.45 || yieldVal > 0.90) && status === "PASS") status = "WATCH";
    }
    if (ncvVal !== undefined) {
      notes.push(`NCV ${ncvVal.toFixed(1)} MJ/kg`);
      if (ncvVal < 5.0 || ncvVal > 20.0) status = "FAIL";
      else if ((ncvVal < 7.0 || ncvVal > 15.0) && status === "PASS") status = "WATCH";
    }

    checks.push({
      id: "WTE-01",
      category: "MSW Physics & Boiler Availability",
      title: "MSW Capacity Utilization, Boiler Availability & Net Power Yield (MWh/ton)",
      status,
      expected: `Util >= ${minUtil.toFixed(1)}%, Boiler Avail >= ${minAvail.toFixed(1)}%, Yield 0.45–0.90 MWh/ton`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Thermal waste processing utilization, moving-grate boiler availability, and MWh/ton energy recovery meet institutional WtE benchmarks (${notes.join("; ")}).`
          : `Boiler availability, utilization, NCV, or MWh/ton energy recovery breaches physical/institutional limits (${notes.join("; ")}).`,
      refs: refOf("designCapacityTpy", "annualWasteTons", "plantUtilizationPct", "boilerAvailabilityPct", "annualPowerExportMwh", "powerYieldMwhPerTon", "netCalorificValueMjKg"),
    });
  }

  // 2. WTE-02: Tipping-Fee, Power/Steam PPA & Metals Recovery Revenue Stack Tie
  const revComps = [
    { label: "Tipping Fees", val: v("tippingFeeRevenue") },
    { label: "Power/Steam PPA", val: v("powerSteamPpaRevenue") },
    { label: "Metals Recovery", val: v("metalsRecoveryRevenue") },
    { label: "Carbon/ROC Credits", val: v("carbonCreditRevenue") },
  ].filter((x) => x.val !== undefined);

  const canCheckTipTie = v("avgTippingFeePerTon") !== undefined && v("annualWasteTons") !== undefined && v("tippingFeeRevenue") !== undefined;
  if ((totalRevVal !== undefined && revComps.length > 0) || canCheckTipTie) {
    const sumRev = revComps.reduce((a, b) => a + b.val!, 0);
    let status: WasteToEnergyCheckStatus = "PASS";
    let detail = "";
    if (totalRevVal !== undefined && revComps.length > 0) {
      const diff = sumRev - totalRevVal;
      const singleExceeds = revComps.some((c) => c.val! - totalRevVal > materiality);
      if (singleExceeds) {
        status = "FAIL";
        detail = `Single revenue stream exceeds Total WtE Revenue (${fmtMoney(totalRevVal, ccy)}).`;
      } else if (revComps.length >= 2) {
        if (Math.abs(diff) > materiality) {
          status = "FAIL";
          detail = `Sum of WtE revenue streams (${fmtMoney(sumRev, ccy)}) differs from Total Revenue (${fmtMoney(totalRevVal, ccy)}) by ${fmtMoney(diff, ccy)}.`;
        } else {
          detail = `WtE revenue stack ties cleanly (${revComps.map((c) => `${c.label} ${fmtMoney(c.val!, ccy)}`).join(" + ")} = ${fmtMoney(totalRevVal, ccy)}).`;
        }
      } else {
        detail = `Reported stream ${revComps[0]!.label} (${fmtMoney(revComps[0]!.val!, ccy)}) is bounded within Total Revenue (${fmtMoney(totalRevVal, ccy)}).`;
      }
    } else {
      detail = `Tipping-fee rate × annual MSW tonnage reconciliation verified.`;
    }
    // Cross-check Tipping Fee $/ton × Annual Waste Processed vs Tipping-Fee Revenue (including zero revenue!)
    if (canCheckTipTie) {
      const calcTipRev = v("avgTippingFeePerTon")! * v("annualWasteTons")!;
      const repTipRev = v("tippingFeeRevenue")!;
      if (repTipRev >= 0 && Math.abs(calcTipRev - repTipRev) > Math.max(materiality, 0.03 * Math.max(repTipRev, calcTipRev))) {
        status = "FAIL";
        detail += ` Implied Tons×TippingFee (${fmtMoney(calcTipRev, ccy)}) diverges from Tipping Revenue (${fmtMoney(repTipRev, ccy)}).`;
      }
    }
    checks.push({
      id: "WTE-02",
      category: "Tipping-Fee & PPA Revenue",
      title: "Tipping-Fee, Power/Steam PPA & Metals Recovery Revenue Reconciliation",
      status,
      expected: totalRevVal !== undefined ? fmtMoney(totalRevVal, ccy) : fmtMoney(v("avgTippingFeePerTon")! * v("annualWasteTons")!, ccy),
      actual: totalRevVal !== undefined ? fmtMoney(sumRev, ccy) : fmtMoney(v("tippingFeeRevenue")!, ccy),
      detail,
      refs: refOf("tippingFeeRevenue", "powerSteamPpaRevenue", "metalsRecoveryRevenue", "carbonCreditRevenue", "totalRevenue", "avgTippingFeePerTon", "annualWasteTons"),
    });
  }

  // 3. WTE-02B: Contracted Put-or-Pay Tipping Share
  if (v("putOrPaySharePct") !== undefined) {
    const pop = v("putOrPaySharePct")!;
    let status: WasteToEnergyCheckStatus = "PASS";
    if (pop > 100.5 || pop < failPutOrPay) status = "FAIL";
    else if (pop < minPutOrPay) status = "WATCH";
    checks.push({
      id: "WTE-02B",
      category: "Tipping-Fee & PPA Revenue",
      title: "Contracted Put-or-Pay Municipal Waste Supply Share",
      status,
      expected: `Put-or-Pay >= ${minPutOrPay.toFixed(0)}%`,
      actual: `${pop.toFixed(1)}%`,
      detail:
        status === "PASS"
          ? `High contracted put-or-pay municipal waste commitment (${pop.toFixed(1)}%) shields facility from merchant spot-waste swings.`
          : `Elevated merchant spot-waste exposure (${pop.toFixed(1)}% put-or-pay vs ${minPutOrPay.toFixed(0)}% target).`,
      refs: refOf("putOrPaySharePct"),
    });
  }

  // 4. WTE-03: Ash/Emissions/O&M OpEx Tie, EBITDA Margin & CFADS Bridge
  const opexComps = [
    { label: "Ash Disposal", val: v("ashDisposalCost") },
    { label: "Emissions/Flue-Gas", val: v("emissionsComplianceCost") },
    { label: "Boiler O&M", val: v("boilerOmExpense") },
    { label: "G&A", val: v("gaExpense") },
  ].filter((x) => x.val !== undefined);

  if (v("totalOpex") !== undefined || ebitdaVal !== undefined || cfadsVal !== undefined) {
    let status: WasteToEnergyCheckStatus = "PASS";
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
    if (ebitdaVal !== undefined && v("cfads") !== undefined) {
      if (v("maintenanceCapex") !== undefined || v("cashTaxes") !== undefined) {
        const calcCfads = ebitdaVal - (v("maintenanceCapex") ?? 0) - (v("cashTaxes") ?? 0);
        if (Math.abs(calcCfads - v("cfads")!) > materiality) {
          status = "FAIL";
          notes.push(`EBITDA - Maint CapEx - Taxes (${fmtMoney(calcCfads, ccy)}) != CFADS (${fmtMoney(v("cfads")!, ccy)})`);
        } else {
          notes.push(`CFADS ${fmtMoney(v("cfads")!, ccy)} tied`);
        }
      } else if (v("cfads")! > ebitdaVal + materiality) {
        status = "FAIL";
        notes.push(`CFADS (${fmtMoney(v("cfads")!, ccy)}) exceeds EBITDA (${fmtMoney(ebitdaVal, ccy)})`);
      }
    }

    checks.push({
      id: "WTE-03",
      category: "Ash/Emissions OpEx & CFADS",
      title: "Ash Disposal, Emissions Compliance, EBITDA Margin & CFADS Bridge",
      status,
      expected: `EBITDA Margin >= ${minEbitdaMargin.toFixed(1)}%, Exact CFADS Tie`,
      actual: notes.join(" · ") || (ebitdaVal !== undefined ? fmtMoney(ebitdaVal, ccy) : "—"),
      detail:
        status === "PASS"
          ? `Ash/emissions compliance OpEx, EBITDA margin, and CFADS bridge reconcile cleanly (${notes.join("; ")}).`
          : `OpEx/CFADS reconciliation mismatch or sub-threshold EBITDA margin (${notes.join("; ")}).`,
      refs: refOf("totalRevenue", "ashDisposalCost", "emissionsComplianceCost", "boilerOmExpense", "gaExpense", "totalOpex", "ebitda", "ebitdaMarginPct", "maintenanceCapex", "cashTaxes", "cfads"),
    });
  }

  // 5. WTE-04: Boiler/Scrubbing EPC CapEx Tie + Loan-to-Cost (LTC)
  const capexComps = [
    { label: "Boiler/Grate EPC", val: v("boilerEpcCapex") },
    { label: "Flue-Gas Scrubbing", val: v("flueGasScrubbingCapex") },
    { label: "Grid/Steam Interconnect", val: v("gridInterconnectCapex") },
  ].filter((x) => x.val !== undefined);

  if (v("totalProjectCapex") !== undefined || ltcVal !== undefined) {
    let status: WasteToEnergyCheckStatus = "PASS";
    const notes: string[] = [];
    const totCapex = v("totalProjectCapex");

    if (totCapex !== undefined && totCapex <= 0 && (v("seniorDebt") ?? 0) > 0) {
      status = "FAIL";
      notes.push(`Total CapEx (${fmtMoney(totCapex, ccy)}) <= 0 with positive Senior Debt (${fmtMoney(v("seniorDebt")!, ccy)})`);
    }
    if (totCapex !== undefined && capexComps.length > 0) {
      const sumC = capexComps.reduce((a, b) => a + b.val!, 0);
      if (capexComps.some((c) => c.val! - totCapex > materiality)) {
        status = "FAIL";
        notes.push(`Single CapEx line exceeds Total CapEx (${fmtMoney(totCapex, ccy)})`);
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
      id: "WTE-04",
      category: "EPC CapEx & Leverage",
      title: "Boiler/Flue-Gas EPC CapEx Tie & Loan-to-Cost (LTC)",
      status,
      expected: `CapEx Tie & LTC <= ${maxLtc.toFixed(1)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `EPC CapEx components reconcile cleanly and senior debt leverage fits institutional EfW guidelines (${notes.join("; ")}).`
          : `EPC CapEx tie break or elevated Loan-to-Cost leverage (${notes.join("; ")}).`,
      refs: refOf("boilerEpcCapex", "flueGasScrubbingCapex", "gridInterconnectCapex", "totalProjectCapex", "seniorDebt", "ltcPct"),
    });
  }

  // 6. WTE-05: Project DSCR, LLCR & DSRA Runway
  if (dscrVal !== undefined || v("llcr") !== undefined || dsraMonthsVal !== undefined) {
    let status: WasteToEnergyCheckStatus = "PASS";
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
      id: "WTE-05",
      category: "Debt Service Coverage",
      title: "Project DSCR, LLCR & Debt Service Reserve Runway",
      status,
      expected: `DSCR >= ${minDscr.toFixed(2)}x, LLCR >= ${minLlcr.toFixed(2)}x, DSRA >= ${minDsraMonths.toFixed(0)} mos`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Project coverage ratios and DSRA liquidity satisfy investment-grade WtE covenants (${notes.join("; ")}).`
          : `Coverage ratio mismatch or DSRA shortfall breaches project-finance covenants (${notes.join("; ")}).`,
      refs: refOf("cfads", "annualDebtService", "dscr", "llcr", "dsraBalance", "dsraMonths"),
    });
  }

  // 7. WTE-06: Concession Tail Risk & Municipal Waste-Supply Put-or-Pay WALT
  if (v("concessionTenorYrs") !== undefined || v("wasteSupplyWaltYrs") !== undefined) {
    let status: WasteToEnergyCheckStatus = "PASS";
    const notes: string[] = [];
    const concYrs = v("concessionTenorYrs");
    const debtYrs = v("debtTenorYrs");
    const waltYrs = v("wasteSupplyWaltYrs");

    if (concYrs !== undefined && concYrs <= 0) {
      status = "FAIL";
      notes.push(`Concession ${concYrs.toFixed(1)}y (expired/non-positive)`);
    } else if (concYrs !== undefined && debtYrs !== undefined) {
      const tail = concYrs - debtYrs;
      notes.push(`Concession ${concYrs.toFixed(1)}y vs Debt ${debtYrs.toFixed(1)}y (Tail ${tail >= 0 ? "+" : ""}${tail.toFixed(1)}y)`);
      if (tail < 0) status = "FAIL";
      else if (tail < minConcBuf && status === "PASS") status = "WATCH";
    } else if (concYrs !== undefined) {
      notes.push(`Concession ${concYrs.toFixed(1)}y`);
    }
    if (waltYrs !== undefined) {
      notes.push(`Supply WALT ${waltYrs.toFixed(1)}y`);
      if (waltYrs < failWalt) status = "FAIL";
      else if (waltYrs < minWalt && status === "PASS") status = "WATCH";
      if (concYrs !== undefined && concYrs > 0 && waltYrs > concYrs + 0.5) {
        status = "FAIL";
        notes.push(`Supply WALT (${waltYrs.toFixed(1)}y) exceeds Concession Tenor (${concYrs.toFixed(1)}y)`);
      }
    }

    checks.push({
      id: "WTE-06",
      category: "Concession & Supply Tenor",
      title: "Site Concession Tail Cushion & Put-or-Pay Municipal Supply WALT",
      status,
      expected: `Concession >= Debt + ${minConcBuf.toFixed(0)}y, Supply WALT >= ${minWalt.toFixed(1)}y`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Long-dated municipal waste-supply contracts and concession franchise eliminate refinancing tail risk (${notes.join("; ")}).`
          : `Concession tail buffer or waste-supply contract WALT falls below institutional standards (${notes.join("; ")}).`,
      refs: refOf("concessionTenorYrs", "debtTenorYrs", "wasteSupplyWaltYrs"),
    });
  }

  // 8. WTE-07: Host-Municipality / Waste Authority Credit Quality & Concentration
  if (igShareVal !== undefined || maxMuniShareVal !== undefined || (muniHasExplicitShares && Math.abs(muniTotalShare - 100) > 2.5)) {
    let status: WasteToEnergyCheckStatus = "PASS";
    const notes: string[] = [];
    if (muniHasExplicitShares && Math.abs(muniTotalShare - 100) > 2.5) {
      notes.push(`Schedule Shares Sum ${muniTotalShare.toFixed(1)}%`);
      if (muniTotalShare > 105 || muniTotalShare < 95) status = "FAIL";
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
    if (maxMuniShareVal !== undefined) {
      notes.push(`Top Authority ${maxMuniName ? `${maxMuniName} ` : ""}${maxMuniShareVal.toFixed(1)}%`);
      if (repMaxMuniShareVal !== undefined && derivedTopShareVal !== undefined && Math.abs(derivedTopShareVal - repMaxMuniShareVal) > 1.0) {
        status = "FAIL";
        notes.push(`Reported Top ${repMaxMuniShareVal.toFixed(1)}% vs Schedule Top ${derivedTopShareVal.toFixed(1)}%`);
      }
      const effMax = derivedTopShareVal !== undefined ? Math.max(maxMuniShareVal, derivedTopShareVal) : maxMuniShareVal;
      if (effMax > failMuni) status = "FAIL";
      else if (effMax > maxMuni && status === "PASS") status = "WATCH";
    }
    const mRefs = [
      ...refOf("igMunicipalitySharePct", "maxMunicipalitySharePct"),
      ...state.municipalities.slice(0, 6).flatMap((m) => m.refs.slice(0, 1)),
    ];
    checks.push({
      id: "WTE-07",
      category: "Municipal Credit & Concentration",
      title: "Host-Municipality / Waste Authority IG Mix & Concentration",
      status,
      expected: `IG >= ${minIg.toFixed(0)}%, Max Authority <= ${maxMuni.toFixed(0)}%`,
      actual: notes.join(" · "),
      detail:
        status === "PASS"
          ? `Host municipal authorities exhibit investment-grade credit quality and controlled concentration (${notes.join("; ")}).`
          : `Sub-investment-grade waste counterparty exposure, schedule sum mismatch, or reported-vs-schedule discrepancy (${notes.join("; ")}).`,
      refs: mRefs,
    });
  }

  // 9. WTE-NEG: Non-Negativity Guard (skipped when INCOMPLETE so failCount === 0!)
  if (state.negativeFindings.length > 0 && !isInsufficient) {
    checks.push({
      id: "WTE-NEG",
      category: "Data Integrity",
      title: "Non-Negativity Guard on Tonnage, Output, Revenues, OpEx, CapEx & Reserves",
      status: "FAIL",
      expected: "All physical, revenue, OpEx, CapEx, debt & municipal metrics >= 0",
      actual: `${state.negativeFindings.length} negative value(s)`,
      detail: `Negative values detected: ${state.negativeFindings
        .slice(0, 5)
        .map((f) => `${f.label}=${f.value} (${f.ref.sheet}!${f.ref.address})`)
        .join("; ")}.`,
      refs: state.negativeFindings.slice(0, 8).map((f) => f.ref),
    });
  } else if (state.negativeFindings.length > 0 && isInsufficient) {
    warnings.push(`${state.negativeFindings.length} negative non-signed metric value(s) detected on incomplete workbook.`);
  }

  // 10. WTE-INTEGRITY: Formula Error & Stale Cache Gate (skipped when INCOMPLETE so failCount === 0!)
  if (sourceType === "xlsx" && !isInsufficient) {
    const intStatus: WasteToEnergyCheckStatus =
      state.formulaErrorCount > 0 ? "FAIL" : state.staleCacheCount > 0 ? "WATCH" : "PASS";
    checks.push({
      id: "WTE-INTEGRITY",
      category: "Model Integrity",
      title: "Formula Error & Stale Cached Value Integrity Gate",
      status: intStatus,
      expected: "0 Formula Errors, 0 Stale Caches",
      actual: `${state.formulaErrorCount} error(s), ${state.staleCacheCount} stale cache(s)`,
      detail:
        intStatus === "PASS"
          ? "Zero Excel formula errors and zero stale cached values across the WtE workbook."
          : intStatus === "FAIL"
            ? `${state.formulaErrorCount} Excel formula error(s) detected — model fails institutional audit integrity gate.`
            : `${state.staleCacheCount} stale cached formula value(s) detected — recalculate workbook before closing.`,
      refs: [...state.formulaErrorRefs.slice(0, 4), ...state.staleCacheRefs.slice(0, 4)],
    });
  }

  if (isInsufficient) {
    checks.length = 0;
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const watchCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  let overallStatus: WasteToEnergyOverallStatus;
  if (isInsufficient) {
    overallStatus = "INCOMPLETE";
    warnings.push("Insufficient Waste-to-Energy (WtE) / MSW thermal recovery project-finance metrics detected for a full institutional audit.");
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
  const grade: WasteToEnergyMetrics["wteGrade"] =
    score >= 95 ? "A+" : score >= 88 ? "A" : score >= 76 ? "B" : score >= 62 ? "C" : score >= 45 ? "D" : "F";

  const metrics: WasteToEnergyMetrics = {
    facilityType: state.facilityType,
    designCapacityTpy: v("designCapacityTpy"),
    annualWasteTons: v("annualWasteTons"),
    plantUtilizationPct: utilVal,
    boilerAvailabilityPct: v("boilerAvailabilityPct"),
    netCalorificValueMjKg: v("netCalorificValueMjKg"),
    annualPowerExportMwh: v("annualPowerExportMwh"),
    powerYieldMwhPerTon: yieldVal,
    avgTippingFeePerTon: v("avgTippingFeePerTon"),
    putOrPaySharePct: v("putOrPaySharePct"),
    tippingFeeRevenue: v("tippingFeeRevenue"),
    powerSteamPpaRevenue: v("powerSteamPpaRevenue"),
    metalsRecoveryRevenue: v("metalsRecoveryRevenue"),
    carbonCreditRevenue: v("carbonCreditRevenue"),
    totalRevenue: totalRevVal,
    ashDisposalCost: v("ashDisposalCost"),
    emissionsComplianceCost: v("emissionsComplianceCost"),
    boilerOmExpense: v("boilerOmExpense"),
    gaExpense: v("gaExpense"),
    totalOpex: v("totalOpex"),
    ebitda: ebitdaVal,
    ebitdaMarginPct: ebitdaMarginVal,
    maintenanceCapex: v("maintenanceCapex"),
    cashTaxes: v("cashTaxes"),
    cfads: cfadsVal,
    boilerEpcCapex: v("boilerEpcCapex"),
    flueGasScrubbingCapex: v("flueGasScrubbingCapex"),
    gridInterconnectCapex: v("gridInterconnectCapex"),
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
    wasteSupplyWaltYrs: v("wasteSupplyWaltYrs"),
    igMunicipalitySharePct: igShareVal,
    maxMunicipalitySharePct: maxMuniShareVal,
    maxMunicipalityName: maxMuniName,
    wteScore: score,
    wteGrade: grade,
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
    municipalities: state.municipalities,
    checks,
    warnings,
    formulaErrorCount: state.formulaErrorCount,
    staleCacheCount: state.staleCacheCount,
  };
}

export function runWasteToEnergyAuditFromXlsx(
  wb: XlsxWorkbookModel,
  opts: WasteToEnergyAuditOptions = {},
): WasteToEnergyAuditReport {
  const state = extractFromXlsx(wb, opts);
  return evaluateWasteToEnergy(state, wb.fileName || "wte_project.xlsx", "xlsx", opts);
}

export function runWasteToEnergyAuditFromPdf(
  pdf: PdfExtractionResult,
  opts: WasteToEnergyAuditOptions = {},
): WasteToEnergyAuditReport {
  const state = extractFromPdf(pdf, opts);
  return evaluateWasteToEnergy(state, pdf.fileName || "wte_project.pdf", "pdf", opts);
}

export function formatWasteToEnergyAuditMarkdown(report: WasteToEnergyAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    `# Crossfoot Institutional Waste-to-Energy (WtE) & Municipal Thermal Recovery Audit`,
    ``,
    `- **Source:** \`${report.sourceName}\` (${report.sourceType.toUpperCase()})`,
    `- **Facility Type / Period / Currency:** ${m.facilityType ?? "UNKNOWN"} · ${report.periodLabel} (${ccy})`,
    `- **Engine Version:** v${report.engineVersion}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Score **${m.wteScore}/100 (${m.wteGrade})** (${report.passCount} PASS · ${report.watchCount} WATCH · ${report.failCount} FAIL)`,
    ``,
    `## Key WtE / EfW & Project-Finance Metrics`,
    ``,
    `| Metric | Value |`,
    `|---|---:|`,
  ];
  const escMd = (s: string) => s.replace(/\|/g, "\\|").replace(/\r?\n/g, " ");
  if (m.designCapacityTpy !== undefined) lines.push(`| Design MSW Capacity | ${Math.round(m.designCapacityTpy).toLocaleString("en-US")} tpy |`);
  if (m.annualWasteTons !== undefined) lines.push(`| Annual MSW Processed | ${Math.round(m.annualWasteTons).toLocaleString("en-US")} tons |`);
  if (m.plantUtilizationPct !== undefined) lines.push(`| Plant Utilization | ${m.plantUtilizationPct.toFixed(1)}% |`);
  if (m.boilerAvailabilityPct !== undefined) lines.push(`| Boiler Availability | ${m.boilerAvailabilityPct.toFixed(1)}% |`);
  if (m.netCalorificValueMjKg !== undefined) lines.push(`| Net Calorific Value (NCV) | ${m.netCalorificValueMjKg.toFixed(1)} MJ/kg |`);
  if (m.annualPowerExportMwh !== undefined) lines.push(`| Net Electricity Exported | ${Math.round(m.annualPowerExportMwh).toLocaleString("en-US")} MWh |`);
  if (m.powerYieldMwhPerTon !== undefined) lines.push(`| Net Power Yield | ${m.powerYieldMwhPerTon.toFixed(3)} MWh/ton |`);
  if (m.avgTippingFeePerTon !== undefined) lines.push(`| Average Tipping Fee | ${fmtMoney(m.avgTippingFeePerTon, ccy)}/ton |`);
  if (m.putOrPaySharePct !== undefined) lines.push(`| Put-or-Pay Supply Share | ${m.putOrPaySharePct.toFixed(1)}% |`);
  if (m.totalRevenue !== undefined) lines.push(`| Total WtE Revenue | ${fmtMoney(m.totalRevenue, ccy)} |`);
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
  if (m.debtTenorYrs !== undefined) lines.push(`| Senior Debt Tenor | ${m.debtTenorYrs.toFixed(1)} yrs |`);
  if (m.wasteSupplyWaltYrs !== undefined) lines.push(`| Waste-Supply WALT | ${m.wasteSupplyWaltYrs.toFixed(1)} yrs |`);
  if (m.igMunicipalitySharePct !== undefined) lines.push(`| Investment-Grade Municipal Mix | ${m.igMunicipalitySharePct.toFixed(1)}% |`);
  if (m.maxMunicipalitySharePct !== undefined) lines.push(`| Top Authority Concentration | ${m.maxMunicipalityName ? `${escMd(m.maxMunicipalityName)} · ` : ""}${m.maxMunicipalitySharePct.toFixed(1)}% |`);

  lines.push(``, `## Audit Proofs`, ``, `| ID | Status | Check | Expected | Actual |`, `|---|---|---|---|---|`);
  for (const ch of report.checks) {
    lines.push(`| ${escMd(ch.id)} | **${ch.status}** | ${escMd(ch.title)} | ${escMd(ch.expected ?? "—")} | ${escMd(ch.actual ?? "—")} |`);
  }

  if (report.municipalities.length > 0) {
    lines.push(``, `## Host-Municipality & Waste Authority Schedule`, ``, `| Authority | Parent Group | Rating | IG | Annual Tons | Tipping Revenue | Share |`, `|---|---|---|---|---:|---:|---:|`);
    for (const row of report.municipalities) {
      lines.push(
        `| ${escMd(row.municipality)} | ${escMd(row.municipalityGroup)} | ${escMd(row.creditRating ?? "—")} | ${row.isInvestmentGrade === true ? "Yes" : row.isInvestmentGrade === false && row.creditRating !== "NR" ? "No" : "Unrated"} | ${row.annualTons !== undefined ? Math.round(row.annualTons).toLocaleString("en-US") : "—"} | ${row.annualTippingRevenue !== undefined ? fmtMoney(row.annualTippingRevenue, ccy) : "—"} | ${row.sharePct !== undefined ? `${row.sharePct.toFixed(1)}%` : "—"} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings & Scope Notes`, ``);
    for (const w of report.warnings) lines.push(`- ${w}`);
  }
  return lines.join("\n") + "\n";
}
