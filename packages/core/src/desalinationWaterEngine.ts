/**
 * Crossfoot v20.7.0 — 82nd Enterprise Super-Engine:
 * Institutional Desalination (SWRO) & Water-Reclamation Public-Private-Partnership (IWP / IWPP / WPA) Project-Finance Engine
 * (ACWA Power / Veolia / IDE Technologies / Taweelah / Jubail 3A / Rabigh 3 / Hassyan / Carlsbad / Sorek / SWPC / EWEC / DEWA).
 *
 * Deterministic SWRO desalination & water-reclamation IWP/WPA project-finance audit covering:
 *  - DESAL-01A/B/C: SWRO Nameplate Capacity (m³/day, MIGD, MGD, MLD), Availability (>= 95%) & Annual Potable Water
 *    Output (Mm³/yr) Mass-Balance; Specific Energy Consumption (SEC kWh/m³ osmotic floor >= 2.0 & <= 3.6 target),
 *    Membrane Recovery Ratio (40%–55%), Membrane Replacement Life (>= 5 yrs) & LCOW ($/m³);
 *    SWRO Plant EPC + Marine Intake/Outfall CapEx Sum & Unit Capital Intensity ($/(m³/day))
 *  - DESAL-02A/B/C: Water Purchase Agreement (WPA) Two-Part Tariff (Fixed Capacity Charge >= 55% + Variable Energy/O&M
 *    Pass-Through Revenue) & Blended Tariff ($/m³) Tie; Power + Chemical/Membrane + Fixed O&M OpEx & Project CFADS Bridge;
 *    IWP Construction Sources = Uses & Senior Project Leverage LTC (<= 80%)
 *  - DESAL-03A/B: Project Debt Sizing — Min/Project DSCR (>= 1.25x) & LLCR (>= 1.35x);
 *    DSRA Liquidity Runway (>= 6 mos) & WPA Concession Tenor (>= 20 yrs & >= Senior Debt Tenor + 2-yr Tail)
 *  - DESAL-04A: Sovereign/Municipal Water Authority Offtaker Credit Quality (IG Mix >= 80%) & Non-IG Buyer Concentration
 *  - DESAL-ERR / DESAL-NEG: Fail-Closed Scoped Formula/Stale Gate (incl. #GETTING_DATA) & Physical/Financial Non-Negativity Gate
 */

import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parseFinancialNumber } from "./decimal.ts";

export type DesalCheckStatus = "PASS" | "WATCH" | "FAIL";
export type DesalOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";

export interface DesalCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface DesalCheck {
  id: string;
  category:
    | "SWRO Capacity, Availability, SEC Energy & Plant CapEx"
    | "WPA Two-Part Tariff Revenue, OpEx CFADS & Capital Stack"
    | "Project Debt Sizing (DSCR/LLCR), DSRA & WPA Concession Tail"
    | "Water Authority Offtaker Credit & Concentration"
    | "Formula & Integrity Gate";
  title: string;
  status: DesalCheckStatus;
  expected?: string;
  actual?: string;
  delta?: string;
  detail: string;
  refs: DesalCellRef[];
}

export interface DesalOfftakerRow {
  offtaker: string;
  offtakerGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  contractedM3Day?: number;
  tariffPerM3?: number;
  sharePct?: number;
  refs: DesalCellRef[];
}

export interface DesalMetrics {
  nameplateCapacityM3Day?: number;
  availabilityPct?: number;
  annualWaterOutputMm3?: number;
  specificEnergyKwhPerM3?: number;
  membraneRecoveryPct?: number;
  feedSalinityPpm?: number;
  membraneLifeYrs?: number;
  lcowPerM3?: number;
  epcSwroPlantCapex?: number;
  marineIntakeOutfallCapex?: number;
  totalProjectCapex?: number;
  unitCapexPerM3Day?: number;
  blendedWpaTariffPerM3?: number;
  wpaCapacityRevenue?: number;
  wpaVariableRevenue?: number;
  ancillaryRevenue?: number;
  totalAnnualRevenue?: number;
  capacityChargeSharePct?: number;
  annualPowerExpense?: number;
  annualChemicalMembraneExpense?: number;
  annualFixedOmExpense?: number;
  totalAnnualOpex?: number;
  projectCfads?: number;
  seniorProjectDebt?: number;
  ecaOrDfiFacility?: number;
  sponsorEquity?: number;
  totalFundingSources?: number;
  leverageLtcPct?: number;
  annualDebtService?: number;
  projectDscr?: number;
  llcr?: number;
  dsraBalance?: number;
  dsraMonths?: number;
  wpaTenorYrs?: number;
  debtTenorYrs?: number;
  igOfftakerSharePct?: number;
  maxOfftakerSharePct?: number;
  maxOfftakerName?: string;
  desalScore: number;
  desalGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface DesalAuditOptions {
  /** Minimum SWRO plant availability % (default 95.0%; fail < 85.0%) */
  minAvailabilityPct?: number;
  /** Maximum Specific Energy Consumption in kWh/m³ (default 3.6; fail > 5.2) */
  maxSecKwhPerM3?: number;
  /** Maximum SWRO unit installed CapEx per m³/day in USD/EUR/GBP (default $2,200; fail > $3,800) */
  maxCapexPerM3Day?: number;
  /** Minimum fixed WPA capacity charge share % of revenue (default 55.0%; fail < 35.0%) */
  minCapacityChargePct?: number;
  /** Maximum senior project leverage LTC % (default 80.0%; fail > 88.0%) */
  maxLeverageLtcPct?: number;
  /** Minimum project DSCR (default 1.25x; fail < 1.10x) */
  minDscr?: number;
  /** Minimum LLCR (default 1.35x; fail < 1.15x) */
  minLlcr?: number;
  /** Minimum DSRA months (default 6.0; fail < 3.0) */
  minDsraMonths?: number;
  /** Minimum WPA concession tenor in years (default 20.0; fail < 12.0) */
  minWpaTenorYrs?: number;
  /** Minimum Investment-Grade water authority/offtaker share % (default 80.0%; fail < 50.0%) */
  minIgOfftakerPct?: number;
  /** Materiality tolerance in workbook currency (default 10000; 0 = exact) */
  materialityAbs?: number;
  /** Override currency code */
  currency?: string;
}

export interface DesalAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceKind: "XLSX" | "PDF";
  currency: string;
  periodLabel: string;
  overallStatus: DesalOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: DesalMetrics;
  offtakers: DesalOfftakerRow[];
  checks: DesalCheck[];
  warnings: string[];
  summary: string;
}

interface ExtractedMetric {
  value: number;
  ref: DesalCellRef;
  label: string;
  raw?: string;
}

type MetricKey =
  | "nameplateCapacityM3Day"
  | "availabilityPct"
  | "annualWaterOutputMm3"
  | "specificEnergyKwhPerM3"
  | "membraneRecoveryPct"
  | "feedSalinityPpm"
  | "membraneLifeYrs"
  | "lcowPerM3"
  | "epcSwroPlantCapex"
  | "marineIntakeOutfallCapex"
  | "totalProjectCapex"
  | "unitCapexPerM3Day"
  | "blendedWpaTariffPerM3"
  | "wpaCapacityRevenue"
  | "wpaVariableRevenue"
  | "ancillaryRevenue"
  | "totalAnnualRevenue"
  | "capacityChargeSharePct"
  | "annualPowerExpense"
  | "annualChemicalMembraneExpense"
  | "annualFixedOmExpense"
  | "totalAnnualOpex"
  | "projectCfads"
  | "seniorProjectDebt"
  | "ecaOrDfiFacility"
  | "sponsorEquity"
  | "totalFundingSources"
  | "leverageLtcPct"
  | "annualDebtService"
  | "projectDscr"
  | "llcr"
  | "dsraBalance"
  | "dsraMonths"
  | "wpaTenorYrs"
  | "debtTenorYrs";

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
  AED: "AED ",
  SAR: "SAR ",
  ILS: "₪",
  INR: "₹",
  CNY: "¥",
  MXN: "MX$",
  BRL: "R$",
  ZAR: "R",
  NZD: "NZ$",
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

function fmtM3Day(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toLocaleString("en-US", { maximumFractionDigits: 0 })} m³/d`;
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

// RT194-03: Use underscore-safe boundaries (?<![a-z0-9]) / (?![a-z0-9]) so SWRO_IWP, WPA_Authorities, DAC_45Q_Model match accurately!
const DESAL_ANCHOR_RE =
  /(?<![a-z0-9])(?:desalination|swro|seawater\s+reverse\s+osmosis|reverse\s+osmosis\s+(?:plant|facility|desal|membrane)|water\s+purchase\s+agreement|wpa\s+(?:tariff|tenor|capacity|revenue|concession|authorit\w*)|independent\s+water\s+(?:&|and\s+)?(?:power\s+)?project|iwp|iwpp|water\s+reclamation\s+(?:plant|facility|ppp)|levelized\s+cost\s+of\s+water|lcow|specific\s+energy\s+consumption.*kwh\s*\/\s*m[³3]|kwh\s*\/\s*m[³3]|migd|brine\s+(?:outfall|discharge|salinity)|marine\s+intake\s*(?:&|and|\/)\s*outfall|swpc|ewec|dewa\s+iwp|sdcwa|carlsbad\s+desal|taweelah\s+iwp|jubail\s+3a|sorek\s+desal)(?![a-z0-9])/i;

const NEGATED_DESAL_RE =
  /(?<![a-z0-9])(?:not\s+(?:a\s+)?(?:desalination|swro|iwp|iwpp|water\s+reclamation)(?:\s+or\s+(?:desalination|swro|iwp|iwpp|water\s+reclamation))?|non[-\s]?(?:desalination|swro|iwp)|no\s+(?:desalination|swro|wpa|iwp|reverse\s+osmosis)|excludes?\s+(?:desalination|swro|wpa|water\s+reclamation)|without\s+(?:desalination|swro|wpa))(?![a-z0-9])/i;

const DESAL_SHEET_RE =
  /(?<![a-z0-9])(?:desal\w*|swro|iwp|iwpp|water|wpa|ro[\s_]*plant|membrane|intake|outfall|offtakers?|authority|authorities|debt|capex|sources|uses|cfads|waterfall|summary|model|input|assumption|dashboard|overview|project|finance)(?![a-z0-9])/i;

const UNRELATED_SHEET_RE =
  /(?<![a-z0-9])(?:dac|45q|carbon[\s_]*removal|saf|biorefinery|geothermal|egs|cpace|solar|ftth|fiber|rmbs|mortgage|nuclear|smr|offshore[\s_]*wind|lng|lithium|aviation|telecom|bess|semiconductor|clearing|continuation|stadium|eca|settlement|music|litigation|msr|timber|cat[\s_]*bond|student|credit[\s_]*card|franchise|crypto|auto[\s_]*abs|gpu|pharma|shipping)(?![a-z0-9])/i;

const EXCEL_ERR_RE =
  /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|CONNECT!|UNKNOWN!|ERROR!|CYCLE!)$/i;

const DESAL_DOMAIN_SPECIFIC_KEYS = new Set<MetricKey>([
  "nameplateCapacityM3Day",
  "annualWaterOutputMm3",
  "specificEnergyKwhPerM3",
  "membraneRecoveryPct",
  "feedSalinityPpm",
  "membraneLifeYrs",
  "lcowPerM3",
  "epcSwroPlantCapex",
  "marineIntakeOutfallCapex",
  "unitCapexPerM3Day",
  "blendedWpaTariffPerM3",
  "wpaCapacityRevenue",
  "wpaVariableRevenue",
  "capacityChargeSharePct",
  "annualChemicalMembraneExpense",
  "wpaTenorYrs",
]);

function detectCurrencyFromText(text: string): string | undefined {
  // RT194-02: Inspect Excel locale tags [$<sym>-<lcid>] FIRST, then prefixed-dollar & non-USD codes BEFORE bare "$"!
  const localeMatch = text.match(/\[\$([^-\]]+)(?:-[^\]]+)?\]/);
  const probe = localeMatch ? localeMatch[1]! : text;
  if (/\bAED\b/i.test(probe)) return "AED";
  if (/\bSAR\b/i.test(probe)) return "SAR";
  if (/\bILS\b|₪/i.test(probe)) return "ILS";
  if (/\bEUR\b|€/i.test(probe)) return "EUR";
  if (/\bGBP\b|£/i.test(probe)) return "GBP";
  if (/\bAUD\b|A\$/i.test(probe)) return "AUD";
  if (/\bCAD\b|C\$/i.test(probe)) return "CAD";
  if (/\bNZD\b|NZ\$/i.test(probe)) return "NZD";
  if (/\bSGD\b|S\$/i.test(probe)) return "SGD";
  if (/\bHKD\b|HK\$/i.test(probe)) return "HKD";
  if (/\bMXN\b|MX\$/i.test(probe)) return "MXN";
  if (/\bBRL\b|R\$/i.test(probe)) return "BRL";
  if (/\bINR\b|₹/i.test(probe)) return "INR";
  if (/\bKRW\b|₩/i.test(probe)) return "KRW";
  if (/\bCNY\b|CN¥/i.test(probe)) return "CNY";
  if (/\bJPY\b|¥/i.test(probe)) return "JPY";
  if (/\bCHF\b/i.test(probe)) return "CHF";
  if (/\bZAR\b/i.test(probe)) return "ZAR";
  if (/\bTWD\b|NT\$/i.test(probe)) return "TWD";
  if (/\bSEK\b/i.test(probe)) return "SEK";
  if (/\bNOK\b/i.test(probe)) return "NOK";
  if (/\bDKK\b/i.test(probe)) return "DKK";
  if (/\bPLN\b/i.test(probe)) return "PLN";
  // Strip Excel [$...-...] tags before bare "$" check!
  const cleanedForUsd = text.replace(/\[\$[^\]]*\]/g, "");
  if (/\b(?:USD|US\$)\b|\$/i.test(cleanedForUsd)) return "USD";
  return undefined;
}

function detectScaleFromHeader(text: string): number {
  const s = text.toLowerCase();
  // RT194-12: Require explicit financial/scale context and reject prose like "2 million residents" / "100 thousand households"!
  if (/\b(?:millions?|billions?|thousands?)\s+(?:residents?|people|households?|customers?|citizens?|liters?|litres?|gallons?|m[³3]|tons?|tonnes?|cubic)\b/.test(s)) {
    return 1;
  }
  if (/(?:^|[\s(\[])(?:in\s+(?:usd|eur|gbp|aed|sar|aud|cad|sgd|ils|chf|jpy|\$|€|£)?\s*(?:billions?|bn)|(?:usd|eur|gbp|aed|sar|aud|cad|sgd|ils|chf|jpy|\$|€|£)\s*(?:billions?|bn|b)|\(\s*(?:billions?|bn|\$b|€b|£b)\s*\))(?:$|[\s)\],;:])/.test(s)) return 1e9;
  if (/(?:^|[\s(\[])(?:in\s+(?:usd|eur|gbp|aed|sar|aud|cad|sgd|ils|chf|jpy|\$|€|£)?\s*(?:millions?|mm|mn)|(?:usd|eur|gbp|aed|sar|aud|cad|sgd|ils|chf|jpy|\$|€|£)\s*(?:millions?|mm|mn|m)|\(\s*(?:millions?|mm|mn|\$m|€m|£m)\s*\))(?:$|[\s)\],;:])/.test(s)) return 1e6;
  if (/(?:^|[\s(\[])(?:in\s+(?:usd|eur|gbp|aed|sar|aud|cad|sgd|ils|chf|jpy|\$|€|£)?\s*(?:thousands?|'000|000s)|(?:usd|eur|gbp|aed|sar|aud|cad|sgd|ils|chf|jpy|\$|€|£)\s*(?:thousands?|k)|\(\s*(?:thousands?|\$k|€k|£k|'000|000s)\s*\))(?:$|[\s)\],;:])/.test(s)) return 1e3;
  return 1;
}

function isUnitMetricKey(key: MetricKey): boolean {
  return (
    key === "nameplateCapacityM3Day" ||
    key === "availabilityPct" ||
    key === "annualWaterOutputMm3" ||
    key === "specificEnergyKwhPerM3" ||
    key === "membraneRecoveryPct" ||
    key === "feedSalinityPpm" ||
    key === "membraneLifeYrs" ||
    key === "lcowPerM3" ||
    key === "unitCapexPerM3Day" ||
    key === "blendedWpaTariffPerM3" ||
    key === "capacityChargeSharePct" ||
    key === "leverageLtcPct" ||
    key === "projectDscr" ||
    key === "llcr" ||
    key === "dsraMonths" ||
    key === "wpaTenorYrs" ||
    key === "debtTenorYrs"
  );
}

function isPctMetricKey(key: MetricKey): boolean {
  return (
    key === "availabilityPct" ||
    key === "membraneRecoveryPct" ||
    key === "capacityChargeSharePct" ||
    key === "leverageLtcPct"
  );
}

function normalizeCapacityM3Day(val: number, context: string): number {
  const c = context.toLowerCase();
  if (/\bmigd\b/.test(c)) return val * 4_546.09;
  if (/\bmgd\b/.test(c)) return val * 3_785.41;
  if (/\bmld\b|\bkm[³3]\s*\/\s*d/.test(c)) return val * 1_000;
  return val;
}

function normalizeAnnualMm3(val: number, context: string): number {
  const c = context.toLowerCase();
  if (/\bmm[³3]\b|\bmcm\b|\bmillion\s+m[³3]|\bgl\s*\/\s*yr/.test(c)) return val;
  if (/\bm[³3]\s*\/\s*yr/.test(c) && Math.abs(val) > 50_000) return val / 1e6;
  return val;
}

function normalizePctValue(val: number, excelPctFmt?: string | boolean, raw?: string): number {
  if (raw && raw.includes("%")) return val;
  const hasExcelPct = typeof excelPctFmt === "boolean" ? excelPctFmt : Boolean(excelPctFmt && excelPctFmt.includes("%"));
  if (hasExcelPct && Math.abs(val) <= 1.5) return val * 100;
  if (!hasExcelPct && Math.abs(val) > 0 && Math.abs(val) <= 1.0) return val * 100;
  return val;
}

function parseFlexibleNumber(raw: string, bannerScale = 1): number | undefined {
  const s = cleanText(raw);
  if (!s || s === "-" || s === "—" || s === "–" || /^n\/?a$/i.test(s)) return undefined;
  // RT194-01: Strip global ISO-4217 codes & prefixed symbols (AED, SAR, ILS/₪, KRW/₩, INR/₹, S$, HK$, MX$, R$, NZ$, A$, C$, etc.) BEFORE parseFinancialNumber!
  const strippedCcy = s
    .replace(/^(?:(?:US|MX|HK|NZ|NT|CN)\$|[ACSR]\$|CN¥|\b(?:USD|EUR|GBP|AED|SAR|ILS|KRW|INR|CNY|SGD|HKD|MXN|BRL|ZAR|NZD|TWD|CHF|CAD|AUD|JPY|SEK|NOK|DKK|PLN)\b|[₪₩₹$€£¥])\s*/i, "")
    .replace(/\s*(?:m[³3]\/d(?:ay)?|m[³3]\/yr|mm[³3]\/yr|mcm\/yr|migd|mgd|mld|kwh\/m[³3]|wh\/m[³3]|ppm|mg\/l|\/m[³3]\/d(?:ay)?|\/\(m[³3]\/d(?:ay)?\)|\/m[³3]|yrs?|years?|mos?|months?|x)\s*$/i, "")
    .trim();
  const parsed = parseFinancialNumber(strippedCcy, {
    bannerScale: BigInt(Math.round(bannerScale)),
  });
  if (parsed) {
    return Number(parsed.valueMicro) / 1_000_000;
  }
  const numMatch = strippedCcy.match(/^([+-]?\d[\d,]*(?:\.\d+)?)$/);
  if (numMatch) {
    const n = Number(numMatch[1]!.replace(/,/g, ""));
    return Number.isFinite(n) ? n * bannerScale : undefined;
  }
  return undefined;
}

function classifyMetricLabel(rawLabel: string): MetricKey | undefined {
  const l = cleanText(rawLabel).toLowerCase();
  if (!l || l.length < 2) return undefined;

  // Distractor guards (RT194-17: exclude Covenant/Target/Minimum Required rows!)
  if (
    /\b(?:sensitivity|downside\s+case|upside\s+case|stress\s+case|covenant|target\b|minimum\s+.*required|maximum\s+.*allowed|benchmark|peer\s+avg|industry\s+avg|prior\s+year|illustrative|example)\b/.test(
      l,
    )
  ) {
    return undefined;
  }

  // Capacity, Availability & Potable Output
  if (/\b(?:nameplate|design|installed|contracted\s+plant|swro|desal(?:ination)?)\b.*\b(?:capacity|m[³3]\/d|migd|mgd|mld)\b/.test(l) && !/\b(?:capex|cost|revenue|charge|share|%|pct)\b/.test(l)) {
    return "nameplateCapacityM3Day";
  }
  if (/\b(?:plant\s+)?(?:availability|utilization|operating\s+factor|uptime)\b/.test(l)) {
    return "availabilityPct";
  }
  if (/\b(?:annual|total)\s*(?:potable\s+|desalinated\s+|reclaimed\s+)?(?:water\s+)?(?:output|production|volume|delivery|mm[³3]|mcm)\b/.test(l) && !/\b(?:revenue|tariff|price|cost|expense)\b/.test(l)) {
    return "annualWaterOutputMm3";
  }

  // Energy, Membrane & LCOW
  if (/\b(?:sec|specific\s+energy(?:\s+consumption)?|swro\s+energy\s+intensity)\b/.test(l) && !/\b(?:expense|cost|opex)\b/.test(l)) {
    return "specificEnergyKwhPerM3";
  }
  if (/\b(?:membrane|ro|swro)\b.*\b(?:recovery(?:\s+ratio|\s+rate)?)\b/.test(l)) {
    return "membraneRecoveryPct";
  }
  if (/\b(?:feed\s+)?(?:salinity|tds|total\s+dissolved\s+solids)\b/.test(l)) {
    return "feedSalinityPpm";
  }
  if (/\b(?:membrane)\b.*\b(?:life(?:time)?|replacement\s+cycle|longevity|warranty)\b/.test(l)) {
    return "membraneLifeYrs";
  }
  if (/\b(?:lcow|levelized\s+cost\s+of\s+water)\b/.test(l)) {
    return "lcowPerM3";
  }

  // CapEx & Capital Stack (check totalProjectCapex BEFORE sub-components!)
  if (/\b(?:unit|specific)\s*(?:installed\s+)?(?:capex|capital\s+cost|capital\s+intensity)\b/.test(l) || /\b(?:capex|capital\s+cost)\s*(?:per\s+m[³3]|\/\s*\(?m[³3]\/d)\b/.test(l)) {
    return "unitCapexPerM3Day";
  }
  if (/\b(?:total)\s*(?:project\s+|installed\s+|iwp\s+|swro\s+(?:plant\s+)?)?(?:capex|capital\s+cost|uses\s+of\s+funds|project\s+uses)\b/.test(l)) {
    return "totalProjectCapex";
  }
  if (/\b(?:epc|swro\s+plant|ro\s+plant|desal(?:ination)?\s+plant|treatment\s+plant)\b.*\b(?:capex|capital\s+cost|construction)\b/.test(l)) {
    return "epcSwroPlantCapex";
  }
  if (/\b(?:marine|intake|outfall|subsea|brine\s+diffuser|bop|balance\s+of\s+plant)\b.*\b(?:capex|capital\s+cost|construction)\b/.test(l)) {
    return "marineIntakeOutfallCapex";
  }

  // WPA Revenue Stack
  if (/\b(?:blended|weighted\s+avg|average|contracted)?\s*(?:wpa|water\s+purchase|water)\b.*(?:\/\s*m[³3]|\b(?:tariff|price|rate|per\s+m[³3])\b)/.test(l) && !/\b(?:revenue|annual|total)\b/.test(l)) {
    return "blendedWpaTariffPerM3";
  }
  if (/\b(?:capacity\s+charge|fixed\s+availability)\b.*(?:%|\b(?:share|pct|percent|ratio|mix)\b)/.test(l)) {
    return "capacityChargeSharePct";
  }
  if (/\b(?:wpa\s+)?(?:fixed\s+)?(?:capacity|availability)\s*(?:charge\s+)?(?:revenue|payments?|income)\b/.test(l)) {
    return "wpaCapacityRevenue";
  }
  if (/\b(?:wpa\s+)?(?:variable|energy\s+pass[-\s]?through|volumetric|output)\s*(?:charge\s+)?(?:revenue|payments?|income)\b/.test(l)) {
    return "wpaVariableRevenue";
  }
  if (/\b(?:ancillary|brine\s+mineral|other\s+operating)\b.*\b(?:revenue|income)\b/.test(l)) {
    return "ancillaryRevenue";
  }
  if (/\b(?:total|gross|consolidated)\s*(?:annual\s+)?(?:project\s+|wpa\s+)?(?:revenue|revenues)\b/.test(l)) {
    return "totalAnnualRevenue";
  }

  // OpEx & CFADS
  if (/\b(?:annual|total)?\s*(?:power|electricity|energy)\b.*\b(?:expense|cost|opex|spend)\b/.test(l)) {
    return "annualPowerExpense";
  }
  if (/\b(?:annual|total)?\s*(?:chemical|membrane(?:\s+replacement)?|consumable|cartridge)\b.*\b(?:expense|cost|opex|spend)\b/.test(l) && !/\b(?:life|lifetime|recovery|inventory|capex)\b/.test(l)) {
    return "annualChemicalMembraneExpense";
  }
  if (
    (/\b(?:annual|total)?\s*(?:fixed\s+)?(?:o&m|operations?\s*(?:&|and)\s*maint|operating\s*maint)\b.*\b(?:expense|cost|opex|spend)\b/.test(l) ||
      /\b(?:annual|total)?\s*fixed\s+o&m\b/.test(l)) &&
    !/\b(?:fte|headcount|capex)\b/.test(l)
  ) {
    return "annualFixedOmExpense";
  }
  if (/\b(?:total)\s*(?:annual\s+)?(?:operating\s+expenses?|opex|operating\s+costs?)\b/.test(l)) {
    return "totalAnnualOpex";
  }
  if (/\b(?:project\s+)?(?:cfads|cash\s+flow\s+available\s+for\s+debt\s+service)\b/.test(l)) {
    return "projectCfads";
  }

  // Funding Sources & Leverage
  if (/\b(?:senior)\s*(?:project\s+|secured\s+|term\s+|commercial\s+)?(?:debt|loan|facility)\b/.test(l) && !/\b(?:service|tenor|maturity|ltc|leverage|dscr)\b/.test(l)) {
    return "seniorProjectDebt";
  }
  if (/\b(?:eca|dfi|jb\s*ic|kexim|ifc|eib|adb|multilateral|mezzanine)\b.*\b(?:debt|loan|facility|tranche|grant|funding)\b/.test(l)) {
    return "ecaOrDfiFacility";
  }
  if (/\b(?:sponsor|common|developer|project)\s*(?:equity)\b/.test(l)) {
    return "sponsorEquity";
  }
  if (/\b(?:total)\s*(?:funding\s+)?(?:sources|sources\s+of\s+funds|capital\s+sources)\b/.test(l)) {
    return "totalFundingSources";
  }
  if (/\b(?:senior\s+)?(?:leverage|ltc|loan[-\s]to[-\s]cost|debt[-\s]to[-\s]cost)\b/.test(l)) {
    return "leverageLtcPct";
  }

  // Debt Sizing, DSRA & Tenor
  if (/\b(?:annual\s+)?(?:total\s+)?(?:debt\s+service|principal\s*(?:&|and|\+)\s*interest)\b/.test(l) && !/\b(?:coverage|ratio|reserve|dscr|dsra)\b/.test(l)) {
    return "annualDebtService";
  }
  if (/\b(?:min(?:imum)?\s+|project\s+|avg\s+|average\s+)?(?:dscr|debt\s+service\s+coverage\s+ratio)\b/.test(l)) {
    return "projectDscr";
  }
  if (/\b(?:llcr|loan\s+life\s+coverage\s+ratio)\b/.test(l)) {
    return "llcr";
  }
  if (/\b(?:dsra|debt\s+service\s+reserve(?:\s+account)?)\b.*\b(?:months?|mos?|runway|coverage)\b/.test(l)) {
    return "dsraMonths";
  }
  if (/\b(?:dsra|debt\s+service\s+reserve(?:\s+account)?)\b.*\b(?:balance|funded|amount|cash|size)\b/.test(l) || /^dsra$/i.test(l)) {
    return "dsraBalance";
  }
  if (/\b(?:wpa|concession|offtake)\b.*\b(?:tenor|term|walt|duration|years?|yrs?)\b/.test(l) || /^walt\b/.test(l)) {
    return "wpaTenorYrs";
  }
  if (/\b(?:senior\s+)?(?:debt|loan|facility)\s*(?:tenor|maturity|term)\b/.test(l)) {
    return "debtTenorYrs";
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
    // RT194-11: Accept standalone A/C/D when it is the leading token (e.g. "A (Stable)", "D (Default)") OR accompanied by rating agency/outlook words!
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

function normalizeOfftakerGroup(name: string): string {
  const low = cleanText(name)
    .toLowerCase()
    .replace(/\b(?:inc\.?|corp\.?|corporation|llc|ltd\.?|limited|plc|company|co\.?|authority|municipality|water\s+board|utility|district|public|services?|holdings?|group|pjsc)\b/g, " ")
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
  if (/\bswpc\b|\bsaudi\s+water\s+partnership\b/.test(low)) return "swpc";
  if (/\bewec\b|\bemirates\s+water\b/.test(low)) return "ewec";
  if (/\bdewa\b|\bdubai\s+electricity\b/.test(low)) return "dewa";
  if (/\bsdcwa\b|\bsan\s+diego\s+county\s+water\b/.test(low)) return "sdcwa";
  if (/\bmekorot\b/.test(low)) return "mekorot";
  if (/\bpub\s+singapore\b|\bsingapore\s+pub\b/.test(low)) return "pub singapore";
  if (/\bsydney\s+water\b/.test(low)) return "sydney water";
  return low || cleanText(name).toLowerCase();
}

function isSummaryRowLabel(text: string): boolean {
  return /^(?:total|subtotal|sub-total|grand\s+total|weighted\s+avg|weighted\s+average|average|avg|portfolio\s+total|all\s+offtakers|all\s+authorities)\b/i.test(
    cleanText(text),
  );
}

function cellVal(cell: XlsxCellModel | undefined): number | string | boolean | null | undefined {
  if (!cell) return undefined;
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

interface ParsedDesalSource {
  hasAnchor: boolean;
  negatedAnchor: boolean;
  currency: string;
  periodLabel: string;
  metrics: Partial<Record<MetricKey, ExtractedMetric>>;
  offtakers: DesalOfftakerRow[];
  relevantSheets: Set<string>;
  formulaErrors: Array<{ sheet: string; address: string; code: string }>;
  staleFormulaCells: Array<{ sheet: string; address: string }>;
  unmappedOpexLabels: string[];
  warnings: string[];
}

function parseWorkbookDesal(wb: XlsxWorkbookModel, opts?: DesalAuditOptions): ParsedDesalSource {
  const metrics: Partial<Record<MetricKey, ExtractedMetric>> = {};
  const offtakers: DesalOfftakerRow[] = [];
  const relevantSheets = new Set<string>();
  const formulaErrors: Array<{ sheet: string; address: string; code: string }> = [];
  const staleFormulaCells: Array<{ sheet: string; address: string }> = [];
  const unmappedOpexLabels: string[] = [];
  const warnings: string[] = [];

  let hasAnchor = false;
  let negatedAnchor = false;
  let detectedCcy: string | undefined = opts?.currency?.toUpperCase();
  let periodLabel = "FY2026";

  for (const sheet of wb.sheets) {
    const isUnrelatedSheet = UNRELATED_SHEET_RE.test(sheet.name);
    let sheetAnchored = false;
    let sheetNegated = false;
    for (const cell of sheet.cells.values()) {
      const cv = cellVal(cell);
      const s = typeof cv === "string" ? cv : "";
      if (s) {
        // RT194-03 + RT194-05: Strip negated phrases BEFORE testing positive DESAL_ANCHOR_RE!
        const hasNeg = NEGATED_DESAL_RE.test(s);
        if (hasNeg) sheetNegated = true;
        const strippedForAnchor = hasNeg ? s.replace(new RegExp(NEGATED_DESAL_RE.source, "gi"), " ") : s;
        if (DESAL_ANCHOR_RE.test(strippedForAnchor)) {
          hasAnchor = true;
          sheetAnchored = true;
        }
        if (!detectedCcy) detectedCcy = detectCurrencyFromText(s);
        const pm = s.match(/\b((?:FY|CY)\s*20\d{2}|Q[1-4]\s*20\d{2}|20\d{2}\s*[-–]\s*20\d{2})\b/i);
        if (pm) periodLabel = pm[1]!.replace(/\s+/g, "");
      }
      if (!detectedCcy && cell.numFmt) detectedCcy = detectCurrencyFromText(cell.numFmt);
    }
    if (DESAL_ANCHOR_RE.test(sheet.name) && !isUnrelatedSheet) {
      hasAnchor = true;
      sheetAnchored = true;
    }
    if (sheetNegated && !isUnrelatedSheet) negatedAnchor = true;
    if (!isUnrelatedSheet && (sheetAnchored || DESAL_SHEET_RE.test(sheet.name))) {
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

      const cv = cellVal(cell);
      if (cell.row <= 6 && typeof cv === "string") {
        const sc = detectScaleFromHeader(cv);
        if (sc > 1) sheetScale = sc;
      }

      // RT194-09: Match strictly known Excel/Calc error literals (never flag "#TRAIN1" or "#2026" text labels!)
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

    // Detect WPA water authority / offtaker table
    let buyerHdrRow = -1;
    let colBuyer = -1, colRating = -1, colVol = -1, colPrice = -1, colShare = -1;
    for (const r of sortedRows) {
      const cells = (rowsMap.get(r) ?? []).sort((a, b) => a.col - b.col);
      let cB = -1, cR = -1, cV = -1, cP = -1, cS = -1;
      for (const c of cells) {
        const cv = cellVal(c);
        if (typeof cv !== "string") continue;
        const t = cleanText(cv).toLowerCase();
        if (cB < 0 && /\b(?:offtaker|water\s+authority|procurer|municipality|utility|counterparty|buyer|wpa\s+counterparty)\b/.test(t) && !/\b(?:concentration|mix|share|walt|tenor)\b/.test(t)) {
          cB = c.col;
        } else if (cR < 0 && /\b(?:rating|credit\s+rating|s&p|moody|fitch)\b/.test(t)) {
          cR = c.col;
        } else if (cV < 0 && /\b(?:capacity|contracted|m[³3]\/d|migd|mgd|mld|allocation|volume)\b/.test(t) && !/\b(?:tariff|price|\$|€|£|share|%)\b/.test(t)) {
          cV = c.col;
        } else if (cP < 0 && /\b(?:tariff|price|rate|\/\s*m[³3]|per\s+m[³3])\b/.test(t)) {
          cP = c.col;
        } else if (cS < 0 && /\b(?:share|weight|%|pct|percent|mix)\b/.test(t)) {
          cS = c.col;
        }
      }
      const distinctCols = new Set([cB, cR, cV, cP, cS].filter((x) => x >= 0));
      if (cB >= 0 && distinctCols.size >= 2) {
        const hasNumericDataInHdr = cells.some((c) => {
          const cv = cellVal(c);
          return typeof cv === "number" || (typeof cv === "string" && /^\$?\d[\d.,]*\s*(?:%|x|m[³3]|migd|yrs?|mos?)?$/i.test(cleanText(cv)));
        });
        if (!hasNumericDataInHdr) {
          buyerHdrRow = r;
          colBuyer = cB; colRating = cR; colVol = cV; colPrice = cP; colShare = cS;
          break;
        }
      }
    }

    const buyerRowsSet = new Set<number>();
    const sheetOfftakers: DesalOfftakerRow[] = [];
    if (buyerHdrRow >= 0) {
      buyerRowsSet.add(buyerHdrRow);
      const hdrVolCell = (rowsMap.get(buyerHdrRow) ?? []).find((c) => c.col === colVol);
      const hdrVolVal = cellVal(hdrVolCell);
      const volHdrText = typeof hdrVolVal === "string" ? hdrVolVal : "";
      for (const r of sortedRows) {
        if (r <= buyerHdrRow) continue;
        const cells = rowsMap.get(r) ?? [];
        const bCell = cells.find((c) => c.col === colBuyer);
        const bVal = cellVal(bCell);
        const bName = typeof bVal === "string" ? cleanText(bVal) : "";
        if (!bName) {
          if (sheetOfftakers.length > 0) break;
          continue;
        }
        if (isSummaryRowLabel(bName)) {
          buyerRowsSet.add(r);
          break;
        }
        // RT194-10: Stop before KPI rows sitting directly under an offtaker table without a Total row!
        if (sheetOfftakers.length > 0 && classifyMetricLabel(bName) !== undefined) {
          break;
        }
        const rCell = colRating >= 0 ? cells.find((c) => c.col === colRating) : undefined;
        const vCell = colVol >= 0 ? cells.find((c) => c.col === colVol) : undefined;
        const pCell = colPrice >= 0 ? cells.find((c) => c.col === colPrice) : undefined;
        const sCell = colShare >= 0 ? cells.find((c) => c.col === colShare) : undefined;

        const getNum = (c?: XlsxCellModel): number | undefined => {
          const v = cellVal(c);
          if (typeof v === "number" && Number.isFinite(v)) return v;
          if (typeof v === "string") return parseFlexibleNumber(v, 1);
          return undefined;
        };

        const rawVol = getNum(vCell);
        const vStr = cellVal(vCell);
        const contractedM3Day = rawVol !== undefined ? normalizeCapacityM3Day(rawVol, `${volHdrText} ${typeof vStr === "string" ? vStr : ""}`) : undefined;
        const tariffPerM3 = getNum(pCell);
        const rawSh = getNum(sCell);
        const sStr = cellVal(sCell);
        const sharePct = rawSh !== undefined ? normalizePctValue(rawSh, sCell?.isPercentFmt ? "%" : sCell?.numFmt, typeof sStr === "string" ? sStr : undefined) : undefined;
        const rVal = cellVal(rCell);
        const { rating, isIg } = parseCreditRating(typeof rVal === "string" ? rVal : "");

        if (contractedM3Day === undefined && sharePct === undefined && tariffPerM3 === undefined && !rating) {
          if (sheetOfftakers.length > 0) break;
          continue;
        }
        buyerRowsSet.add(r);
        const refs: DesalCellRef[] = [];
        for (const rc of [bCell, rCell, vCell, pCell, sCell]) {
          if (rc) refs.push({ sheet: sheet.name, address: rc.address, label: bName });
        }
        sheetOfftakers.push({
          offtaker: bName,
          offtakerGroup: normalizeOfftakerGroup(bName),
          creditRating: rating,
          isInvestmentGrade: isIg,
          contractedM3Day,
          tariffPerM3,
          sharePct,
          refs,
        });
      }
    }
    if (sheetOfftakers.length > 0) {
      const richness = (rows: DesalOfftakerRow[]) =>
        rows.reduce((acc, o) => acc + 2 + (o.creditRating ? 1 : 0) + (o.contractedM3Day !== undefined ? 1 : 0) + (o.tariffPerM3 !== undefined ? 1 : 0), 0);
      if (offtakers.length === 0 || richness(sheetOfftakers) > richness(offtakers)) {
        offtakers.length = 0;
        offtakers.push(...sheetOfftakers);
      }
    }

    // Extract KPI rows (supports side-by-side KPI blocks on the same row)
    for (const r of sortedRows) {
      if (buyerRowsSet.has(r)) continue;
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
            // RT194-07: Skip pure unit columns (m³/day, €/m³, $/m³, years, months, €M, $M, AUD, CAD, SGD, ILS, JPY, KRW, Mm³, MCM, etc.)
            if (
              !cleanedEv ||
              /^(?:(?:usd|eur|gbp|aed|sar|aud|cad|sgd|ils|jpy|krw|chf|inr|cny|hkd|nzd|mxn|brl|zar|[$€£¥₪₩₹]|us\$|a\$|c\$|s\$|hk\$|nz\$|mx\$|r\$)(?:\s*(?:m|mm|mn|k|b|\/m[³3]|\/\(m[³3]\/d(?:ay)?\)))?|m[³3]\/d(?:ay)?|mm[³3](?:\/yr)?|mcm(?:\/yr)?|migd|mgd|mld|kwh\/m[³3]|wh\/m[³3]|ppm|mg\/l|%|x|yrs?|years?|mos?|months?)$/i.test(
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
            /\b(?:g&a|general\s*(?:&|and)\s*admin|insurance|land\s+lease|seabed\s+lease|brine\s+disposal\s+fee|spares|admin\s+fee)\b/i.test(label)
          ) {
            unmappedOpexLabels.push(label);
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
        if (isPctMetricKey(key)) {
          finalVal = normalizePctValue(finalVal, valCell.isPercentFmt ? "%" : valCell.numFmt, rawValStr);
        } else if (key === "nameplateCapacityM3Day") {
          finalVal = normalizeCapacityM3Day(finalVal, unitContext);
        } else if (key === "annualWaterOutputMm3") {
          finalVal = normalizeAnnualMm3(finalVal, unitContext);
        } else if (key === "specificEnergyKwhPerM3" && /(?<![a-z])wh\s*\/\s*m[³3]/i.test(unitContext)) {
          // RT194-15: Convert Wh/m³ to kWh/m³!
          finalVal = finalVal / 1_000;
        } else if (!isUnitMetricKey(key)) {
          const rowScale = detectScaleFromHeader(unitContext);
          const hasInlineSuffix = Boolean(valCell.inlineSuffixScaled || (rawValStr && /(?:\d)\s*(?:mm|mn|[kmbt])\b/i.test(rawValStr)));
          if (!hasInlineSuffix) {
            const effScale = rowScale > 1 ? rowScale : sheetScale;
            finalVal = finalVal * effScale;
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
    offtakers,
    relevantSheets,
    formulaErrors,
    staleFormulaCells,
    unmappedOpexLabels,
    warnings,
  };
}

function parsePdfDesal(pdf: PdfExtractionResult, opts?: DesalAuditOptions): ParsedDesalSource {
  const metrics: Partial<Record<MetricKey, ExtractedMetric>> = {};
  const offtakers: DesalOfftakerRow[] = [];
  const warnings: string[] = [];

  let hasAnchor = false;
  let negatedAnchor = false;
  let detectedCcy: string | undefined = opts?.currency?.toUpperCase();
  let periodLabel = "FY2026";

  for (const tbl of pdf.tables) {
    const hdrText = `${tbl.title ?? ""} ${tbl.bannerText ?? ""} ${tbl.headers.join(" ")} ${tbl.rows.map((r) => `${r.label} ${r.cells.map((c) => c.rawText).join(" ")}`).join(" ")}`;
    if (DESAL_ANCHOR_RE.test(hdrText)) hasAnchor = true;
    if (NEGATED_DESAL_RE.test(hdrText)) negatedAnchor = true;
    if (!detectedCcy) detectedCcy = detectCurrencyFromText(hdrText);
    const pm = hdrText.match(/\b((?:FY|CY)\s*20\d{2}|Q[1-4]\s*20\d{2})\b/i);
    if (pm) periodLabel = pm[1]!.replace(/\s+/g, "");

    const tblScale = Math.max(1, Number(tbl.bannerScale || 1n), detectScaleFromHeader(`${tbl.title ?? ""} ${tbl.bannerText ?? ""}`));

    let colRating = -1, colVol = -1, colPrice = -1, colShare = -1;
    let isBuyerTable = /\b(?:offtaker|water\s+authority|procurer|municipality|wpa\s+counterparty)\b/i.test(tbl.title ?? "");
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const t = cleanText(tbl.headers[hi] ?? "").toLowerCase();
      if (/\b(?:offtaker|water\s+authority|procurer|municipality|utility|counterparty|buyer)\b/.test(t) && !/\b(?:concentration|mix|share|walt)\b/.test(t)) {
        isBuyerTable = true;
      } else if (colRating < 0 && /\b(?:rating|credit\s+rating)\b/.test(t)) {
        colRating = hi;
      } else if (colVol < 0 && /\b(?:capacity|contracted|m[³3]\/d|migd|mgd|mld|volume)\b/.test(t) && !/\b(?:tariff|price|\$|€|£|share|%)\b/.test(t)) {
        colVol = hi;
      } else if (colPrice < 0 && /\b(?:tariff|price|rate|\/\s*m[³3]|per\s+m[³3])\b/.test(t)) {
        colPrice = hi;
      } else if (colShare < 0 && /\b(?:share|weight|%|pct|mix)\b/.test(t)) {
        colShare = hi;
      }
    }

    if (isBuyerTable && (colVol >= 0 || colPrice >= 0 || colShare >= 0 || colRating >= 0)) {
      const volHdrText = colVol >= 0 ? (tbl.headers[colVol] ?? "") : "";
      const hasLeadingLabelHeader =
        tbl.headers.length > 0 &&
        /\b(?:offtaker|water\s+authority|procurer|municipality|utility|counterparty|buyer)\b/i.test(tbl.headers[0] ?? "");
      for (let ri = 0; ri < tbl.rows.length; ri++) {
        const row = tbl.rows[ri]!;
        const bText = cleanText(row.label ?? "");
        if (!bText || isSummaryRowLabel(bText) || row.isTotal || row.isSubtotal) continue;
        const findCellByHeader = (hdrIdx: number): string => {
          if (hdrIdx < 0) return "";
          const hdrName = cleanText(tbl.headers[hdrIdx] ?? "").toLowerCase();
          if (hdrName) {
            const byHdr = row.cells.find((c) => cleanText(c.colHeader ?? "").toLowerCase() === hdrName);
            if (byHdr) return byHdr.rawText;
          }
          const dataColIdx = hasLeadingLabelHeader && hdrIdx > 0 ? hdrIdx - 1 : hdrIdx;
          const byDataIdx = row.cells.find((c) => c.colIndex === dataColIdx);
          if (byDataIdx) return byDataIdx.rawText;
          return row.cells[dataColIdx]?.rawText ?? "";
        };
        const rText = findCellByHeader(colRating);
        const vText = findCellByHeader(colVol);
        const pText = findCellByHeader(colPrice);
        const sText = findCellByHeader(colShare);
        const rawVol = parseFlexibleNumber(vText, 1);
        const contractedM3Day = rawVol !== undefined ? normalizeCapacityM3Day(rawVol, `${volHdrText} ${vText}`) : undefined;
        const tariffPerM3 = parseFlexibleNumber(pText, 1);
        const rawSh = parseFlexibleNumber(sText, 1);
        const sharePct = rawSh !== undefined ? normalizePctValue(rawSh, undefined, sText) : undefined;
        const { rating, isIg } = parseCreditRating(rText);
        if (contractedM3Day === undefined && sharePct === undefined && tariffPerM3 === undefined && !rating) continue;
        offtakers.push({
          offtaker: bText,
          offtakerGroup: normalizeOfftakerGroup(bText),
          creditRating: rating,
          isInvestmentGrade: isIg,
          contractedM3Day,
          tariffPerM3,
          sharePct,
          refs: [{ sheet: `PDF p.${tbl.page}`, address: `R${ri + 1}`, label: bText }],
        });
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
        } else if (key === "nameplateCapacityM3Day") {
          // RT194-06: Only revert banner scale, NEVER strip inline suffixes like "0.6M m³/d"!
          const baseVal =
            cell.scaleSource === "banner" && cell.parsed.scaleMultiplier > 1n
              ? Number(cell.parsed.displayedValueMicro) / 1_000_000
              : finalVal;
          finalVal = normalizeCapacityM3Day(baseVal, `${label} ${tbl.title ?? ""} ${cellText}`);
        } else if (key === "annualWaterOutputMm3") {
          const ctxStr = `${label} ${tbl.title ?? ""} ${cellText}`;
          const alreadyMm3 = /\bmm[³3]\b|\bmcm\b|\bmillion\s+m[³3]|\bgl\s*\/\s*yr/i.test(ctxStr);
          const baseVal =
            alreadyMm3 && cell.scaleSource === "banner" && cell.parsed.scaleMultiplier > 1n
              ? Number(cell.parsed.displayedValueMicro) / 1_000_000
              : finalVal;
          finalVal = normalizeAnnualMm3(baseVal, ctxStr);
        } else if (key === "specificEnergyKwhPerM3" && /(?<![a-z])wh\s*\/\s*m[³3]/i.test(`${label} ${cellText}`)) {
          finalVal = finalVal / 1_000;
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
    if (DESAL_ANCHOR_RE.test(ctxText)) hasAnchor = true;
    if (NEGATED_DESAL_RE.test(ctxText)) negatedAnchor = true;
    const key = classifyMetricLabel(nc.label);
    if (!key || metrics[key]) continue;
    let finalVal = Number(nc.parsed.valueMicro) / 1_000_000;
    if (isPctMetricKey(key)) {
      finalVal = normalizePctValue(finalVal, undefined, nc.parsed.raw);
    } else if (key === "nameplateCapacityM3Day") {
      finalVal = normalizeCapacityM3Day(finalVal, `${nc.label} ${nc.parsed.raw}`);
    } else if (key === "annualWaterOutputMm3") {
      finalVal = normalizeAnnualMm3(finalVal, `${nc.label} ${nc.parsed.raw}`);
    } else if (key === "specificEnergyKwhPerM3" && /(?<![a-z])wh\s*\/\s*m[³3]/i.test(`${nc.label} ${nc.parsed.raw}`)) {
      finalVal = finalVal / 1_000;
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
    offtakers,
    relevantSheets: new Set(),
    formulaErrors: [],
    staleFormulaCells: [],
    unmappedOpexLabels: [],
    warnings,
  };
}

export function auditDesalinationWater(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts?: DesalAuditOptions,
): DesalAuditReport {
  const isPdf = !isWorkbook(source);
  const parsed = isPdf ? parsePdfDesal(source, opts) : parseWorkbookDesal(source, opts);
  const ccy = parsed.currency;
  const isUsd = ccy === "USD";
  const m = parsed.metrics;
  const checks: DesalCheck[] = [];
  const warnings = [...parsed.warnings];

  const minAvailPct = opts?.minAvailabilityPct ?? 95.0;
  const failAvailPct = Math.min(85.0, Math.max(0, minAvailPct - 10.0));
  const maxSec = opts?.maxSecKwhPerM3 ?? 3.6;
  const failSec = Math.max(5.2, maxSec + 1.6);
  const maxCapexM3d = opts?.maxCapexPerM3Day ?? 2200.0;
  const failCapexM3d = Math.max(3800.0, maxCapexM3d * 1.75);
  const minCapChargePct = opts?.minCapacityChargePct ?? 55.0;
  const failCapChargePct = Math.min(35.0, Math.max(0, minCapChargePct - 20.0));
  const maxLtcPct = opts?.maxLeverageLtcPct ?? 80.0;
  const failLtcPct = Math.max(88.0, maxLtcPct + 8.0);
  const minDscr = opts?.minDscr ?? 1.25;
  const failDscr = Math.min(1.1, Math.max(0.5, minDscr - 0.15));
  const minLlcr = opts?.minLlcr ?? 1.35;
  const failLlcr = Math.min(1.15, Math.max(0.5, minLlcr - 0.2));
  const minDsraMos = opts?.minDsraMonths ?? 6.0;
  const failDsraMos = Math.min(3.0, Math.max(0, minDsraMos - 3.0));
  const minWpaTenor = opts?.minWpaTenorYrs ?? 20.0;
  const failWpaTenor = Math.min(12.0, Math.max(1, minWpaTenor - 8.0));
  const minIgPct = opts?.minIgOfftakerPct ?? 80.0;
  const failIgPct = Math.min(50.0, Math.max(0, minIgPct - 30.0));
  const baseMat = opts?.materialityAbs !== undefined ? Math.max(0, opts.materialityAbs) : 10_000;
  const moneyTol = (refVal: number): number => (baseMat === 0 ? 1e-6 : Math.max(baseMat, Math.abs(refVal) * 0.005));

  // RT194-05: Require domain-specific SWRO metric if a negated anchor was detected on relevant sheets!
  const hasDomainSpecificMetric = (Object.keys(m) as MetricKey[]).some((k) => DESAL_DOMAIN_SPECIFIC_KEYS.has(k));
  if (!parsed.hasAnchor || (parsed.negatedAnchor && !hasDomainSpecificMetric)) {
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
      metrics: { desalScore: 0, desalGrade: "F" },
      offtakers: [],
      checks: [],
      warnings: [
        parsed.negatedAnchor
          ? "Negated Desalination / SWRO / WPA scope statement detected with insufficient IWP metrics."
          : "No Desalination (SWRO), Water Purchase Agreement (WPA), or IWP/IWPP domain anchors detected.",
      ],
      summary: "INCOMPLETE — Document is not anchored to a Desalination (SWRO) / Water-Reclamation IWP project-finance model.",
    };
  }

  // DESAL-ERR
  if (parsed.formulaErrors.length > 0 || parsed.staleFormulaCells.length > 0) {
    const errRefs = parsed.formulaErrors.slice(0, 6).map((e) => ({ sheet: e.sheet, address: e.address, label: e.code }));
    const staleRefs = parsed.staleFormulaCells.slice(0, 6).map((e) => ({ sheet: e.sheet, address: e.address, label: "STALE" }));
    checks.push({
      id: "DESAL-ERR",
      category: "Formula & Integrity Gate",
      title: "Desalination Workbook Formula Error & Stale Cache Gate",
      status: parsed.formulaErrors.length > 0 ? "FAIL" : "WATCH",
      expected: "0 formula errors & 0 stale cached formulas",
      actual: `${parsed.formulaErrors.length} error(s), ${parsed.staleFormulaCells.length} stale`,
      detail:
        parsed.formulaErrors.length > 0
          ? `Found ${parsed.formulaErrors.length} formula error(s) in desalination sheets: ${parsed.formulaErrors.slice(0, 4).map((e) => `${e.sheet}!${e.address} (${e.code})`).join(", ")}.`
          : `Found ${parsed.staleFormulaCells.length} stale cached formula cell(s) in desalination sheets.`,
      refs: [...errRefs, ...staleRefs].slice(0, 6),
    });
  }

  // DESAL-NEG
  const negViolations: Array<{ label: string; value: number; ref: DesalCellRef }> = [];
  const mustBeNonNeg: MetricKey[] = [
    "nameplateCapacityM3Day",
    "availabilityPct",
    "annualWaterOutputMm3",
    "specificEnergyKwhPerM3",
    "membraneRecoveryPct",
    "feedSalinityPpm",
    "membraneLifeYrs",
    "lcowPerM3",
    "epcSwroPlantCapex",
    "marineIntakeOutfallCapex",
    "totalProjectCapex",
    "unitCapexPerM3Day",
    "blendedWpaTariffPerM3",
    "wpaCapacityRevenue",
    "wpaVariableRevenue",
    "ancillaryRevenue",
    "totalAnnualRevenue",
    "capacityChargeSharePct",
    "annualPowerExpense",
    "annualChemicalMembraneExpense",
    "annualFixedOmExpense",
    "totalAnnualOpex",
    "seniorProjectDebt",
    "ecaOrDfiFacility",
    "sponsorEquity",
    "totalFundingSources",
    "leverageLtcPct",
    "annualDebtService",
    "llcr",
    "dsraBalance",
    "dsraMonths",
    "wpaTenorYrs",
    "debtTenorYrs",
  ];
  for (const k of mustBeNonNeg) {
    const ext = m[k];
    if (ext && ext.value < 0) negViolations.push({ label: ext.label, value: ext.value, ref: ext.ref });
  }
  if (negViolations.length > 0) {
    checks.push({
      id: "DESAL-NEG",
      category: "Formula & Integrity Gate",
      title: "Physical & Financial Non-Negativity Gate",
      status: "FAIL",
      expected: "All capacity, SEC, membrane, tariff, CapEx, debt & reserve metrics >= 0",
      actual: `${negViolations.length} negative metric(s)`,
      detail: `Impossible negative values detected: ${negViolations.slice(0, 4).map((v) => `${v.label} = ${v.value}`).join("; ")}.`,
      refs: negViolations.slice(0, 6).map((v) => v.ref),
    });
  }

  const nameplate = m.nameplateCapacityM3Day?.value;
  const availPct = m.availabilityPct?.value;
  const annMm3 = m.annualWaterOutputMm3?.value;
  const computedMm3 =
    nameplate !== undefined && availPct !== undefined ? (nameplate * (availPct / 100) * 365) / 1e6 : undefined;
  const effMm3 = annMm3 ?? computedMm3;

  // DESAL-01A: SWRO Capacity, Availability & Annual Potable Water Production Tie
  if (nameplate !== undefined || availPct !== undefined || annMm3 !== undefined) {
    const refs = [m.nameplateCapacityM3Day?.ref, m.availabilityPct?.ref, m.annualWaterOutputMm3?.ref].filter(
      (x): x is DesalCellRef => Boolean(x),
    );
    const issues: string[] = [];
    let status: DesalCheckStatus = "PASS";

    if (nameplate !== undefined && nameplate <= 0) {
      status = "FAIL";
      issues.push("SWRO nameplate capacity must be > 0 m³/day");
    }
    if (availPct !== undefined) {
      if (availPct > 100.5 || availPct < failAvailPct) {
        status = "FAIL";
        issues.push(`Plant availability (${fmtPct(availPct, 1)}) breaches IWP physical/bankable bounds (${failAvailPct.toFixed(0)}%–100%)`);
      } else if (availPct < minAvailPct) {
        status = "WATCH";
        issues.push(`Plant availability (${fmtPct(availPct, 1)}) below IWP target ${fmtPct(minAvailPct, 1)}`);
      }
    }
    if (computedMm3 !== undefined && annMm3 !== undefined) {
      const expLeap = (nameplate! * (availPct! / 100) * 365.25) / 1e6;
      const volTol = baseMat === 0 ? 1e-4 : Math.max(0.5, Math.abs(computedMm3) * 0.015);
      if (Math.abs(annMm3 - computedMm3) > volTol && Math.abs(annMm3 - expLeap) > volTol) {
        status = "FAIL";
        issues.push(`Annual output (${annMm3.toFixed(2)} Mm³/yr) ≠ Nameplate × Availability × 365 (${computedMm3.toFixed(2)} Mm³/yr)`);
      }
    }

    checks.push({
      id: "DESAL-01A",
      category: "SWRO Capacity, Availability, SEC Energy & Plant CapEx",
      title: "SWRO Nameplate Capacity, Availability & Annual Potable Water Mass-Balance",
      status,
      expected: `Avail >= ${fmtPct(minAvailPct, 1)} · Output = Capacity × Avail × 365`,
      actual: `${fmtM3Day(nameplate)} · Avail ${fmtPct(availPct, 1)} · Output ${effMm3 !== undefined ? `${effMm3.toFixed(1)} Mm³/yr` : "—"}`,
      detail:
        issues.length === 0
          ? `SWRO water mass-balance reconciles cleanly (${fmtM3Day(nameplate)} × ${fmtPct(availPct, 1)} = ${effMm3 !== undefined ? `${effMm3.toFixed(2)} Mm³/yr` : "—"}).`
          : issues.join("; "),
      refs,
    });
  }

  // DESAL-01B: Specific Energy Consumption (SEC kWh/m³), Membrane Recovery, Membrane Life & LCOW
  if (
    m.specificEnergyKwhPerM3 !== undefined ||
    m.membraneRecoveryPct !== undefined ||
    m.membraneLifeYrs !== undefined ||
    m.lcowPerM3 !== undefined
  ) {
    const refs = [
      m.specificEnergyKwhPerM3?.ref,
      m.membraneRecoveryPct?.ref,
      m.membraneLifeYrs?.ref,
      m.lcowPerM3?.ref,
    ].filter((x): x is DesalCellRef => Boolean(x));
    const issues: string[] = [];
    let status: DesalCheckStatus = "PASS";

    if (m.specificEnergyKwhPerM3 !== undefined) {
      const sec = m.specificEnergyKwhPerM3.value;
      if (sec < 2.0) {
        status = "FAIL";
        issues.push(`SEC (${sec.toFixed(2)} kWh/m³) violates seawater reverse-osmosis thermodynamic floor (>= 2.0 kWh/m³)`);
      } else if (sec > failSec) {
        status = "FAIL";
        issues.push(`SEC (${sec.toFixed(2)} kWh/m³) exceeds hard energy-efficiency limit (${failSec.toFixed(1)} kWh/m³)`);
      } else if (sec > maxSec) {
        status = "WATCH";
        issues.push(`SEC (${sec.toFixed(2)} kWh/m³) exceeds modern ERD SWRO benchmark (${maxSec.toFixed(1)} kWh/m³)`);
      }
    }
    if (m.membraneRecoveryPct !== undefined) {
      const rec = m.membraneRecoveryPct.value;
      if (rec < 30.0 || rec > 65.0) {
        status = "FAIL";
        issues.push(`Membrane recovery (${fmtPct(rec, 1)}) outside viable SWRO bounds (30%–65%) — extreme brine/scaling risk`);
      } else if (rec < 40.0 || rec > 55.0) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Membrane recovery (${fmtPct(rec, 1)}) outside standard 40%–55% SWRO operating band`);
      }
    }
    if (m.membraneLifeYrs !== undefined) {
      if (m.membraneLifeYrs.value < 2.5) {
        status = "FAIL";
        issues.push(`Membrane replacement cycle (${m.membraneLifeYrs.value.toFixed(1)} yrs) < 2.5-yr floor`);
      } else if (m.membraneLifeYrs.value < 5.0) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Short membrane life (${m.membraneLifeYrs.value.toFixed(1)} yrs < 5.0-yr benchmark)`);
      }
    }
    if (m.lcowPerM3 !== undefined && (isUsd || ccy === "EUR" || ccy === "GBP")) {
      const sym = ccySymbol(ccy);
      if (m.lcowPerM3.value > 2.5) {
        status = "FAIL";
        issues.push(`LCOW (${sym}${m.lcowPerM3.value.toFixed(2)}/m³) exceeds ${sym}2.50/m³ ceiling`);
      } else if (m.lcowPerM3.value > 1.5 || m.lcowPerM3.value < 0.25) {
        if (status === "PASS") status = "WATCH";
        issues.push(`LCOW (${sym}${m.lcowPerM3.value.toFixed(2)}/m³) outside institutional ${sym}0.25–${sym}1.50/m³ SWRO band`);
      }
    }

    checks.push({
      id: "DESAL-01B",
      category: "SWRO Capacity, Availability, SEC Energy & Plant CapEx",
      title: "SWRO Specific Energy (SEC kWh/m³), Membrane Recovery & LCOW",
      status,
      expected: `SEC 2.0–${maxSec.toFixed(1)} kWh/m³ · Recovery 40%–55% · Membrane >= 5 yrs`,
      actual: `SEC ${m.specificEnergyKwhPerM3 !== undefined ? `${m.specificEnergyKwhPerM3.value.toFixed(2)} kWh/m³` : "—"} · Rec ${fmtPct(m.membraneRecoveryPct?.value, 1)} · LCOW ${m.lcowPerM3 !== undefined ? `${ccySymbol(ccy)}${m.lcowPerM3.value.toFixed(2)}/m³` : "—"}`,
      detail:
        issues.length === 0
          ? "SWRO thermodynamic specific energy, membrane recovery ratio, membrane life, and LCOW meet institutional benchmarks."
          : issues.join("; "),
      refs,
    });
  }

  // DESAL-01C: SWRO EPC + Marine Intake/Outfall CapEx & Unit CapEx ($/(m³/day))
  const epcCap = m.epcSwroPlantCapex?.value;
  const marineCap = m.marineIntakeOutfallCapex?.value;
  const computedCapex = epcCap !== undefined && marineCap !== undefined ? epcCap + marineCap : undefined;
  const effTotalCapex = m.totalProjectCapex?.value ?? computedCapex;
  const computedUnitCap =
    effTotalCapex !== undefined && nameplate !== undefined && nameplate > 0 ? effTotalCapex / nameplate : undefined;
  const effUnitCap = m.unitCapexPerM3Day?.value ?? computedUnitCap;

  if (effTotalCapex !== undefined || effUnitCap !== undefined) {
    const refs = [
      m.epcSwroPlantCapex?.ref,
      m.marineIntakeOutfallCapex?.ref,
      m.totalProjectCapex?.ref,
      m.unitCapexPerM3Day?.ref,
      m.nameplateCapacityM3Day?.ref,
    ].filter((x): x is DesalCellRef => Boolean(x));
    const issues: string[] = [];
    let status: DesalCheckStatus = "PASS";

    if (computedCapex !== undefined && m.totalProjectCapex !== undefined) {
      if (Math.abs(m.totalProjectCapex.value - computedCapex) > moneyTol(computedCapex)) {
        status = "FAIL";
        issues.push(`Total Project CapEx (${fmtMoney(m.totalProjectCapex.value, ccy)}) ≠ SWRO EPC + Marine Intake/Outfall (${fmtMoney(computedCapex, ccy)})`);
      }
    }
    if (computedUnitCap !== undefined && m.unitCapexPerM3Day !== undefined) {
      const uTol = baseMat === 0 ? 1e-4 : Math.max(15, Math.abs(computedUnitCap) * 0.015);
      if (Math.abs(m.unitCapexPerM3Day.value - computedUnitCap) > uTol) {
        status = "FAIL";
        issues.push(`Unit CapEx (${ccySymbol(ccy)}${m.unitCapexPerM3Day.value.toFixed(0)}/(m³/d)) ≠ Total CapEx / Nameplate (${ccySymbol(ccy)}${computedUnitCap.toFixed(0)}/(m³/d))`);
      }
    }
    const enforceUnitBound = isUsd || opts?.maxCapexPerM3Day !== undefined || ccy === "EUR" || ccy === "GBP";
    if (effUnitCap !== undefined && enforceUnitBound) {
      if (effUnitCap > failCapexM3d) {
        status = "FAIL";
        issues.push(`Unit CapEx (${ccySymbol(ccy)}${effUnitCap.toFixed(0)}/(m³/d)) exceeds hard ceiling ${ccySymbol(ccy)}${failCapexM3d.toFixed(0)}/(m³/d)`);
      } else if (effUnitCap > maxCapexM3d) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Unit CapEx (${ccySymbol(ccy)}${effUnitCap.toFixed(0)}/(m³/d)) above benchmark ${ccySymbol(ccy)}${maxCapexM3d.toFixed(0)}/(m³/d)`);
      }
    }

    checks.push({
      id: "DESAL-01C",
      category: "SWRO Capacity, Availability, SEC Energy & Plant CapEx",
      title: "SWRO EPC + Marine Intake/Outfall CapEx & Unit Intensity (/(m³/day))",
      status,
      expected: enforceUnitBound
        ? `Total = EPC + Marine · Unit CapEx <= ${ccySymbol(ccy)}${maxCapexM3d.toFixed(0)}/(m³/d)`
        : "Total = EPC + Marine · Unit CapEx = Total / Nameplate",
      actual: `Total ${fmtMoney(effTotalCapex, ccy)} · Unit ${effUnitCap !== undefined ? `${ccySymbol(ccy)}${effUnitCap.toFixed(0)}/(m³/d)` : "—"}`,
      detail:
        issues.length === 0
          ? `SWRO capital budget (${fmtMoney(effTotalCapex, ccy)}, ${effUnitCap !== undefined ? `${ccySymbol(ccy)}${effUnitCap.toFixed(0)}/(m³/d)` : "—"}) reconciles cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // DESAL-02A: WPA Two-Part Tariff Revenue Stack & Capacity Charge Share (RT194-08: require both cap+var for sum tie & subtract ancRev for WPA tariff tie!)
  const capRev = m.wpaCapacityRevenue?.value;
  const varRev = m.wpaVariableRevenue?.value;
  const ancRev = m.ancillaryRevenue?.value ?? 0;
  const computedRev = capRev !== undefined && varRev !== undefined ? capRev + varRev + ancRev : undefined;
  const effRev = m.totalAnnualRevenue?.value ?? computedRev;
  const effWpaOnlyRev =
    capRev !== undefined && varRev !== undefined
      ? capRev + varRev
      : effRev !== undefined
        ? effRev - ancRev
        : undefined;
  const computedCapShare =
    capRev !== undefined && effWpaOnlyRev !== undefined && effWpaOnlyRev > 0 ? (capRev / effWpaOnlyRev) * 100 : undefined;
  const effCapShare = m.capacityChargeSharePct?.value ?? computedCapShare;

  if (effRev !== undefined || effCapShare !== undefined || m.blendedWpaTariffPerM3 !== undefined) {
    const refs = [
      m.wpaCapacityRevenue?.ref,
      m.wpaVariableRevenue?.ref,
      m.totalAnnualRevenue?.ref,
      m.blendedWpaTariffPerM3?.ref,
      m.capacityChargeSharePct?.ref,
    ].filter((x): x is DesalCellRef => Boolean(x));
    const issues: string[] = [];
    let status: DesalCheckStatus = "PASS";

    if (m.totalAnnualRevenue !== undefined && computedRev !== undefined) {
      if (Math.abs(m.totalAnnualRevenue.value - computedRev) > moneyTol(computedRev)) {
        status = "FAIL";
        issues.push(`Total Revenue (${fmtMoney(m.totalAnnualRevenue.value, ccy)}) ≠ WPA Capacity + Variable${ancRev > 0 ? " + Ancillary" : ""} Revenue (${fmtMoney(computedRev, ccy)})`);
      }
    }
    if (effWpaOnlyRev !== undefined && effMm3 !== undefined && effMm3 > 0 && m.blendedWpaTariffPerM3 !== undefined) {
      const expRevFromTariff = effMm3 * 1e6 * m.blendedWpaTariffPerM3.value;
      if (Math.abs(effWpaOnlyRev - expRevFromTariff) > moneyTol(expRevFromTariff)) {
        status = "FAIL";
        issues.push(`WPA Water Revenue (${fmtMoney(effWpaOnlyRev, ccy)}) ≠ Annual Output × Blended Tariff (${fmtMoney(expRevFromTariff, ccy)})`);
      }
    }
    if (effCapShare !== undefined) {
      if (effCapShare < failCapChargePct) {
        status = "FAIL";
        issues.push(`Fixed WPA capacity charge share (${fmtPct(effCapShare, 1)}) < ${fmtPct(failCapChargePct, 1)} — excessive volumetric/merchant risk`);
      } else if (effCapShare < minCapChargePct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Fixed WPA capacity charge share (${fmtPct(effCapShare, 1)}) below bankable ${fmtPct(minCapChargePct, 1)} IWP floor`);
      }
    }

    checks.push({
      id: "DESAL-02A",
      category: "WPA Two-Part Tariff Revenue, OpEx CFADS & Capital Stack",
      title: "WPA Two-Part Tariff Revenue Stack & Fixed Capacity Charge Share",
      status,
      expected: `Total = Capacity + Variable · Capacity Share >= ${fmtPct(minCapChargePct, 1)}`,
      actual: `Rev ${fmtMoney(effRev, ccy)} · Tariff ${m.blendedWpaTariffPerM3 !== undefined ? `${ccySymbol(ccy)}${m.blendedWpaTariffPerM3.value.toFixed(3)}/m³` : "—"} · Cap Share ${fmtPct(effCapShare, 1)}`,
      detail:
        issues.length === 0
          ? `Availability-based WPA revenue stack (${fmtMoney(effRev, ccy)}, ${fmtPct(effCapShare, 1)} fixed capacity charge) ties cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // DESAL-02B: Power + Chemical/Membrane + Fixed O&M OpEx & Project CFADS Bridge
  const opexParts = [
    m.annualPowerExpense?.value,
    m.annualChemicalMembraneExpense?.value,
    m.annualFixedOmExpense?.value,
  ].filter((x): x is number => x !== undefined);
  const computedOpex = opexParts.length > 0 ? opexParts.reduce((a, b) => a + b, 0) : undefined;
  const effOpex = m.totalAnnualOpex?.value ?? computedOpex;

  if (effOpex !== undefined || m.projectCfads !== undefined) {
    const refs = [
      m.annualPowerExpense?.ref,
      m.annualChemicalMembraneExpense?.ref,
      m.annualFixedOmExpense?.ref,
      m.totalAnnualOpex?.ref,
      m.projectCfads?.ref,
    ].filter((x): x is DesalCellRef => Boolean(x));
    const issues: string[] = [];
    let status: DesalCheckStatus = "PASS";

    if (m.totalAnnualOpex !== undefined && opexParts.length >= 2 && computedOpex !== undefined) {
      if (Math.abs(m.totalAnnualOpex.value - computedOpex) > moneyTol(computedOpex)) {
        if (parsed.unmappedOpexLabels.length > 0 && m.totalAnnualOpex.value > computedOpex) {
          status = "WATCH";
          warnings.push(`Additional OpEx items (${parsed.unmappedOpexLabels.slice(0, 3).join(", ")}) account for ${fmtMoney(m.totalAnnualOpex.value - computedOpex, ccy)} above mapped power/chemical/O&M OpEx.`);
        } else {
          status = "FAIL";
          issues.push(`Total OpEx (${fmtMoney(m.totalAnnualOpex.value, ccy)}) ≠ Power + Chemical/Membrane + Fixed O&M (${fmtMoney(computedOpex, ccy)})`);
        }
      }
    }
    if (m.projectCfads !== undefined && effRev !== undefined && effOpex !== undefined) {
      const impliedCfads = effRev - effOpex;
      if (m.projectCfads.value > impliedCfads + moneyTol(impliedCfads)) {
        status = "FAIL";
        issues.push(`Reported CFADS (${fmtMoney(m.projectCfads.value, ccy)}) exceeds Total Revenue − OpEx (${fmtMoney(impliedCfads, ccy)})`);
      } else if (impliedCfads > 0 && (impliedCfads - m.projectCfads.value) / impliedCfads > 0.25) {
        if (status === "PASS") status = "WATCH";
        issues.push(`CFADS (${fmtMoney(m.projectCfads.value, ccy)}) is >25% below EBITDA (${fmtMoney(impliedCfads, ccy)}) — verify cash tax/membrane reserve`);
      }
    }

    checks.push({
      id: "DESAL-02B",
      category: "WPA Two-Part Tariff Revenue, OpEx CFADS & Capital Stack",
      title: "Power, Chemical/Membrane & O&M OpEx to Project CFADS Bridge",
      status,
      expected: "Total OpEx = Power + Chem/Membrane + O&M · CFADS <= Rev − OpEx",
      actual: `OpEx ${fmtMoney(effOpex, ccy)} · CFADS ${fmtMoney(m.projectCfads?.value, ccy)}`,
      detail:
        issues.length === 0
          ? `Operating costs (${fmtMoney(effOpex, ccy)}) and Project CFADS (${fmtMoney(m.projectCfads?.value, ccy)}) reconcile cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // DESAL-02C: Construction Sources = Uses & Senior Project Leverage (LTC %)
  const srcParts = [m.seniorProjectDebt?.value, m.ecaOrDfiFacility?.value, m.sponsorEquity?.value].filter(
    (x): x is number => x !== undefined,
  );
  const computedSources = srcParts.length >= 2 ? srcParts.reduce((a, b) => a + b, 0) : undefined;
  const suActual = m.totalFundingSources?.value ?? computedSources;
  const totalDebtForLtc =
    m.seniorProjectDebt !== undefined ? m.seniorProjectDebt.value + (m.ecaOrDfiFacility?.value ?? 0) : undefined;
  const computedLtc =
    totalDebtForLtc !== undefined && effTotalCapex !== undefined && effTotalCapex > 0
      ? (totalDebtForLtc / effTotalCapex) * 100
      : undefined;
  const computedSeniorOnlyLtc =
    m.seniorProjectDebt !== undefined && effTotalCapex !== undefined && effTotalCapex > 0
      ? (m.seniorProjectDebt.value / effTotalCapex) * 100
      : undefined;
  const effLtc = m.leverageLtcPct?.value ?? computedLtc;

  if (suActual !== undefined || effLtc !== undefined) {
    const refs = [
      m.seniorProjectDebt?.ref,
      m.ecaOrDfiFacility?.ref,
      m.sponsorEquity?.ref,
      m.totalFundingSources?.ref,
      m.totalProjectCapex?.ref,
      m.leverageLtcPct?.ref,
    ].filter((x): x is DesalCellRef => Boolean(x));
    const issues: string[] = [];
    let status: DesalCheckStatus = "PASS";

    if (computedSources !== undefined && m.totalFundingSources !== undefined) {
      if (Math.abs(m.totalFundingSources.value - computedSources) > moneyTol(computedSources)) {
        status = "FAIL";
        issues.push(`Total Sources (${fmtMoney(m.totalFundingSources.value, ccy)}) ≠ Debt + ECA/DFI + Equity (${fmtMoney(computedSources, ccy)})`);
      }
    }
    if (suActual !== undefined && effTotalCapex !== undefined) {
      if (Math.abs(suActual - effTotalCapex) > moneyTol(effTotalCapex)) {
        status = "FAIL";
        issues.push(`Sources (${fmtMoney(suActual, ccy)}) ≠ Uses / Total CapEx (${fmtMoney(effTotalCapex, ccy)})`);
      }
    }
    if (m.leverageLtcPct !== undefined && computedLtc !== undefined) {
      const matchTotal = Math.abs(m.leverageLtcPct.value - computedLtc) <= 1.0;
      const matchSeniorOnly = computedSeniorOnlyLtc !== undefined && Math.abs(m.leverageLtcPct.value - computedSeniorOnlyLtc) <= 1.0;
      if (!matchTotal && !matchSeniorOnly) {
        status = "FAIL";
        issues.push(`Reported LTC (${fmtPct(m.leverageLtcPct.value, 1)}) ≠ Debt / Total CapEx (${fmtPct(computedLtc, 1)})`);
      }
    }
    if (effLtc !== undefined) {
      if (effLtc > failLtcPct) {
        status = "FAIL";
        issues.push(`Project Leverage LTC (${fmtPct(effLtc, 1)}) exceeds IWP hard ceiling ${fmtPct(failLtcPct, 1)}`);
      } else if (effLtc > maxLtcPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Project Leverage LTC (${fmtPct(effLtc, 1)}) exceeds target ${fmtPct(maxLtcPct, 1)}`);
      }
    }

    checks.push({
      id: "DESAL-02C",
      category: "WPA Two-Part Tariff Revenue, OpEx CFADS & Capital Stack",
      title: "IWP Capital Stack Sources = Uses & Senior Leverage (LTC %)",
      status,
      expected: `Sources = Uses · LTC <= ${fmtPct(maxLtcPct, 1)}`,
      actual: `Sources ${fmtMoney(suActual, ccy)} · Uses ${fmtMoney(effTotalCapex, ccy)} · LTC ${fmtPct(effLtc, 1)}`,
      detail:
        issues.length === 0
          ? `Funding sources (${fmtMoney(suActual, ccy)}) balance total project CapEx (${fmtMoney(effTotalCapex, ccy)}) at ${fmtPct(effLtc, 1)} LTC.`
          : issues.join("; "),
      refs,
    });
  }

  // DESAL-03A: Project DSCR & LLCR Debt Sizing
  const computedDscr =
    m.projectCfads !== undefined && m.annualDebtService !== undefined && m.annualDebtService.value > 0
      ? m.projectCfads.value / m.annualDebtService.value
      : undefined;
  const effDscr = m.projectDscr?.value ?? computedDscr;

  if (effDscr !== undefined || m.llcr !== undefined) {
    const refs = [m.projectCfads?.ref, m.annualDebtService?.ref, m.projectDscr?.ref, m.llcr?.ref].filter(
      (x): x is DesalCellRef => Boolean(x),
    );
    const issues: string[] = [];
    let status: DesalCheckStatus = "PASS";

    if (computedDscr !== undefined && m.projectDscr !== undefined) {
      if (Math.abs(m.projectDscr.value - computedDscr) > 0.05) {
        status = "FAIL";
        issues.push(`Reported DSCR (${fmtMult(m.projectDscr.value)}) ≠ CFADS / Debt Service (${fmtMult(computedDscr)})`);
      }
    }
    if (effDscr !== undefined) {
      if (effDscr < failDscr) {
        status = "FAIL";
        issues.push(`Project DSCR (${fmtMult(effDscr)}) breaches hard debt-sizing floor ${fmtMult(failDscr)}`);
      } else if (effDscr < minDscr) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Project DSCR (${fmtMult(effDscr)}) below IWP target ${fmtMult(minDscr)}`);
      }
    }
    if (m.llcr !== undefined) {
      if (m.llcr.value < failLlcr) {
        status = "FAIL";
        issues.push(`LLCR (${fmtMult(m.llcr.value)}) breaches hard floor ${fmtMult(failLlcr)}`);
      } else if (m.llcr.value < minLlcr) {
        if (status === "PASS") status = "WATCH";
        issues.push(`LLCR (${fmtMult(m.llcr.value)}) below IWP target ${fmtMult(minLlcr)}`);
      }
    }

    checks.push({
      id: "DESAL-03A",
      category: "Project Debt Sizing (DSCR/LLCR), DSRA & WPA Concession Tail",
      title: "Project-Finance Debt Sizing (DSCR & LLCR)",
      status,
      expected: `DSCR >= ${fmtMult(minDscr)} · LLCR >= ${fmtMult(minLlcr)}`,
      actual: `DSCR ${fmtMult(effDscr)} · LLCR ${fmtMult(m.llcr?.value)}`,
      detail:
        issues.length === 0
          ? `Debt sizing clears institutional IWP covenants (DSCR ${fmtMult(effDscr)}, LLCR ${fmtMult(m.llcr?.value)}).`
          : issues.join("; "),
      refs,
    });
  }

  // DESAL-03B: DSRA Liquidity Runway & WPA Concession Tenor / Tail vs Senior Debt Tenor
  const computedDsraMos =
    m.dsraBalance !== undefined && m.annualDebtService !== undefined && m.annualDebtService.value > 0
      ? (m.dsraBalance.value / m.annualDebtService.value) * 12
      : undefined;
  const effDsraMos = m.dsraMonths?.value ?? computedDsraMos;

  if (effDsraMos !== undefined || m.wpaTenorYrs !== undefined) {
    const refs = [
      m.dsraBalance?.ref,
      m.dsraMonths?.ref,
      m.annualDebtService?.ref,
      m.wpaTenorYrs?.ref,
      m.debtTenorYrs?.ref,
    ].filter((x): x is DesalCellRef => Boolean(x));
    const issues: string[] = [];
    let status: DesalCheckStatus = "PASS";

    if (computedDsraMos !== undefined && m.dsraMonths !== undefined) {
      if (Math.abs(m.dsraMonths.value - computedDsraMos) > 0.4) {
        status = "FAIL";
        issues.push(`Reported DSRA (${m.dsraMonths.value.toFixed(1)} mos) ≠ DSRA Balance / Monthly Debt Service (${computedDsraMos.toFixed(1)} mos)`);
      }
    }
    if (effDsraMos !== undefined) {
      if (effDsraMos < failDsraMos) {
        status = "FAIL";
        issues.push(`DSRA runway (${effDsraMos.toFixed(1)} mos) breaches hard minimum ${failDsraMos.toFixed(1)} mos`);
      } else if (effDsraMos < minDsraMos) {
        if (status === "PASS") status = "WATCH";
        issues.push(`DSRA runway (${effDsraMos.toFixed(1)} mos) below ${minDsraMos.toFixed(1)}-month standard`);
      }
    }
    if (m.wpaTenorYrs !== undefined) {
      if (m.wpaTenorYrs.value < failWpaTenor) {
        status = "FAIL";
        issues.push(`WPA concession tenor (${m.wpaTenorYrs.value.toFixed(1)} yrs) below hard floor ${failWpaTenor.toFixed(1)} yrs`);
      } else if (m.wpaTenorYrs.value < minWpaTenor) {
        if (status === "PASS") status = "WATCH";
        issues.push(`WPA concession tenor (${m.wpaTenorYrs.value.toFixed(1)} yrs) below ${minWpaTenor.toFixed(0)}-yr IWP benchmark`);
      }
      if (m.debtTenorYrs !== undefined) {
        const tail = m.wpaTenorYrs.value - m.debtTenorYrs.value;
        if (tail < 0) {
          status = "FAIL";
          issues.push(`Senior Debt Tenor (${m.debtTenorYrs.value.toFixed(1)} yrs) exceeds WPA Concession (${m.wpaTenorYrs.value.toFixed(1)} yrs) — uncontracted tail!`);
        } else if (tail < 2.0) {
          if (status === "PASS") status = "WATCH";
          issues.push(`Thin WPA tail (${tail.toFixed(1)} yrs < 2.0-yr lender restructuring buffer)`);
        }
      }
    }

    checks.push({
      id: "DESAL-03B",
      category: "Project Debt Sizing (DSCR/LLCR), DSRA & WPA Concession Tail",
      title: "DSRA Liquidity Runway & WPA Concession Tenor vs Senior Debt Tail",
      status,
      expected: `DSRA >= ${minDsraMos.toFixed(0)} mos · WPA >= ${minWpaTenor.toFixed(0)} yrs & >= Debt + 2y Tail`,
      actual: `DSRA ${effDsraMos !== undefined ? `${effDsraMos.toFixed(1)} mos` : "—"} · WPA ${m.wpaTenorYrs !== undefined ? `${m.wpaTenorYrs.value.toFixed(1)} yrs` : "—"} · Debt ${m.debtTenorYrs !== undefined ? `${m.debtTenorYrs.value.toFixed(1)} yrs` : "—"}`,
      detail:
        issues.length === 0
          ? `DSRA liquidity (${effDsraMos !== undefined ? `${effDsraMos.toFixed(1)} mos` : "—"}) and WPA concession tail support full debt amortization.`
          : issues.join("; "),
      refs,
    });
  }

  // DESAL-04A: Sovereign/Municipal Water Authority Credit Quality & Schedule Reconciliation
  const offtakers = parsed.offtakers;
  let igOfftakerSharePct: number | undefined;
  let maxOfftakerSharePct: number | undefined;
  let maxOfftakerName: string | undefined;

  if (offtakers.length > 0) {
    const volRows = offtakers.filter((o) => o.contractedM3Day !== undefined);
    const sumVol = volRows.reduce((s, o) => s + (o.contractedM3Day ?? 0), 0);
    const shareRowsAll = offtakers.every((o) => o.sharePct !== undefined);
    const sumShare = shareRowsAll ? offtakers.reduce((s, o) => s + (o.sharePct ?? 0), 0) : 0;
    const useVolWeights = volRows.length === offtakers.length && sumVol > 0;

    const groups = new Map<string, { label: string; weight: number; igWeight: number; nonIgWeight: number; refs: DesalCellRef[] }>();
    let totalWeight = 0;
    let totalIg = 0;
    let totalRated = 0;
    let maxNonIgShare = 0;

    for (const o of offtakers) {
      const w = useVolWeights
        ? (o.contractedM3Day! / sumVol) * 100
        : shareRowsAll && sumShare > 0
          ? (o.sharePct! / sumShare) * 100
          : 100 / offtakers.length;
      totalWeight += w;
      const g = groups.get(o.offtakerGroup) ?? { label: o.offtaker, weight: 0, igWeight: 0, nonIgWeight: 0, refs: [] };
      g.weight += w;
      if (o.isInvestmentGrade !== undefined) {
        totalRated += w;
        if (o.isInvestmentGrade) {
          g.igWeight += w;
          totalIg += w;
        } else {
          g.nonIgWeight += w;
        }
      }
      g.refs.push(...o.refs);
      groups.set(o.offtakerGroup, g);
    }

    const anyRated = totalRated > 0;
    if (anyRated && totalWeight > 0) igOfftakerSharePct = (totalIg / totalWeight) * 100;

    let topGroup: { label: string; share: number; refs: DesalCellRef[] } | undefined;
    for (const g of groups.values()) {
      const sh = totalWeight > 0 ? (g.weight / totalWeight) * 100 : 0;
      const nonIgSh = totalWeight > 0 ? (g.nonIgWeight / totalWeight) * 100 : 0;
      if (nonIgSh > maxNonIgShare) maxNonIgShare = nonIgSh;
      if (!topGroup || sh > topGroup.share) topGroup = { label: g.label, share: sh, refs: g.refs };
    }

    if (topGroup) {
      maxOfftakerSharePct = topGroup.share;
      maxOfftakerName = topGroup.label;
      const issues: string[] = [];
      let status: DesalCheckStatus = "PASS";

      if (shareRowsAll && Math.abs(sumShare - 100) > 1.5) {
        status = "FAIL";
        issues.push(`Offtaker share sum (${fmtPct(sumShare, 1)}) ≠ 100.0%`);
      }
      if (useVolWeights && nameplate !== undefined && sumVol > nameplate * 1.02) {
        status = "FAIL";
        issues.push(`Contracted offtaker capacity (${fmtM3Day(sumVol)}) exceeds SWRO nameplate (${fmtM3Day(nameplate)})`);
      }
      if (!anyRated) {
        if (status === "PASS") status = "WATCH";
        issues.push("Water authority / offtaker credit ratings missing — confirm sovereign guarantee");
      } else if (igOfftakerSharePct !== undefined) {
        if (igOfftakerSharePct < failIgPct || maxNonIgShare > 60) {
          status = "FAIL";
          issues.push(`IG water authority mix (${fmtPct(igOfftakerSharePct, 1)}) breaches bankable IWP floor (${fmtPct(failIgPct, 1)})`);
        } else if (igOfftakerSharePct < minIgPct || maxNonIgShare > 35) {
          if (status === "PASS") status = "WATCH";
          issues.push(`IG water authority mix (${fmtPct(igOfftakerSharePct, 1)}) below target ${fmtPct(minIgPct, 1)}`);
        }
      }

      checks.push({
        id: "DESAL-04A",
        category: "Water Authority Offtaker Credit & Concentration",
        title: "Water Authority / WPA Offtaker Credit Quality & Capacity Tie",
        status,
        expected: `IG Offtaker Mix >= ${fmtPct(minIgPct, 1)} · Contracted <= Nameplate & Shares = 100%`,
        actual: `IG ${anyRated ? fmtPct(igOfftakerSharePct, 1) : "Unrated"} · Lead ${topGroup.label} (${fmtPct(topGroup.share, 1)})`,
        detail:
          issues.length === 0
            ? `Sovereign/municipal WPA offtaker book (${fmtPct(igOfftakerSharePct, 1)} IG, lead authority ${topGroup.label} at ${fmtPct(topGroup.share, 1)}) provides bankable credit backing.`
            : issues.join("; "),
        refs: topGroup.refs.slice(0, 4),
      });
    }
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
      metrics: { desalScore: 0, desalGrade: "F" },
      offtakers: parsed.offtakers,
      checks: [],
      warnings: ["Detected Desalination / SWRO / WPA anchor but insufficient quantitative metrics to execute deterministic checks."],
      summary: "INCOMPLETE — Insufficient Desalination (SWRO) / IWP metrics extracted.",
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const watchCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  let score = Math.max(0, Math.min(100, 100 - failCount * 20 - watchCount * 8));
  if (failCount > 0) score = Math.min(score, 40);
  const grade: DesalMetrics["desalGrade"] =
    score >= 95 ? "A+" : score >= 85 ? "A" : score >= 75 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  const overallStatus: DesalOverallStatus = failCount > 0 ? "FAIL" : watchCount > 0 ? "WATCH" : "PASS";

  const metricsOut: DesalMetrics = {
    nameplateCapacityM3Day: nameplate,
    availabilityPct: availPct,
    annualWaterOutputMm3: effMm3,
    specificEnergyKwhPerM3: m.specificEnergyKwhPerM3?.value,
    membraneRecoveryPct: m.membraneRecoveryPct?.value,
    feedSalinityPpm: m.feedSalinityPpm?.value,
    membraneLifeYrs: m.membraneLifeYrs?.value,
    lcowPerM3: m.lcowPerM3?.value,
    epcSwroPlantCapex: epcCap,
    marineIntakeOutfallCapex: marineCap,
    totalProjectCapex: effTotalCapex,
    unitCapexPerM3Day: effUnitCap,
    blendedWpaTariffPerM3: m.blendedWpaTariffPerM3?.value,
    wpaCapacityRevenue: capRev,
    wpaVariableRevenue: varRev,
    ancillaryRevenue: m.ancillaryRevenue?.value,
    totalAnnualRevenue: effRev,
    capacityChargeSharePct: effCapShare,
    annualPowerExpense: m.annualPowerExpense?.value,
    annualChemicalMembraneExpense: m.annualChemicalMembraneExpense?.value,
    annualFixedOmExpense: m.annualFixedOmExpense?.value,
    totalAnnualOpex: effOpex,
    projectCfads: m.projectCfads?.value,
    seniorProjectDebt: m.seniorProjectDebt?.value,
    ecaOrDfiFacility: m.ecaOrDfiFacility?.value,
    sponsorEquity: m.sponsorEquity?.value,
    totalFundingSources: suActual,
    leverageLtcPct: effLtc,
    annualDebtService: m.annualDebtService?.value,
    projectDscr: effDscr,
    llcr: m.llcr?.value,
    dsraBalance: m.dsraBalance?.value,
    dsraMonths: effDsraMos,
    wpaTenorYrs: m.wpaTenorYrs?.value,
    debtTenorYrs: m.debtTenorYrs?.value,
    igOfftakerSharePct,
    maxOfftakerSharePct,
    maxOfftakerName,
    desalScore: score,
    desalGrade: grade,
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
    offtakers,
    checks,
    warnings,
    summary: `${overallStatus} — Desalination IWP Score ${score}/100 (${grade}) · ${passCount} Pass / ${watchCount} Watch / ${failCount} Fail · Capacity ${fmtM3Day(nameplate)} · SEC ${metricsOut.specificEnergyKwhPerM3 !== undefined ? `${metricsOut.specificEnergyKwhPerM3.toFixed(2)} kWh/m³` : "—"} · DSCR ${fmtMult(effDscr)} · LLCR ${fmtMult(metricsOut.llcr)}`,
  };
}

export function formatDesalinationWaterMarkdown(report: DesalAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot Institutional Desalination (SWRO) & Water-Reclamation IWP/WPA Project-Finance Audit Memo",
    "",
    `- **Engine Version:** v${mdCell(report.engineVersion, true)}`,
    `- **Source:** ${mdCell(report.sourceName, true)} (${report.sourceKind})`,
    `- **Period / Close:** ${mdCell(report.periodLabel, true)}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Desalination IWP Score **${m.desalScore}/100 (${m.desalGrade})** (${report.passCount} Pass / ${report.watchCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key SWRO Capacity, Energy & WPA Project-Finance Metrics (${mdCell(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Nameplate Capacity / Availability / Annual Output | ${fmtM3Day(m.nameplateCapacityM3Day)} / ${fmtPct(m.availabilityPct, 1)} / ${m.annualWaterOutputMm3 !== undefined ? `${m.annualWaterOutputMm3.toFixed(2)} Mm³/yr` : "—"} |`,
    `| Specific Energy (SEC) / Recovery / Membrane Life / LCOW | ${m.specificEnergyKwhPerM3 !== undefined ? `${m.specificEnergyKwhPerM3.toFixed(2)} kWh/m³` : "—"} / ${fmtPct(m.membraneRecoveryPct, 1)} / ${m.membraneLifeYrs !== undefined ? `${m.membraneLifeYrs.toFixed(1)} yrs` : "—"} / ${m.lcowPerM3 !== undefined ? `${ccySymbol(ccy)}${m.lcowPerM3.toFixed(2)}/m³` : "—"} |`,
    `| Total Project CapEx / Unit CapEx (${ccy}/(m³/d)) / Senior LTC | ${fmtMoney(m.totalProjectCapex, ccy)} / ${m.unitCapexPerM3Day !== undefined ? `${ccySymbol(ccy)}${m.unitCapexPerM3Day.toFixed(0)}/(m³/d)` : "—"} / ${fmtPct(m.leverageLtcPct, 1)} |`,
    `| Blended WPA Tariff / Capacity Share / Total Rev / CFADS | ${m.blendedWpaTariffPerM3 !== undefined ? `${ccySymbol(ccy)}${m.blendedWpaTariffPerM3.toFixed(3)}/m³` : "—"} / ${fmtPct(m.capacityChargeSharePct, 1)} / ${fmtMoney(m.totalAnnualRevenue, ccy)} / ${fmtMoney(m.projectCfads, ccy)} |`,
    `| Project DSCR / LLCR / DSRA Runway / WPA Tenor (Debt Tenor) | ${fmtMult(m.projectDscr)} / ${fmtMult(m.llcr)} / ${m.dsraMonths !== undefined ? `${m.dsraMonths.toFixed(1)} mos` : "—"} / ${m.wpaTenorYrs !== undefined ? `${m.wpaTenorYrs.toFixed(1)} yrs` : "—"} (${m.debtTenorYrs !== undefined ? `${m.debtTenorYrs.toFixed(1)} yrs` : "—"}) |`,
    `| IG Water Authority Mix / Lead Authority | ${fmtPct(m.igOfftakerSharePct, 1)} / ${mdCell(m.maxOfftakerName ?? "—", true)} (${fmtPct(m.maxOfftakerSharePct, 1)}) |`,
    "",
  ];

  if (report.offtakers.length > 0) {
    lines.push("## Water Authority & WPA Offtaker Schedule", "", `| Offtaker | Rating | IG | Contracted m³/day | WPA Tariff (${ccy}/m³) | Share % |`, "| --- | --- | --- | --- | --- | --- |");
    for (const o of report.offtakers) {
      const igLabel = o.isInvestmentGrade === true ? "Yes" : o.isInvestmentGrade === false ? "No" : "Unrated";
      lines.push(
        `| ${mdCell(o.offtaker, true)} | ${mdCell(o.creditRating ?? "—", true)} | ${igLabel} | ${fmtM3Day(o.contractedM3Day)} | ${o.tariffPerM3 !== undefined ? `${ccySymbol(ccy)}${o.tariffPerM3.toFixed(3)}` : "—"} | ${fmtPct(o.sharePct, 1)} |`,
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
