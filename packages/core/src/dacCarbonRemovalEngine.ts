/**
 * Crossfoot v20.6.0 — 81st Enterprise Super-Engine:
 * Institutional Direct-Air-Capture (DAC) & Engineered Carbon-Removal (CDR) Project-Finance,
 * Statutory IRA §45Q ($180/t) & Frontier/Microsoft Advance-Market-Commitment (AMC) Offtake Engine
 * (1PointFive Stratos / Climeworks Mammoth & Cypress / Heirloom / CarbonCapture Bison / Frontier AMC / Isometric / Puro.earth).
 *
 * Deterministic DAC & CDR project-finance audit covering:
 *  - DAC-01A/B/C: Nameplate Capture Capacity (tCO2/yr), Utilization (>= 85%), Gross Capture vs Parasitic Energy
 *    Emissions & Net CO2 Removal Tie (net <= gross, parasitic <= 25%), Specific Thermal (GJ/t) & Electric (kWh/t)
 *    Energy Intensity, LCOC ($/tCO2) & Unit Installed CapEx ($/tCO2-yr)
 *  - DAC-02A/B/C: Statutory 26 U.S.C. §45Q DAC Tax-Credit Ceiling ($180/tCO2 Class VI Sequestration / $130/tCO2
 *    Utilization, >= 1,000 tCO2/yr DAC Eligibility Floor & 12-Yr Credit Window), Blended CDR + §45Q / §6417-§6418
 *    Revenue Stack Tie, Energy + Sorbent + O&M + MRV to Project CFADS Bridge & Construction Sources = Uses + LTC (<= 65%)
 *  - DAC-03A/B/C: Project Debt Sizing — DSCR (>= 1.40x) & LLCR (>= 1.55x), DSRA Runway (>= 6 mos) &
 *    AMC/CDR Offtake WALT (>= 8 yrs & >= Senior Debt Tenor)
 *  - DAC-04A/B: EPA Class VI Sequestration Well Injection Capacity Headroom (>= 1.0x Gross Capture),
 *    Geological Permanence (>= 1,000 yrs) & Sorbent Lifetime / Water Intensity (tH2O/tCO2)
 *  - DAC-05A/B: Corporate/AMC CDR Offtaker Schedule Volume (tCO2/yr), Share (100%) & Weighted Price Reconciliation,
 *    Investment-Grade Buyer Mix (>= 70%) & Single-Buyer Concentration Ceiling (<= 55%, Subsidiary-Normalized)
 *  - DAC-ERR / DAC-NEG: Fail-Closed DAC-Scoped Formula/Stale Gate & Physical/Statutory Bounds Gate
 */

import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parseFinancialNumber } from "./decimal.ts";

export type DacCheckStatus = "PASS" | "WATCH" | "FAIL";
export type DacOverallStatus = "PASS" | "WATCH" | "FAIL" | "INCOMPLETE";
export type DacSequestrationPathway = "SEQUESTRATION" | "UTILIZATION" | "UNKNOWN";

export interface DacCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface DacCheck {
  id: string;
  category:
    | "Capture Mass-Balance, Parasitic Emissions & Energy Intensity"
    | "IRA §45Q Tax Credit, CDR Revenue Stack, CFADS & Capital Stack"
    | "Project Debt Sizing (DSCR/LLCR), DSRA & Offtake Tenor"
    | "Class VI Sequestration, Permanence & Sorbent/Water Ops"
    | "CDR Offtaker Credit & Concentration"
    | "Formula & Integrity Gate";
  title: string;
  status: DacCheckStatus;
  expected?: string;
  actual?: string;
  delta?: string;
  detail: string;
  refs: DacCellRef[];
}

export interface DacOfftakerRow {
  offtaker: string;
  offtakerGroup: string;
  creditRating?: string;
  isInvestmentGrade?: boolean;
  contractedTpy?: number;
  pricePerTon?: number;
  sharePct?: number;
  refs: DacCellRef[];
}

export interface DacMetrics {
  pathway: DacSequestrationPathway;
  nameplateCapacityTpy?: number;
  utilizationPct?: number;
  grossCapturedTpy?: number;
  parasiticEmissionsTpy?: number;
  parasiticSharePct?: number;
  netRemovedTpy?: number;
  thermalEnergyGjPerT?: number;
  electricEnergyKwhPerT?: number;
  totalEnergyGjPerT?: number;
  waterIntensityTPerT?: number;
  sorbentLifetimeYrs?: number;
  lcocPerTon?: number;
  statutory45qMaxPerTon?: number;
  claimed45qCreditPerTon?: number;
  creditWindowYrs?: number;
  epcCapturePlantCapex?: number;
  classViWellCapex?: number;
  totalProjectCapex?: number;
  unitCapexPerTpy?: number;
  blendedCdrPricePerTon?: number;
  annualCdrOfftakeRevenue?: number;
  annual45qRevenue?: number;
  transferDiscountPct?: number;
  net45qProceeds?: number;
  ancillaryRevenue?: number;
  totalAnnualRevenue?: number;
  annualEnergyExpense?: number;
  annualSorbentAndOmExpense?: number;
  annualMrvAndStorageExpense?: number;
  totalAnnualOpex?: number;
  projectCfads?: number;
  seniorProjectDebt?: number;
  doeDacHubGrant?: number;
  sponsorEquity?: number;
  totalFundingSources?: number;
  leverageLtcPct?: number;
  annualDebtService?: number;
  projectDscr?: number;
  llcr?: number;
  dsraBalance?: number;
  dsraMonths?: number;
  offtakeWaltYrs?: number;
  debtTenorYrs?: number;
  classViInjectionCapacityTpy?: number;
  classViHeadroomRatio?: number;
  permanenceYrs?: number;
  contractedOfftakePct?: number;
  igOfftakerSharePct?: number;
  maxOfftakerSharePct?: number;
  maxOfftakerName?: string;
  dacScore: number;
  dacGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface DacAuditOptions {
  /** Minimum DAC facility utilization % (default 85.0%; fail < 70.0%) */
  minUtilizationPct?: number;
  /** Maximum parasitic energy emissions % of gross captured CO2 (default 25.0%; fail > 40.0%) */
  maxParasiticPct?: number;
  /** Maximum unit installed CapEx per annual tCO2 capacity in USD/EUR/GBP (default $2,500/tCO2-yr; fail > $4,500/tCO2-yr) */
  maxCapexPerTpy?: number;
  /** Maximum senior project leverage LTC % (default 65.0%; fail > 80.0%) */
  maxLeverageLtcPct?: number;
  /** Minimum project DSCR (default 1.40x; fail < 1.15x) */
  minDscr?: number;
  /** Minimum LLCR (default 1.55x; fail < 1.25x) */
  minLlcr?: number;
  /** Minimum DSRA months (default 6.0; fail < 3.0) */
  minDsraMonths?: number;
  /** Minimum AMC/CDR offtake WALT in years (default 8.0; fail < 5.0) */
  minOfftakeWaltYrs?: number;
  /** Minimum contracted CDR offtake coverage % of net removal (default 70.0%; fail < 50.0%) */
  minContractedOfftakePct?: number;
  /** Minimum Investment-Grade CDR buyer share % (default 70.0%; fail < 45.0%) */
  minIgOfftakerPct?: number;
  /** Maximum single CDR buyer concentration % (default 55.0%; fail > 75.0%) */
  maxOfftakerConcPct?: number;
  /** Materiality tolerance in workbook currency (default 10000; 0 = exact) */
  materialityAbs?: number;
  /** Override currency code */
  currency?: string;
}

export interface DacAuditReport {
  engineVersion: string;
  sourceName: string;
  sourceKind: "XLSX" | "PDF";
  currency: string;
  periodLabel: string;
  overallStatus: DacOverallStatus;
  passCount: number;
  watchCount: number;
  failCount: number;
  metrics: DacMetrics;
  offtakers: DacOfftakerRow[];
  checks: DacCheck[];
  warnings: string[];
  summary: string;
}

interface ExtractedMetric {
  value: number;
  ref: DacCellRef;
  label: string;
  raw?: string;
}

type MetricKey =
  | "nameplateCapacityTpy"
  | "utilizationPct"
  | "grossCapturedTpy"
  | "parasiticEmissionsTpy"
  | "parasiticSharePct"
  | "netRemovedTpy"
  | "thermalEnergyGjPerT"
  | "electricEnergyKwhPerT"
  | "totalEnergyGjPerT"
  | "waterIntensityTPerT"
  | "sorbentLifetimeYrs"
  | "lcocPerTon"
  | "claimed45qCreditPerTon"
  | "creditWindowYrs"
  | "epcCapturePlantCapex"
  | "classViWellCapex"
  | "totalProjectCapex"
  | "unitCapexPerTpy"
  | "blendedCdrPricePerTon"
  | "annualCdrOfftakeRevenue"
  | "annual45qRevenue"
  | "transferDiscountPct"
  | "net45qProceeds"
  | "ancillaryRevenue"
  | "totalAnnualRevenue"
  | "annualEnergyExpense"
  | "annualSorbentAndOmExpense"
  | "annualMrvAndStorageExpense"
  | "totalAnnualOpex"
  | "projectCfads"
  | "seniorProjectDebt"
  | "doeDacHubGrant"
  | "sponsorEquity"
  | "totalFundingSources"
  | "leverageLtcPct"
  | "annualDebtService"
  | "projectDscr"
  | "llcr"
  | "dsraBalance"
  | "dsraMonths"
  | "offtakeWaltYrs"
  | "debtTenorYrs"
  | "classViInjectionCapacityTpy"
  | "permanenceYrs"
  | "contractedOfftakePct";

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
  NOK: "NOK ",
  SEK: "SEK ",
  DKK: "DKK ",
  NZD: "NZ$",
  INR: "₹",
  CNY: "¥",
  MXN: "MX$",
  BRL: "R$",
  ZAR: "R",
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

function fmtTons(v: number | undefined): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(3)} MtCO2/yr`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)} ktCO2/yr`;
  return `${sign}${abs.toFixed(0)} tCO2/yr`;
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

const DAC_ANCHOR_RE =
  /\b(?:direct\s*air\s*capture|dac\s+(?:facility|plant|hub|project|spv|module|sorbent|solvent|capture)|engineered\s+carbon\s+removal|carbon\s+dioxide\s+removal|\bcdr\s+(?:offtake|credit|ton|pricing|purchase|agreement|revenue|removal)|45q\b|section\s*45q|§\s*45q|class\s*vi\s+(?:sequestration|injection|well|permit)|geological\s+sequestration|tco2\s*\/\s*yr|ktco2|mtco2|frontier\s+amc|advance\s+market\s+commitment|puro\.?earth|isometric\s+(?:mrv|registry|certified)|climeworks|1pointfive|stratos\s+dac|heirloom\s+dac|sorbent\s+(?:lifetime|degradation|replacement)|parasitic\s+(?:emissions?|energy)|levelized\s+cost\s+of\s+capture|\blcoc\b)\b/i;

const NEGATED_DAC_RE =
  /\b(?:not\s+(?:a\s+)?(?:direct\s*air\s*capture|dac|cdr|(?:(?:section|§)\s*)?45q)|non[-\s]?dac\b|no\s+(?:direct\s*air\s*capture|dac|(?:(?:section|§)\s*)?45q|class\s*vi|carbon\s+removal)|excludes?\s+(?:direct\s*air\s*capture|dac|(?:(?:section|§)\s*)?45q|carbon\s+capture|carbon\s+removal)|without\s+(?:dac|(?:(?:section|§)\s*)?45q|carbon\s+capture))\b/i;

const DAC_SHEET_RE =
  /\b(?:dac|cdr|carbon\s*removal|direct\s*air|45q|class\s*vi|sequestr|capture|sorbent|offtake|buyer|amc|debt|capex|sources|uses|cfads|waterfall|summary|model|input|assumption|dashboard|overview|project|finance)\b/i;

const UNRELATED_SHEET_RE =
  /\b(?:saf|biorefinery|geothermal|egs|cpace|solar|ftth|fiber|rmbs|mortgage|nuclear|smr|offshore\s*wind|lng|lithium|aviation|telecom|bess|semiconductor|clearing|continuation|stadium|eca|settlement|music|litigation|msr|timber|cat\s*bond|student|credit\s*card|franchise|muni|crypto|stablecoin|auto\s*abs|gpu|pharma|shipping)\b/i;

function detectCurrencyFromText(text: string): string | undefined {
  if (/\b(?:USD|US\$)\b|\$/i.test(text)) return "USD";
  if (/\bEUR\b|€/i.test(text)) return "EUR";
  if (/\bGBP\b|£/i.test(text)) return "GBP";
  if (/\bCAD\b|C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|A\$/i.test(text)) return "AUD";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bJPY\b|¥/i.test(text)) return "JPY";
  if (/\bKRW\b|₩/i.test(text)) return "KRW";
  if (/\bNOK\b/i.test(text)) return "NOK";
  if (/\bSEK\b/i.test(text)) return "SEK";
  return undefined;
}

function detectScaleFromHeader(text: string): number {
  const s = text.toLowerCase();
  if (/(?:^|[\s(\[])(?:in\s+)?(?:usd|eur|gbp|cad|aud|chf|jpy|\$|€|£)?\s*(?:billions?|bn|\$b|€b|£b)(?:$|[\s)\],;:])/.test(s)) return 1e9;
  if (/(?:^|[\s(\[])(?:in\s+)?(?:usd|eur|gbp|cad|aud|chf|jpy|\$|€|£)?\s*(?:millions?|mm|\$m|€m|£m|mn)(?:$|[\s)\],;:])/.test(s)) return 1e6;
  if (/(?:^|[\s(\[])(?:in\s+)?(?:usd|eur|gbp|cad|aud|chf|jpy|\$|€|£)?\s*(?:thousands?|\$k|€k|£k|'000|000s)(?:$|[\s)\],;:])/.test(s)) return 1e3;
  return 1;
}

function isUnitMetricKey(key: MetricKey): boolean {
  return (
    key === "utilizationPct" ||
    key === "parasiticSharePct" ||
    key === "thermalEnergyGjPerT" ||
    key === "electricEnergyKwhPerT" ||
    key === "totalEnergyGjPerT" ||
    key === "waterIntensityTPerT" ||
    key === "sorbentLifetimeYrs" ||
    key === "lcocPerTon" ||
    key === "claimed45qCreditPerTon" ||
    key === "creditWindowYrs" ||
    key === "unitCapexPerTpy" ||
    key === "blendedCdrPricePerTon" ||
    key === "transferDiscountPct" ||
    key === "leverageLtcPct" ||
    key === "projectDscr" ||
    key === "llcr" ||
    key === "dsraMonths" ||
    key === "offtakeWaltYrs" ||
    key === "debtTenorYrs" ||
    key === "permanenceYrs" ||
    key === "contractedOfftakePct"
  );
}

function isTonMetricKey(key: MetricKey): boolean {
  return (
    key === "nameplateCapacityTpy" ||
    key === "grossCapturedTpy" ||
    key === "parasiticEmissionsTpy" ||
    key === "netRemovedTpy" ||
    key === "classViInjectionCapacityTpy"
  );
}

function isPctMetricKey(key: MetricKey): boolean {
  return (
    key === "utilizationPct" ||
    key === "parasiticSharePct" ||
    key === "transferDiscountPct" ||
    key === "leverageLtcPct" ||
    key === "contractedOfftakePct"
  );
}

function normalizeTonValue(val: number, label: string, raw?: string): number {
  const ctx = `${label} ${raw ?? ""}`;
  if (/\bmt\s*co2|\bmtpa\b|\bmegaton/i.test(ctx) || /\(\s*mt\b/i.test(ctx)) {
    return Math.abs(val) < 5_000 ? val * 1_000_000 : val;
  }
  if (/\bkt\s*co2|\bktpa\b|\bkiloton|\bthousand\s+t(?:ons?|onnes?|co2)/i.test(ctx) || /\(\s*kt\b/i.test(ctx)) {
    return Math.abs(val) < 50_000 ? val * 1_000 : val;
  }
  return val;
}

function normalizePctValue(val: number, excelPctFmt?: string | boolean, raw?: string): number {
  // RT193-07: String literals containing "%" (parsed by parseFinancialNumber) are ALREADY in percent points (e.g. "0.8%" -> 0.8),
  // whereas Excel numeric cells with percent numFmt/isPercentFmt are stored as decimal fractions (e.g. 0.008 -> 0.8%).
  if (raw && raw.includes("%")) return val;
  const hasExcelPct = typeof excelPctFmt === "boolean" ? excelPctFmt : Boolean(excelPctFmt && excelPctFmt.includes("%"));
  if (hasExcelPct && Math.abs(val) <= 1.5) return val * 100;
  if (!hasExcelPct && Math.abs(val) > 0 && Math.abs(val) <= 1.0) return val * 100;
  return val;
}

function parseFlexibleNumber(raw: string, bannerScale = 1): number | undefined {
  const s = cleanText(raw);
  if (!s || s === "-" || s === "—" || s === "–" || /^n\/?a$/i.test(s)) return undefined;
  const strippedUnit = s
    .replace(/\s*(?:tco2e?|tco2|ktco2e?|ktco2|mtco2e?|mtco2|tpa|ktpa|mtpa|t\/yr|tco2\/yr|gj\/t(?:co2)?|kwh\/t(?:co2)?|mwh\/t(?:co2)?|th2o\/t(?:co2)?|t\s*h2o\/t|\/tco2(?:-yr)?|\/t-yr|\/ton(?:ne)?|\/t\b|yrs?|years?|mos?|months?|x)\s*$/i, "")
    .trim();
  const parsed = parseFinancialNumber(strippedUnit, {
    bannerScale: BigInt(Math.round(bannerScale)),
  });
  if (parsed) {
    return Number(parsed.valueMicro) / 1_000_000;
  }
  const numMatch = strippedUnit.match(/^([+-]?\d[\d,]*(?:\.\d+)?)$/);
  if (numMatch) {
    const n = Number(numMatch[1]!.replace(/,/g, ""));
    return Number.isFinite(n) ? n * bannerScale : undefined;
  }
  return undefined;
}

function classifyMetricLabel(rawLabel: string): MetricKey | undefined {
  const l = cleanText(rawLabel).toLowerCase();
  if (!l || l.length < 2) return undefined;

  // Distractor guards (historical/sensitivity/illustrative/target/covenant limits)
  if (
    /\b(?:sensitivity|downside\s+case|upside\s+case|stress\s+case|covenant\s+(?:min|max|floor|cap|limit)|minimum\s+required|maximum\s+allowed|benchmark|peer\s+avg|industry\s+avg|prior\s+year|fy202[0-3]\s+actual|illustrative|example)\b/.test(
      l,
    )
  ) {
    return undefined;
  }

  // Mass-balance & Capacity
  if (/\b(?:nameplate|design|installed|rated)\b.*\b(?:capacity|capture|dac)\b/.test(l) && !/\b(?:capex|cost|class\s*vi|injection|well)\b/.test(l)) {
    return "nameplateCapacityTpy";
  }
  if (/\b(?:class\s*vi|sequestration|injection|storage)\b.*\b(?:well\s+)?(?:capacity|limit|permitted|rate)\b/.test(l) && !/\b(?:capex|cost|expense|opex)\b/.test(l)) {
    return "classViInjectionCapacityTpy";
  }
  if (/\b(?:utilization|capacity\s+factor|plant\s+availability|operating\s+factor)\b/.test(l) && !/\b(?:pathway|eor|credit)\b/.test(l)) {
    return "utilizationPct";
  }
  if (/\b(?:parasitic|lifecycle\s+energy|energy\s+penalty|scope\s*[12]\s+process)\b.*(?:%|\b(?:pct|percent|share|ratio|rate)\b)/.test(l)) {
    return "parasiticSharePct";
  }
  if (/\b(?:parasitic|process|lifecycle\s+energy)\b.*\b(?:emissions?|co2|deduction|tco2|tons?|tonnes?)\b/.test(l)) {
    return "parasiticEmissionsTpy";
  }
  if (/\b(?:gross)\b.*\b(?:co2\s+)?(?:captured?|capture\s+volume|removal|tco2|tons?|tonnes?|output)\b/.test(l)) {
    return "grossCapturedTpy";
  }
  if (/\b(?:net)\b.*\b(?:co2\s+)?(?:removed|removal|cdr|negative\s+emissions?|captured?|volume|output|tco2)\b/.test(l) && !/\b(?:revenue|proceeds|income|price|margin|45q)\b/.test(l)) {
    return "netRemovedTpy";
  }

  // Energy, Water, Sorbent & LCOC
  if (/\b(?:thermal|heat)\b.*\b(?:energy|intensity|demand|consumption|gj)\b/.test(l)) {
    return "thermalEnergyGjPerT";
  }
  if (/\b(?:electric|electrical|power)\b.*\b(?:energy|intensity|demand|consumption|kwh|mwh)\b/.test(l) && !/\b(?:expense|cost|opex|spend)\b/.test(l)) {
    return "electricEnergyKwhPerT";
  }
  if (/\b(?:total\s+energy|specific\s+energy)\b.*\b(?:intensity|gj|consumption)\b/.test(l)) {
    return "totalEnergyGjPerT";
  }
  if (/\b(?:water)\b.*\b(?:intensity|consumption|usage|use|ratio|h2o)\b/.test(l)) {
    return "waterIntensityTPerT";
  }
  if (/\b(?:sorbent|solvent|contactor|media)\b.*\b(?:life(?:time)?|longevity|replacement\s+cycle|durability)\b/.test(l)) {
    return "sorbentLifetimeYrs";
  }
  if (/\b(?:lcoc|levelized\s+cost\s+of\s+(?:capture|carbon|removal|dac))\b/.test(l)) {
    return "lcocPerTon";
  }

  // IRA §45Q Credit & Revenue Stack
  if (/\b(?:45q|section\s*45q|§\s*45q)\b.*\b(?:window|period|duration|term|years?|yrs?)\b/.test(l)) {
    return "creditWindowYrs";
  }
  if (/\b(?:45q|section\s*45q|§\s*45q)\b.*(?:\/\s*t|\b(?:rate|credit\s+per|per\s+ton|claimed|unit)\b)/.test(l) && !/\b(?:revenue|annual|total|proceeds)\b/.test(l)) {
    return "claimed45qCreditPerTon";
  }
  if (/\b(?:transfer|6418|6417|monetization|syndication)\b.*\b(?:discount|haircut|fee)\b/.test(l)) {
    return "transferDiscountPct";
  }
  if (/\b(?:net)\b.*\b(?:45q|tax\s*credit|6418|6417)\b.*\b(?:proceeds|revenue|cash)\b/.test(l)) {
    return "net45qProceeds";
  }
  if (/\b(?:annual|gross|total)?\s*(?:45q|section\s*45q|§\s*45q|tax\s*credit)\b.*\b(?:revenue|credit|value|income|benefit)\b/.test(l)) {
    return "annual45qRevenue";
  }
  if (/\b(?:blended|weighted\s+avg|average|contracted)?\s*(?:cdr|amc|offtake|voluntary\s+carbon)\b.*(?:\/\s*t|\b(?:price|rate|per\s+ton)\b)/.test(l)) {
    return "blendedCdrPricePerTon";
  }
  if (/\b(?:annual|total)?\s*(?:cdr|amc|voluntary|carbon\s+removal|offtake)\b.*\b(?:revenue|sales|income)\b/.test(l) && !/\b(?:total\s+annual\s+revenue|consolidated)\b/.test(l)) {
    return "annualCdrOfftakeRevenue";
  }
  if (/\b(?:ancillary|co2\s+sales|other\s+operating)\b.*\b(?:revenue|income)\b/.test(l)) {
    return "ancillaryRevenue";
  }
  if (/\b(?:total|gross|consolidated)\s*(?:annual\s+)?(?:project\s+)?(?:revenue|revenues)\b/.test(l)) {
    return "totalAnnualRevenue";
  }

  // OpEx & CFADS
  if (/\b(?:annual|total)?\s*(?:energy|power|electricity|heat|thermal|utility)\b.*\b(?:expense|cost|opex|spend)\b/.test(l)) {
    return "annualEnergyExpense";
  }
  if (
    /\b(?:annual|total)?\s*(?:sorbent|solvent|o&m|operations?\s*(?:&|and)\s*maint|operating\s*maint)\b.*\b(?:expense|cost|opex|spend)\b/.test(l) &&
    !/\b(?:life|lifetime|degradation|inventory|capex|fte|headcount|mass|loading|term)\b/.test(l)
  ) {
    return "annualSorbentAndOmExpense";
  }
  if (/\b(?:annual|total)?\s*(?:mrv|monitoring|sequestration|injection|storage|class\s*vi|transport)\b.*\b(?:expense|cost|opex|fee|spend)\b/.test(l)) {
    return "annualMrvAndStorageExpense";
  }
  if (/\b(?:total)\s*(?:annual\s+)?(?:operating\s+expenses?|opex|operating\s+costs?)\b/.test(l)) {
    return "totalAnnualOpex";
  }
  if (/\b(?:project\s+)?(?:cfads|cash\s+flow\s+available\s+for\s+debt\s+service)\b/.test(l)) {
    return "projectCfads";
  }

  // CapEx & Capital Stack (RT193-06: check totalProjectCapex BEFORE sub-component EPC/Class VI CapEx!)
  if (/\b(?:unit|specific)\s*(?:installed\s+)?(?:capex|capital\s+cost|capital\s+intensity)\b/.test(l) || /\b(?:capex|capital\s+cost)\s*(?:per\s+ton|\/\s*tco2|\/\s*t-yr|per\s+tpy)\b/.test(l)) {
    return "unitCapexPerTpy";
  }
  if (/\b(?:total)\s*(?:project\s+|installed\s+|dac\s+(?:plant\s+)?)?(?:capex|capital\s+cost|uses\s+of\s+funds|project\s+uses)\b/.test(l)) {
    return "totalProjectCapex";
  }
  if (/\b(?:epc|dac\s+plant|capture\s+plant|capture\s+modules?|air\s+contactor)\b.*\b(?:capex|capital\s+cost|construction)\b/.test(l)) {
    return "epcCapturePlantCapex";
  }
  if (/\b(?:class\s*vi|sequestration|well|pipeline|storage|bop|balance\s+of\s+plant)\b.*\b(?:capex|capital\s+cost|construction)\b/.test(l)) {
    return "classViWellCapex";
  }
  if (/\b(?:senior)\s*(?:project\s+|secured\s+|term\s+)?(?:debt|loan|facility)\b/.test(l) && !/\b(?:service|tenor|maturity|ltc|leverage|dscr)\b/.test(l)) {
    return "seniorProjectDebt";
  }
  if (/\b(?:doe|dac\s+hub|government|federal|48c)\b.*\b(?:grant|award|subsidy|funding|proceeds)\b/.test(l)) {
    return "doeDacHubGrant";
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

  // Debt Sizing, DSRA, Tenor & Permanence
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
  if (/\b(?:offtake|amc|cdr)\b.*\b(?:walt|weighted\s+avg\s+term|weighted\s+average\s+(?:lease|offtake|contract)\s+term|tenor)\b/.test(l) || /^walt\b/.test(l)) {
    return "offtakeWaltYrs";
  }
  if (/\b(?:senior\s+)?(?:debt|loan|facility)\s*(?:tenor|maturity|term)\b/.test(l)) {
    return "debtTenorYrs";
  }
  if (/\b(?:geological\s+)?(?:permanence|durability|storage\s+duration|sequestration\s+durability)\b/.test(l)) {
    return "permanenceYrs";
  }
  if (/\b(?:contracted|committed|amc)\b.*(?:%|\b(?:offtake\s+)?(?:coverage|share|pct|percent|ratio)\b)/.test(l)) {
    return "contractedOfftakePct";
  }

  return undefined;
}

const IG_RATINGS = new Set([
  "AAA", "AA+", "AA", "AA-", "A+", "A", "A-", "BBB+", "BBB", "BBB-",
  "AAA", "AA1", "AA2", "AA3", "A1", "A2", "A3", "BAA1", "BAA2", "BAA3",
  "A-1+", "A-1", "P-1", "F1+", "F1",
]);

const HY_RATINGS = new Set([
  "BB+", "BB", "BB-", "B+", "B", "B-", "CCC+", "CCC", "CCC-", "CC", "C", "D", "SD", "RD",
  "BA1", "BA2", "BA3", "B1", "B2", "B3", "CAA1", "CAA2", "CAA3", "CA",
]);

function parseCreditRating(raw: string): { rating?: string; isIg?: boolean } {
  const clean = cleanText(raw);
  if (!clean || /^(?:—|-|n\/?a|nr|unrated|not\s*rated|tbd)$/i.test(clean)) return {};
  // RT193-14: Avoid false positives on facility/share-class codes like "Phase A1", "Train B2", "Class A", "Series A", "Tranche A", "Tier C"
  if (/\b(?:phase|train|well|module|unit|terminal|hub|site|class|series|tranche|tier|stage|zone|block|grade)\s+[a-z]\d?\b/i.test(clean)) {
    return {};
  }
  const tokens = clean.split(/[\s/,;()]+/).filter(Boolean);
  for (const tok of tokens) {
    const up = tok.toUpperCase();
    // Single-letter "A" / "C" / "D" only accepted when it's the sole token or accompanied by agency name
    if ((up === "A" || up === "C" || up === "D") && tokens.length > 1 && !/\b(?:s&p|fitch|moody|dbrs|kbra|rating)\b/i.test(clean)) {
      continue;
    }
    if (IG_RATINGS.has(up)) return { rating: tok, isIg: true };
    if (HY_RATINGS.has(up)) return { rating: tok, isIg: false };
  }
  return {};
}

function normalizeBuyerGroup(name: string): string {
  const low = cleanText(name)
    .toLowerCase()
    .replace(/\b(?:inc\.?|corp\.?|corporation|llc|ltd\.?|limited|plc|ag|se|sa|nv|bv|gmbh|holdings?|group|international|global|usa|us|ireland|europe|uk|operations?|climate|sustainability|ventures?|fund|amc|buyers?)\b/g, " ")
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
  if (/\bmicrosoft\b/.test(low)) return "microsoft";
  if (/\b(?:alphabet|google)\b/.test(low)) return "alphabet";
  if (/\b(?:meta|facebook)\b/.test(low)) return "meta";
  if (/\bfrontier\b/.test(low)) return "frontier";
  if (/\bstripe\b/.test(low)) return "stripe";
  if (/\bshopify\b/.test(low)) return "shopify";
  if (/\b(?:jpmorgan|jp\s*morgan|chase)\b/.test(low)) return "jpmorgan";
  if (/\bairbus\b/.test(low)) return "airbus";
  if (/\bamazon\b|\baws\b/.test(low)) return "amazon";
  if (/\bmckinsey\b/.test(low)) return "mckinsey";
  if (/\bboston\s+consulting\b|\bbcg\b/.test(low)) return "bcg";
  if (/\bswiss\s*re\b/.test(low)) return "swiss re";
  if (/\b(?:ubs|credit\s+suisse)\b/.test(low)) return "ubs";
  if (/\b(?:at&t|att)\b/.test(low)) return "att";
  if (/\b(?:h&m|hm)\b/.test(low)) return "hm";
  return low || cleanText(name).toLowerCase();
}

function isSummaryRowLabel(text: string): boolean {
  return /^(?:total|subtotal|sub-total|grand\s+total|weighted\s+avg|weighted\s+average|average|avg|portfolio\s+total|all\s+buyers|all\s+offtakers)\b/i.test(
    cleanText(text),
  );
}

interface ParsedDacSource {
  hasAnchor: boolean;
  negatedAnchor: boolean;
  pathway: DacSequestrationPathway;
  currency: string;
  periodLabel: string;
  metrics: Partial<Record<MetricKey, ExtractedMetric>>;
  offtakers: DacOfftakerRow[];
  relevantSheets: Set<string>;
  formulaErrors: Array<{ sheet: string; address: string; code: string }>;
  staleFormulaCells: Array<{ sheet: string; address: string }>;
  unmappedOpexLabels: string[];
  warnings: string[];
}

function cellVal(cell: XlsxCellModel | undefined): number | string | boolean | null | undefined {
  if (!cell) return undefined;
  return cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
}

function parseWorkbookDac(wb: XlsxWorkbookModel, opts?: DacAuditOptions): ParsedDacSource {
  const metrics: Partial<Record<MetricKey, ExtractedMetric>> = {};
  const offtakers: DacOfftakerRow[] = [];
  const relevantSheets = new Set<string>();
  const formulaErrors: Array<{ sheet: string; address: string; code: string }> = [];
  const staleFormulaCells: Array<{ sheet: string; address: string }> = [];
  const unmappedOpexLabels: string[] = [];
  const warnings: string[] = [];

  let hasAnchor = false;
  let negatedAnchor = false;
  let sawSeqPathway = false;
  let sawUtilPathway = false;
  let detectedCcy: string | undefined = opts?.currency?.toUpperCase();
  let periodLabel = "FY2026";

  // Pass 1: Detect anchor, pathway, currency, period, and DAC-relevant sheets
  for (const sheet of wb.sheets) {
    let sheetAnchored = false;
    for (const cell of sheet.cells.values()) {
      const cv = cellVal(cell);
      const s = typeof cv === "string" ? cv : "";
      if (s) {
        if (DAC_ANCHOR_RE.test(s)) {
          hasAnchor = true;
          sheetAnchored = true;
        }
        if (NEGATED_DAC_RE.test(s)) negatedAnchor = true;
        if (/\b(?:class\s*vi|geological\s+sequestration|saline\s+aquifer|basalt\s+mineralization|dedicated\s+storage|permanent\s+sequestration)\b/i.test(s)) {
          sawSeqPathway = true;
        }
        if (/\b(?:eor|enhanced\s+oil\s+recovery|co2\s+utilization|carbon\s+utilization|e-?fuel\s+feedstock|carbonate\s+utilization)\b/i.test(s)) {
          sawUtilPathway = true;
        }
        if (!detectedCcy) detectedCcy = detectCurrencyFromText(s);
        const pm = s.match(/\b((?:FY|CY)\s*20\d{2}|Q[1-4]\s*20\d{2}|20\d{2}\s*[-–]\s*20\d{2})\b/i);
        if (pm) periodLabel = pm[1]!.replace(/\s+/g, "");
      }
      if (!detectedCcy && cell.numFmt) {
        detectedCcy = detectCurrencyFromText(cell.numFmt);
      }
    }
    if (DAC_ANCHOR_RE.test(sheet.name)) {
      hasAnchor = true;
      sheetAnchored = true;
    }
    if (sheetAnchored || (DAC_SHEET_RE.test(sheet.name) && !UNRELATED_SHEET_RE.test(sheet.name))) {
      relevantSheets.add(sheet.name);
    }
  }
  if (relevantSheets.size === 0 && hasAnchor) {
    for (const s of wb.sheets) {
      if (!UNRELATED_SHEET_RE.test(s.name)) relevantSheets.add(s.name);
    }
  }

  const ccy = detectedCcy ?? "USD";
  const pathway: DacSequestrationPathway =
    sawSeqPathway && !sawUtilPathway
      ? "SEQUESTRATION"
      : sawUtilPathway && !sawSeqPathway
        ? "UTILIZATION"
        : sawSeqPathway
          ? "SEQUESTRATION"
          : "UNKNOWN";

  // Pass 2: Extract metrics, offtaker schedule & formula hygiene from relevant sheets
  for (const sheet of wb.sheets) {
    if (!relevantSheets.has(sheet.name)) continue;

    // Group cells by row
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

      // Formula error & stale check (RT193-10: include "_" for #GETTING_DATA!)
      const errVal =
        typeof cell.evaluatedValue === "string" && /^#[A-Z0-9/!?_]+$/.test(cell.evaluatedValue)
          ? cell.evaluatedValue
          : typeof cell.cachedValue === "string" && /^#[A-Z0-9/!?_]+$/.test(cell.cachedValue)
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

    // Detect CDR buyer/offtaker table header
    let buyerHdrRow = -1;
    let colBuyer = -1;
    let colRating = -1;
    let colVol = -1;
    let colPrice = -1;
    let colShare = -1;

    for (const r of sortedRows) {
      const cells = (rowsMap.get(r) ?? []).sort((a, b) => a.col - b.col);
      let cB = -1, cR = -1, cV = -1, cP = -1, cS = -1;
      for (const c of cells) {
        const cv = cellVal(c);
        if (typeof cv !== "string") continue;
        const t = cleanText(cv).toLowerCase();
        if (cB < 0 && /\b(?:offtaker|buyer|counterparty|customer|amc\s+member|corporate\s+buyer|purchaser)\b/.test(t) && !/\b(?:total|count|number|concentration|mix|share|walt)\b/.test(t)) {
          cB = c.col;
        } else if (cR < 0 && /\b(?:rating|credit\s+rating|s&p|moody|fitch)\b/.test(t)) {
          cR = c.col;
        } else if (cV < 0 && /\b(?:volume|contracted|tco2|tons?|tonnes?|ktco2|mtco2|tpy|allocation)\b/.test(t) && !/\b(?:price|cost|\$|€|£|share|%)\b/.test(t)) {
          cV = c.col;
        } else if (cP < 0 && /\b(?:price|rate|\/\s*t|per\s+ton|\$\/t)\b/.test(t)) {
          cP = c.col;
        } else if (cS < 0 && /\b(?:share|weight|%|pct|percent|mix)\b/.test(t)) {
          cS = c.col;
        }
      }
      // Require buyer column plus at least one distinct quantitative/rating column, AND reject 2-col KPI rows where col 2 is a numeric value!
      const distinctCols = new Set([cB, cR, cV, cP, cS].filter((x) => x >= 0));
      if (cB >= 0 && distinctCols.size >= 2) {
        const hasNumericDataInHdr = cells.some((c) => {
          const cv = cellVal(c);
          return typeof cv === "number" || (typeof cv === "string" && /^\$?\d[\d.,]*\s*(?:%|x|tco2|kt|mt|yrs?|mos?)?$/i.test(cleanText(cv)));
        });
        if (!hasNumericDataInHdr) {
          buyerHdrRow = r;
          colBuyer = cB;
          colRating = cR;
          colVol = cV;
          colPrice = cP;
          colShare = cS;
          break;
        }
      }
    }

    const buyerRowsSet = new Set<number>();
    const sheetOfftakers: DacOfftakerRow[] = [];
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
        const contractedTpy = rawVol !== undefined ? normalizeTonValue(rawVol, volHdrText, typeof vStr === "string" ? vStr : undefined) : undefined;
        const pricePerTon = getNum(pCell);
        const rawSh = getNum(sCell);
        const sStr = cellVal(sCell);
        const sharePct = rawSh !== undefined ? normalizePctValue(rawSh, sCell?.isPercentFmt ? "%" : sCell?.numFmt, typeof sStr === "string" ? sStr : undefined) : undefined;
        const rVal = cellVal(rCell);
        const { rating, isIg } = parseCreditRating(typeof rVal === "string" ? rVal : "");

        if (contractedTpy === undefined && sharePct === undefined && pricePerTon === undefined && !rating) {
          if (sheetOfftakers.length > 0) break;
          continue;
        }
        buyerRowsSet.add(r);
        const refs: DacCellRef[] = [];
        for (const rc of [bCell, rCell, vCell, pCell, sCell]) {
          if (rc) refs.push({ sheet: sheet.name, address: rc.address, label: bName });
        }
        sheetOfftakers.push({
          offtaker: bName,
          offtakerGroup: normalizeBuyerGroup(bName),
          creditRating: rating,
          isInvestmentGrade: isIg,
          contractedTpy,
          pricePerTon,
          sharePct,
          refs,
        });
      }
    }
    // RT193-13: Avoid double-counting duplicated buyer schedules across summary & detail tabs; keep the richest single schedule!
    if (sheetOfftakers.length > 0) {
      const richness = (rows: DacOfftakerRow[]) =>
        rows.reduce((acc, o) => acc + 2 + (o.creditRating ? 1 : 0) + (o.contractedTpy !== undefined ? 1 : 0) + (o.pricePerTon !== undefined ? 1 : 0), 0);
      if (offtakers.length === 0 || richness(sheetOfftakers) > richness(offtakers)) {
        offtakers.length = 0;
        offtakers.push(...sheetOfftakers);
      }
    }

    // Extract key-value KPI rows (RT193-13: advance index past valCell instead of `break` to capture side-by-side KPIs!)
    for (const r of sortedRows) {
      if (buyerRowsSet.has(r)) continue;
      const cells = (rowsMap.get(r) ?? []).sort((a, b) => a.col - b.col);
      for (let i = 0; i < cells.length; i++) {
        const labelCell = cells[i]!;
        const lv = cellVal(labelCell);
        if (typeof lv !== "string") continue;
        const label = cleanText(lv);
        const key = classifyMetricLabel(label);

        // Find first numeric/value cell to the right on the same row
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
            if (!cleanedEv || /^(?:usd|eur|gbp|tco2|ktco2|mtco2|gj\/t|kwh\/t|tco2\/yr|%|x|yrs?|mos?|\$\/t|\$\/tco2)$/i.test(cleanedEv)) {
              continue; // skip pure unit column between label and value!
            }
            const parsedN = parseFlexibleNumber(cleanedEv, 1);
            if (parsedN !== undefined) {
              valCell = cand;
              valIdx = j;
              numVal = parsedN;
              rawValStr = cleanedEv;
              break;
            }
            break; // hit another text label before any value
          }
        }

        if (!key) {
          // Track unmapped OpEx rows so CFADS reconciliation can warn transparently
          if (
            valCell &&
            numVal !== undefined &&
            numVal > 0 &&
            /\b(?:g&a|general\s*(?:&|and)\s*admin|insurance|property\s+tax|royalty|pore\s*space\s+lease|land\s+lease|water\s+cost|chemical|consumable|pipeline\s+tariff)\b/i.test(label)
          ) {
            unmappedOpexLabels.push(label);
          }
          continue;
        }
        if (!valCell || numVal === undefined) continue;

        // Check inline unit cell (adjacent text column between label and value)
        const unitCell = cells.find((c) => {
          const uv = cellVal(c);
          return c.col > labelCell.col && c.col < valCell!.col && typeof uv === "string" && cleanText(uv).length <= 24;
        });
        const unitVal = cellVal(unitCell);
        const unitContext = `${label} ${typeof unitVal === "string" ? unitVal : ""} ${rawValStr ?? ""}`;

        let finalVal = numVal;
        if (isPctMetricKey(key)) {
          finalVal = normalizePctValue(finalVal, valCell.isPercentFmt ? "%" : valCell.numFmt, rawValStr);
        } else if (isTonMetricKey(key)) {
          finalVal = normalizeTonValue(finalVal, unitContext, rawValStr);
        } else if (!isUnitMetricKey(key)) {
          // Money metric: apply row-level or sheet-level scale if raw value wasn't already scaled by suffix
          const rowScale = detectScaleFromHeader(unitContext);
          const hasInlineSuffix = Boolean(valCell.inlineSuffixScaled || (rawValStr && /(?:\d)\s*(?:mm|mn|[kmbt])\b/i.test(rawValStr)));
          if (!hasInlineSuffix) {
            const effScale = rowScale > 1 ? rowScale : sheetScale;
            finalVal = finalVal * effScale;
          }
        } else if (key === "electricEnergyKwhPerT" && /\bmwh\s*\/\s*t/i.test(unitContext)) {
          finalVal = finalVal * 1_000;
        } else if (key === "thermalEnergyGjPerT" && /\bmwh\s*\/\s*t/i.test(unitContext)) {
          finalVal = finalVal * 3.6;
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
    pathway,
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

function parsePdfDac(pdf: PdfExtractionResult, opts?: DacAuditOptions): ParsedDacSource {
  const metrics: Partial<Record<MetricKey, ExtractedMetric>> = {};
  const offtakers: DacOfftakerRow[] = [];
  const warnings: string[] = [];

  let hasAnchor = false;
  let negatedAnchor = false;
  let sawSeqPathway = false;
  let sawUtilPathway = false;
  let detectedCcy: string | undefined = opts?.currency?.toUpperCase();
  let periodLabel = "FY2026";

  for (const tbl of pdf.tables) {
    const hdrText = `${tbl.title ?? ""} ${tbl.bannerText ?? ""} ${tbl.headers.join(" ")} ${tbl.rows.map((r) => `${r.label} ${r.cells.map((c) => c.rawText).join(" ")}`).join(" ")}`;
    if (DAC_ANCHOR_RE.test(hdrText)) hasAnchor = true;
    if (NEGATED_DAC_RE.test(hdrText)) negatedAnchor = true;
    if (/\b(?:class\s*vi|geological\s+sequestration|saline\s+aquifer|basalt\s+mineralization)\b/i.test(hdrText)) {
      sawSeqPathway = true;
    }
    if (/\b(?:eor|enhanced\s+oil\s+recovery|co2\s+utilization|carbon\s+utilization)\b/i.test(hdrText)) {
      sawUtilPathway = true;
    }
    if (!detectedCcy) detectedCcy = detectCurrencyFromText(hdrText);
    const pm = hdrText.match(/\b((?:FY|CY)\s*20\d{2}|Q[1-4]\s*20\d{2})\b/i);
    if (pm) periodLabel = pm[1]!.replace(/\s+/g, "");

    const tblScale = Math.max(1, Number(tbl.bannerScale || 1n), detectScaleFromHeader(`${tbl.title ?? ""} ${tbl.bannerText ?? ""}`));

    // Detect buyer/offtaker table from table headers (0-based row.cells[fallbackIdx]!)
    let colRating = -1, colVol = -1, colPrice = -1, colShare = -1;
    let isBuyerTable = /\b(?:offtaker|buyer|counterparty|amc|purchaser)\b/i.test(tbl.title ?? "");
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const t = cleanText(tbl.headers[hi] ?? "").toLowerCase();
      if (/\b(?:offtaker|buyer|counterparty|customer|purchaser|amc\s+member)\b/.test(t) && !/\b(?:concentration|mix|share|walt)\b/.test(t)) {
        isBuyerTable = true;
      } else if (colRating < 0 && /\b(?:rating|credit\s+rating)\b/.test(t)) {
        colRating = hi;
      } else if (colVol < 0 && /\b(?:volume|contracted|tco2|tons?|tonnes?|ktco2|mtco2|tpy)\b/.test(t) && !/\b(?:price|\$|€|£|share|%)\b/.test(t)) {
        colVol = hi;
      } else if (colPrice < 0 && /\b(?:price|rate|\/\s*t|per\s+ton)\b/.test(t)) {
        colPrice = hi;
      } else if (colShare < 0 && /\b(?:share|weight|%|pct|mix)\b/.test(t)) {
        colShare = hi;
      }
    }

    if (isBuyerTable && (colVol >= 0 || colPrice >= 0 || colShare >= 0 || colRating >= 0)) {
      const volHdrText = colVol >= 0 ? (tbl.headers[colVol] ?? "") : "";
      const hasLeadingLabelHeader =
        tbl.headers.length > 0 &&
        /\b(?:offtaker|buyer|counterparty|customer|purchaser|amc\s+member)\b/i.test(tbl.headers[0] ?? "");
      for (let ri = 0; ri < tbl.rows.length; ri++) {
        const row = tbl.rows[ri]!;
        const bText = cleanText(row.label ?? "");
        if (!bText || isSummaryRowLabel(bText) || row.isTotal || row.isSubtotal) continue;
        // RT193-11: Match by colHeader first, then data-column 0-based offset (hdrIdx - 1 when header[0] is the label column)!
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
        const contractedTpy = rawVol !== undefined ? normalizeTonValue(rawVol, volHdrText, vText) : undefined;
        const pricePerTon = parseFlexibleNumber(pText, 1);
        const rawSh = parseFlexibleNumber(sText, 1);
        const sharePct = rawSh !== undefined ? normalizePctValue(rawSh, undefined, sText) : undefined;
        const { rating, isIg } = parseCreditRating(rText);
        if (contractedTpy === undefined && sharePct === undefined && pricePerTon === undefined && !rating) continue;
        offtakers.push({
          offtaker: bText,
          offtakerGroup: normalizeBuyerGroup(bText),
          creditRating: rating,
          isInvestmentGrade: isIg,
          contractedTpy,
          pricePerTon,
          sharePct,
          refs: [{ sheet: `PDF p.${tbl.page}`, address: `R${ri + 1}`, label: bText }],
        });
      }
      continue;
    }

    // KPI rows in PDF table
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
        } else if (isTonMetricKey(key)) {
          finalVal = normalizeTonValue(
            cell.parsed.scaleMultiplier > 1n ? Number(cell.parsed.displayedValueMicro) / 1_000_000 : finalVal,
            `${label} ${tbl.title ?? ""}`,
            cellText,
          );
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
    if (DAC_ANCHOR_RE.test(ctxText)) hasAnchor = true;
    if (NEGATED_DAC_RE.test(ctxText)) negatedAnchor = true;
    const key = classifyMetricLabel(nc.label);
    if (!key || metrics[key]) continue;
    let finalVal = Number(nc.parsed.valueMicro) / 1_000_000;
    if (isPctMetricKey(key)) {
      finalVal = normalizePctValue(finalVal, undefined, nc.parsed.raw);
    } else if (isTonMetricKey(key)) {
      finalVal = normalizeTonValue(finalVal, nc.label, nc.parsed.raw);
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

  const ccy = detectedCcy ?? "USD";
  const pathway: DacSequestrationPathway =
    sawSeqPathway && !sawUtilPathway
      ? "SEQUESTRATION"
      : sawUtilPathway && !sawSeqPathway
        ? "UTILIZATION"
        : sawSeqPathway
          ? "SEQUESTRATION"
          : "UNKNOWN";

  return {
    hasAnchor,
    negatedAnchor,
    pathway,
    currency: ccy,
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

export function auditDacCarbonRemoval(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts?: DacAuditOptions,
): DacAuditReport {
  const isPdf = !isWorkbook(source);
  const parsed = isPdf ? parsePdfDac(source, opts) : parseWorkbookDac(source, opts);
  const ccy = parsed.currency;
  const isUsd = ccy === "USD";
  const m = parsed.metrics;
  const checks: DacCheck[] = [];
  const warnings = [...parsed.warnings];

  const minUtilPct = opts?.minUtilizationPct ?? 85.0;
  const failUtilPct = Math.min(70.0, Math.max(0, minUtilPct - 15.0));
  const maxParasiticPct = opts?.maxParasiticPct ?? 25.0;
  const failParasiticPct = Math.max(40.0, maxParasiticPct + 15.0);
  const maxCapexPerTpy = opts?.maxCapexPerTpy ?? 2500.0;
  const failCapexPerTpy = Math.max(4500.0, maxCapexPerTpy * 1.8);
  const maxLtcPct = opts?.maxLeverageLtcPct ?? 65.0;
  const failLtcPct = Math.max(80.0, maxLtcPct + 15.0);
  const minDscr = opts?.minDscr ?? 1.4;
  const failDscr = Math.min(1.15, Math.max(0.5, minDscr - 0.25));
  const minLlcr = opts?.minLlcr ?? 1.55;
  const failLlcr = Math.min(1.25, Math.max(0.5, minLlcr - 0.3));
  const minDsraMos = opts?.minDsraMonths ?? 6.0;
  const failDsraMos = Math.min(3.0, Math.max(0, minDsraMos - 3.0));
  const minWaltYrs = opts?.minOfftakeWaltYrs ?? 8.0;
  const failWaltYrs = Math.min(5.0, Math.max(0, minWaltYrs - 3.0));
  const minContractedPct = opts?.minContractedOfftakePct ?? 70.0;
  const failContractedPct = Math.min(50.0, Math.max(0, minContractedPct - 20.0));
  const minIgPct = opts?.minIgOfftakerPct ?? 70.0;
  const failIgPct = Math.min(45.0, Math.max(0, minIgPct - 25.0));
  const maxConcPct = opts?.maxOfftakerConcPct ?? 55.0;
  const failConcPct = Math.max(75.0, maxConcPct + 20.0);
  const baseMat = opts?.materialityAbs !== undefined ? Math.max(0, opts.materialityAbs) : 10_000;
  const moneyTol = (refVal: number): number => (baseMat === 0 ? 1e-6 : Math.max(baseMat, Math.abs(refVal) * 0.005));

  // Strict domain anchoring & negated-anchor guard
  const metricCount = Object.keys(m).length;
  if (!parsed.hasAnchor || (parsed.negatedAnchor && metricCount < 3)) {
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
      metrics: { pathway: parsed.pathway, dacScore: 0, dacGrade: "F" },
      offtakers: [],
      checks: [],
      warnings: [
        parsed.negatedAnchor
          ? "Negated DAC / §45Q / carbon-removal scope statement detected with insufficient DAC project-finance metrics."
          : "No Direct-Air-Capture (DAC), CDR, Class VI sequestration, or IRA §45Q domain anchors detected.",
      ],
      summary: "INCOMPLETE — Document is not anchored to a Direct-Air-Capture (DAC) / CDR project-finance model.",
    };
  }

  // DAC-ERR: Fail-closed scoped formula & stale cache hygiene gate
  if (parsed.formulaErrors.length > 0 || parsed.staleFormulaCells.length > 0) {
    const errRefs = parsed.formulaErrors.slice(0, 6).map((e) => ({ sheet: e.sheet, address: e.address, label: e.code }));
    const staleRefs = parsed.staleFormulaCells.slice(0, 6).map((e) => ({ sheet: e.sheet, address: e.address, label: "STALE" }));
    checks.push({
      id: "DAC-ERR",
      category: "Formula & Integrity Gate",
      title: "DAC Workbook Formula Error & Stale Cache Gate",
      status: parsed.formulaErrors.length > 0 ? "FAIL" : "WATCH",
      expected: "0 formula errors & 0 stale cached formulas",
      actual: `${parsed.formulaErrors.length} error(s), ${parsed.staleFormulaCells.length} stale`,
      detail:
        parsed.formulaErrors.length > 0
          ? `Found ${parsed.formulaErrors.length} formula error(s) in DAC-relevant sheets: ${parsed.formulaErrors.slice(0, 4).map((e) => `${e.sheet}!${e.address} (${e.code})`).join(", ")}.`
          : `Found ${parsed.staleFormulaCells.length} stale cached formula cell(s) in DAC-relevant sheets.`,
      refs: [...errRefs, ...staleRefs].slice(0, 6),
    });
  }

  // DAC-NEG: Physical / statutory non-negativity & sanity bounds gate (RT193-10: comprehensive non-negative set + transferDiscountPct <= 100!)
  const negViolations: Array<{ label: string; value: number; ref: DacCellRef }> = [];
  const mustBeNonNeg: MetricKey[] = [
    "nameplateCapacityTpy",
    "utilizationPct",
    "grossCapturedTpy",
    "parasiticEmissionsTpy",
    "parasiticSharePct",
    "netRemovedTpy",
    "thermalEnergyGjPerT",
    "electricEnergyKwhPerT",
    "totalEnergyGjPerT",
    "waterIntensityTPerT",
    "sorbentLifetimeYrs",
    "lcocPerTon",
    "claimed45qCreditPerTon",
    "creditWindowYrs",
    "epcCapturePlantCapex",
    "classViWellCapex",
    "totalProjectCapex",
    "unitCapexPerTpy",
    "blendedCdrPricePerTon",
    "annualCdrOfftakeRevenue",
    "annual45qRevenue",
    "transferDiscountPct",
    "net45qProceeds",
    "totalAnnualRevenue",
    "annualEnergyExpense",
    "annualSorbentAndOmExpense",
    "annualMrvAndStorageExpense",
    "totalAnnualOpex",
    "seniorProjectDebt",
    "doeDacHubGrant",
    "sponsorEquity",
    "totalFundingSources",
    "leverageLtcPct",
    "annualDebtService",
    "llcr",
    "dsraBalance",
    "dsraMonths",
    "offtakeWaltYrs",
    "debtTenorYrs",
    "classViInjectionCapacityTpy",
    "permanenceYrs",
    "contractedOfftakePct",
  ];
  for (const k of mustBeNonNeg) {
    const ext = m[k];
    if (ext && ext.value < 0) negViolations.push({ label: ext.label, value: ext.value, ref: ext.ref });
  }
  if (m.transferDiscountPct && m.transferDiscountPct.value > 100) {
    negViolations.push({ label: m.transferDiscountPct.label, value: m.transferDiscountPct.value, ref: m.transferDiscountPct.ref });
  }
  if (negViolations.length > 0) {
    checks.push({
      id: "DAC-NEG",
      category: "Formula & Integrity Gate",
      title: "Physical & Financial Non-Negativity Gate",
      status: "FAIL",
      expected: "All physical capture, energy, CapEx, debt & reserve metrics >= 0",
      actual: `${negViolations.length} negative metric(s)`,
      detail: `Impossible negative values detected: ${negViolations.slice(0, 4).map((v) => `${v.label} = ${v.value}`).join("; ")}.`,
      refs: negViolations.slice(0, 6).map((v) => v.ref),
    });
  }

  // Derived quantities
  const nameplate = m.nameplateCapacityTpy?.value;
  const grossCap = m.grossCapturedTpy?.value;
  const effUtil =
    m.utilizationPct?.value ??
    (nameplate !== undefined && nameplate > 0 && grossCap !== undefined ? (grossCap / nameplate) * 100 : undefined);
  const parasiticTpy =
    m.parasiticEmissionsTpy?.value ??
    (grossCap !== undefined && m.parasiticSharePct?.value !== undefined ? (grossCap * m.parasiticSharePct.value) / 100 : undefined);
  const effParasiticPct =
    m.parasiticSharePct?.value ??
    (grossCap !== undefined && grossCap > 0 && parasiticTpy !== undefined ? (parasiticTpy / grossCap) * 100 : undefined);
  const effNetRemoved =
    m.netRemovedTpy?.value ??
    (grossCap !== undefined && parasiticTpy !== undefined ? grossCap - parasiticTpy : undefined);

  // DAC-01A: Nameplate Capture, Utilization, Gross vs Parasitic Emissions & Net CO2 Removal Tie
  if (nameplate !== undefined || grossCap !== undefined || m.netRemovedTpy !== undefined) {
    const refs: DacCellRef[] = [
      m.nameplateCapacityTpy?.ref,
      m.utilizationPct?.ref,
      m.grossCapturedTpy?.ref,
      m.parasiticEmissionsTpy?.ref,
      m.parasiticSharePct?.ref,
      m.netRemovedTpy?.ref,
    ].filter((x): x is DacCellRef => Boolean(x));

    const issues: string[] = [];
    let status: DacCheckStatus = "PASS";

    if (nameplate !== undefined && nameplate <= 0) {
      status = "FAIL";
      issues.push("Nameplate capture capacity must be > 0 tCO2/yr");
    }
    if (nameplate !== undefined && effUtil !== undefined && grossCap !== undefined) {
      const expGross = (nameplate * effUtil) / 100;
      const tonTol = baseMat === 0 ? 1e-4 : Math.max(250, Math.abs(expGross) * 0.015);
      if (Math.abs(grossCap - expGross) > tonTol) {
        status = "FAIL";
        issues.push(`Gross capture (${fmtTons(grossCap)}) ≠ Nameplate × Utilization (${fmtTons(expGross)})`);
      }
    }
    if (effUtil !== undefined) {
      if (effUtil > 100.5 || effUtil < failUtilPct) {
        status = "FAIL";
        issues.push(`Utilization ${fmtPct(effUtil, 1)} breaches physical/bankable floor (${failUtilPct.toFixed(0)}%–100%)`);
      } else if (effUtil < minUtilPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Utilization ${fmtPct(effUtil, 1)} below institutional target ${fmtPct(minUtilPct, 1)}`);
      }
    }
    if (grossCap !== undefined && m.netRemovedTpy !== undefined) {
      if (m.netRemovedTpy.value > grossCap + 1e-6) {
        status = "FAIL";
        issues.push(`Physical impossibility: Net CO2 removed (${fmtTons(m.netRemovedTpy.value)}) exceeds Gross CO2 captured (${fmtTons(grossCap)})`);
      } else if (parasiticTpy !== undefined) {
        const expNet = grossCap - parasiticTpy;
        const tonTol = baseMat === 0 ? 1e-4 : Math.max(250, Math.abs(expNet) * 0.015);
        if (Math.abs(m.netRemovedTpy.value - expNet) > tonTol) {
          status = "FAIL";
          issues.push(`Net removal (${fmtTons(m.netRemovedTpy.value)}) ≠ Gross (${fmtTons(grossCap)}) − Parasitic (${fmtTons(parasiticTpy)}) = ${fmtTons(expNet)}`);
        }
      }
    }
    if (effParasiticPct !== undefined) {
      if (effParasiticPct > failParasiticPct) {
        status = "FAIL";
        issues.push(`Parasitic energy emissions (${fmtPct(effParasiticPct, 1)}) exceed hard limit ${fmtPct(failParasiticPct, 1)} (high-carbon energy destroys net removal)`);
      } else if (effParasiticPct > maxParasiticPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Parasitic energy emissions (${fmtPct(effParasiticPct, 1)}) exceed clean-energy benchmark ${fmtPct(maxParasiticPct, 1)}`);
      }
    }

    checks.push({
      id: "DAC-01A",
      category: "Capture Mass-Balance, Parasitic Emissions & Energy Intensity",
      title: "Gross Capture, Parasitic Energy Emissions & Net CO2 Removal Mass-Balance",
      status,
      expected: `Util >= ${fmtPct(minUtilPct, 1)}, Net = Gross − Parasitic, Parasitic <= ${fmtPct(maxParasiticPct, 1)}`,
      actual: `Gross ${fmtTons(grossCap)} · Net ${fmtTons(effNetRemoved)} · Parasitic ${fmtPct(effParasiticPct, 1)}`,
      detail:
        issues.length === 0
          ? `DAC mass-balance ties cleanly: Nameplate ${fmtTons(nameplate)} × ${fmtPct(effUtil, 1)} = ${fmtTons(grossCap)} gross, less ${fmtPct(effParasiticPct, 1)} parasitic emissions = ${fmtTons(effNetRemoved)} net durable CDR.`
          : issues.join("; "),
      refs,
    });
  }

  // DAC-01B: Specific Thermal & Electric Energy Intensity (GJ/tCO2, kWh/tCO2) & LCOC ($/tCO2)
  const thermGj = m.thermalEnergyGjPerT?.value;
  const elecKwh = m.electricEnergyKwhPerT?.value;
  const computedTotalGj =
    thermGj !== undefined && elecKwh !== undefined ? thermGj + elecKwh * 0.0036 : undefined;
  const effTotalGj = m.totalEnergyGjPerT?.value ?? computedTotalGj;
  if (thermGj !== undefined || elecKwh !== undefined || m.totalEnergyGjPerT !== undefined || m.lcocPerTon !== undefined) {
    const refs = [
      m.thermalEnergyGjPerT?.ref,
      m.electricEnergyKwhPerT?.ref,
      m.totalEnergyGjPerT?.ref,
      m.lcocPerTon?.ref,
    ].filter((x): x is DacCellRef => Boolean(x));

    const issues: string[] = [];
    let status: DacCheckStatus = "PASS";

    if (thermGj !== undefined) {
      if (thermGj > 14.0 || thermGj < 1.0) {
        status = "FAIL";
        issues.push(`Thermal intensity ${thermGj.toFixed(2)} GJ/tCO2 outside physical DAC envelope (1.0–14.0 GJ/t)`);
      } else if (thermGj > 9.0) {
        status = "WATCH";
        issues.push(`Elevated thermal intensity (${thermGj.toFixed(2)} GJ/tCO2 > 9.0 GJ/t benchmark)`);
      }
    }
    if (elecKwh !== undefined) {
      if (elecKwh > 2000 || elecKwh < 100) {
        status = "FAIL";
        issues.push(`Electric intensity ${elecKwh.toFixed(0)} kWh/tCO2 outside physical DAC envelope (100–2,000 kWh/t)`);
      } else if (elecKwh > 1200) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Elevated electric intensity (${elecKwh.toFixed(0)} kWh/tCO2 > 1,200 kWh/t benchmark)`);
      }
    }
    if (computedTotalGj !== undefined && m.totalEnergyGjPerT !== undefined) {
      if (Math.abs(m.totalEnergyGjPerT.value - computedTotalGj) > 0.35) {
        status = "FAIL";
        issues.push(`Reported Total Energy (${m.totalEnergyGjPerT.value.toFixed(2)} GJ/t) ≠ Thermal + Electric×0.0036 (${computedTotalGj.toFixed(2)} GJ/t)`);
      }
    }
    if (m.lcocPerTon !== undefined && isUsd) {
      if (m.lcocPerTon.value > 1200) {
        status = "FAIL";
        issues.push(`LCOC ${ccySymbol(ccy)}${m.lcocPerTon.value.toFixed(0)}/tCO2 exceeds $1,200/t commercial viability ceiling`);
      } else if (m.lcocPerTon.value > 800 || m.lcocPerTon.value < 100) {
        if (status === "PASS") status = "WATCH";
        issues.push(`LCOC ${ccySymbol(ccy)}${m.lcocPerTon.value.toFixed(0)}/tCO2 outside institutional $100–$800/t DAC benchmark`);
      }
    }

    checks.push({
      id: "DAC-01B",
      category: "Capture Mass-Balance, Parasitic Emissions & Energy Intensity",
      title: "Specific Thermal/Electric Energy Intensity & LCOC Benchmark",
      status,
      expected: "Thermal <= 9.0 GJ/t · Electric <= 1,200 kWh/t · LCOC $100–$800/t",
      actual: `Thermal ${thermGj !== undefined ? `${thermGj.toFixed(2)} GJ/t` : "—"} · Elec ${elecKwh !== undefined ? `${elecKwh.toFixed(0)} kWh/t` : "—"} · LCOC ${m.lcocPerTon !== undefined ? `${ccySymbol(ccy)}${m.lcocPerTon.value.toFixed(0)}/t` : "—"}`,
      detail:
        issues.length === 0
          ? `Specific energy intensity (${effTotalGj !== undefined ? `${effTotalGj.toFixed(2)} GJ/tCO2 total` : "within bounds"}) and LCOC are consistent with commercial DAC thermodynamics.`
          : issues.join("; "),
      refs,
    });
  }

  // DAC-01C: Biorefinery/DAC EPC + Class VI Well CapEx Sum & Unit Capital Intensity ($/tCO2-yr)
  const epcCapex = m.epcCapturePlantCapex?.value;
  const wellCapex = m.classViWellCapex?.value;
  const computedCapex = epcCapex !== undefined && wellCapex !== undefined ? epcCapex + wellCapex : undefined;
  const effTotalCapex = m.totalProjectCapex?.value ?? computedCapex;
  const computedUnitCapex =
    effTotalCapex !== undefined && nameplate !== undefined && nameplate > 0 ? effTotalCapex / nameplate : undefined;
  const effUnitCapex = m.unitCapexPerTpy?.value ?? computedUnitCapex;

  if (effTotalCapex !== undefined || effUnitCapex !== undefined) {
    const refs = [
      m.epcCapturePlantCapex?.ref,
      m.classViWellCapex?.ref,
      m.totalProjectCapex?.ref,
      m.unitCapexPerTpy?.ref,
      m.nameplateCapacityTpy?.ref,
    ].filter((x): x is DacCellRef => Boolean(x));

    const issues: string[] = [];
    let status: DacCheckStatus = "PASS";

    if (computedCapex !== undefined && m.totalProjectCapex !== undefined) {
      if (Math.abs(m.totalProjectCapex.value - computedCapex) > moneyTol(computedCapex)) {
        status = "FAIL";
        issues.push(`Total Project CapEx (${fmtMoney(m.totalProjectCapex.value, ccy)}) ≠ DAC EPC + Class VI Well CapEx (${fmtMoney(computedCapex, ccy)})`);
      }
    }
    if (computedUnitCapex !== undefined && m.unitCapexPerTpy !== undefined) {
      const unitTol = baseMat === 0 ? 1e-4 : Math.max(15, Math.abs(computedUnitCapex) * 0.015);
      if (Math.abs(m.unitCapexPerTpy.value - computedUnitCapex) > unitTol) {
        status = "FAIL";
        issues.push(`Reported Unit CapEx (${ccySymbol(ccy)}${m.unitCapexPerTpy.value.toFixed(0)}/t-yr) ≠ Total CapEx / Nameplate (${ccySymbol(ccy)}${computedUnitCapex.toFixed(0)}/t-yr)`);
      }
    }
    const enforceUnitCapexBound = isUsd || opts?.maxCapexPerTpy !== undefined || ccy === "EUR" || ccy === "GBP";
    if (effUnitCapex !== undefined && enforceUnitCapexBound) {
      if (effUnitCapex > failCapexPerTpy) {
        status = "FAIL";
        issues.push(`Unit CapEx ${ccySymbol(ccy)}${effUnitCapex.toFixed(0)}/tCO2-yr exceeds hard ceiling ${ccySymbol(ccy)}${failCapexPerTpy.toFixed(0)}/t-yr`);
      } else if (effUnitCapex > maxCapexPerTpy) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Unit CapEx ${ccySymbol(ccy)}${effUnitCapex.toFixed(0)}/tCO2-yr above institutional benchmark ${ccySymbol(ccy)}${maxCapexPerTpy.toFixed(0)}/t-yr`);
      }
    }

    checks.push({
      id: "DAC-01C",
      category: "Capture Mass-Balance, Parasitic Emissions & Energy Intensity",
      title: "DAC EPC + Class VI CapEx Tie & Unit Capital Intensity ($/tCO2-yr)",
      status,
      expected: enforceUnitCapexBound
        ? `Total = EPC + Class VI · Unit CapEx <= ${ccySymbol(ccy)}${maxCapexPerTpy.toFixed(0)}/tCO2-yr`
        : "Total = EPC + Class VI · Unit CapEx = Total / Nameplate",
      actual: `Total ${fmtMoney(effTotalCapex, ccy)} · Unit ${effUnitCapex !== undefined ? `${ccySymbol(ccy)}${effUnitCapex.toFixed(0)}/t-yr` : "—"}`,
      detail:
        issues.length === 0
          ? `DAC capital budget (${fmtMoney(effTotalCapex, ccy)} total, ${effUnitCapex !== undefined ? `${ccySymbol(ccy)}${effUnitCapex.toFixed(0)}/tCO2-yr` : "—"}) reconciles cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // DAC-02A: Statutory 26 U.S.C. §45Q DAC Tax-Credit Rate, Eligibility Floor (>= 1,000 tCO2/yr) & Annual Credit Tie
  const statutory45qBase =
    parsed.pathway === "UTILIZATION" ? 130.0 : 180.0;
  // Post-2026 CPI-indexed statutory ceiling allows inflation escalation above base ($180 -> up to $220 seq, $130 -> up to $160 util) strictly in USD
  const statutory45qMaxPerTon = isUsd ? statutory45qBase : undefined;
  const statutory45qHardCap = isUsd ? (parsed.pathway === "UTILIZATION" ? 160.0 : 220.0) : undefined;
  const claimed45q = m.claimed45qCreditPerTon?.value;
  if (claimed45q !== undefined || m.annual45qRevenue !== undefined || m.creditWindowYrs !== undefined) {
    const refs = [
      m.claimed45qCreditPerTon?.ref,
      m.annual45qRevenue?.ref,
      m.creditWindowYrs?.ref,
      m.grossCapturedTpy?.ref,
      m.netRemovedTpy?.ref,
    ].filter((x): x is DacCellRef => Boolean(x));

    const issues: string[] = [];
    let status: DacCheckStatus = "PASS";

    // Statutory 26 U.S.C. §45Q(d)(2)(A): DAC facility must capture >= 1,000 metric tons/yr!
    const eligibilityTons = grossCap ?? nameplate ?? effNetRemoved;
    if (eligibilityTons !== undefined && eligibilityTons < 1000) {
      status = "FAIL";
      issues.push(`Capture volume (${fmtTons(eligibilityTons)}) falls below statutory 26 U.S.C. §45Q(d)(2)(A) 1,000 tCO2/yr DAC eligibility minimum`);
    }

    if (claimed45q !== undefined && statutory45qHardCap !== undefined && statutory45qMaxPerTon !== undefined) {
      if (claimed45q > statutory45qHardCap + 0.01) {
        status = "FAIL";
        issues.push(`Claimed §45Q rate ($${claimed45q.toFixed(2)}/t) exceeds statutory ${parsed.pathway === "UTILIZATION" ? "utilization ($130 base / $160 CPI cap)" : "Class VI sequestration ($180 base / $220 CPI cap)"} ceiling`);
      } else if (claimed45q > statutory45qMaxPerTon + 0.01) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Claimed §45Q rate ($${claimed45q.toFixed(2)}/t) exceeds $${statutory45qMaxPerTon.toFixed(0)}/t base rate — confirm post-2026 IRS CPI inflation factor`);
      } else if (parsed.pathway === "UNKNOWN" && claimed45q > 130.01) {
        // RT193-20: Warn when claiming >$130/t utilization tier without explicit Class VI sequestration pathway disclosure!
        if (status === "PASS") status = "WATCH";
        issues.push(`Claimed §45Q rate ($${claimed45q.toFixed(2)}/t > $130/t utilization rate) without explicit Class VI dedicated geological sequestration disclosure`);
      }
    }

    if (claimed45q !== undefined && m.annual45qRevenue !== undefined && (grossCap !== undefined || effNetRemoved !== undefined)) {
      const expOnGross = grossCap !== undefined ? grossCap * claimed45q : undefined;
      const expOnNet = effNetRemoved !== undefined ? effNetRemoved * claimed45q : undefined;
      const matchGross = expOnGross !== undefined && Math.abs(m.annual45qRevenue.value - expOnGross) <= moneyTol(expOnGross);
      const matchNet = expOnNet !== undefined && Math.abs(m.annual45qRevenue.value - expOnNet) <= moneyTol(expOnNet);
      if (!matchGross && !matchNet) {
        status = "FAIL";
        const expRef = expOnGross ?? expOnNet ?? 0;
        issues.push(`Annual §45Q revenue (${fmtMoney(m.annual45qRevenue.value, ccy)}) ≠ Capture Tons × $${claimed45q.toFixed(2)}/t (${fmtMoney(expRef, ccy)})`);
      }
    }

    if (m.creditWindowYrs !== undefined) {
      if (m.creditWindowYrs.value > 12.01) {
        status = "FAIL";
        issues.push(`Modeled §45Q credit window (${m.creditWindowYrs.value.toFixed(1)} yrs) exceeds statutory 12-year maximum`);
      } else if (m.debtTenorYrs !== undefined && m.debtTenorYrs.value > m.creditWindowYrs.value + 0.5) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Debt tenor (${m.debtTenorYrs.value.toFixed(1)} yrs) exceeds §45Q credit window (${m.creditWindowYrs.value.toFixed(1)} yrs) — post-45Q refinancing cliff`);
      }
    }

    checks.push({
      id: "DAC-02A",
      category: "IRA §45Q Tax Credit, CDR Revenue Stack, CFADS & Capital Stack",
      title: "Statutory 26 U.S.C. §45Q DAC Tax-Credit Ceiling, Eligibility & Annual Tie",
      status,
      expected: isUsd
        ? `<= $${statutory45qBase.toFixed(0)}/tCO2 (${parsed.pathway === "UTILIZATION" ? "Utilization" : "Class VI Seq"}) · >= 1,000 t/yr · <= 12 yrs`
        : "Consistent §45Q / tax-credit volume × rate tie & <= 12 yrs",
      actual: `${claimed45q !== undefined ? `${ccySymbol(ccy)}${claimed45q.toFixed(2)}/t` : "—"} · Annual ${fmtMoney(m.annual45qRevenue?.value, ccy)}`,
      detail:
        issues.length === 0
          ? `Statutory §45Q credit (${claimed45q !== undefined ? `${ccySymbol(ccy)}${claimed45q.toFixed(2)}/tCO2` : "—"}, annual ${fmtMoney(m.annual45qRevenue?.value, ccy)}) satisfies 26 U.S.C. §45Q DAC rate, 1,000 t/yr floor, and 12-yr window.`
          : issues.join("; "),
      refs,
    });
  }

  // DAC-02B: Total Revenue Stack (CDR Offtake + §45Q/Net Transfer Proceeds + Ancillary), OpEx & CFADS Bridge
  const transferDisc = m.transferDiscountPct?.value ?? 0;
  const eff45qProceeds =
    m.net45qProceeds?.value ??
    (m.annual45qRevenue !== undefined ? m.annual45qRevenue.value * (1 - transferDisc / 100) : undefined);
  const cdrRev = m.annualCdrOfftakeRevenue?.value;
  const ancRev = m.ancillaryRevenue?.value ?? 0;
  const computedRevFromParts =
    cdrRev !== undefined || eff45qProceeds !== undefined
      ? (cdrRev ?? 0) + (eff45qProceeds ?? 0) + ancRev
      : undefined;
  const effRev = m.totalAnnualRevenue?.value ?? computedRevFromParts;

  const opexParts = [
    m.annualEnergyExpense?.value,
    m.annualSorbentAndOmExpense?.value,
    m.annualMrvAndStorageExpense?.value,
  ].filter((x): x is number => x !== undefined);
  const computedOpexSum = opexParts.length > 0 ? opexParts.reduce((a, b) => a + b, 0) : undefined;
  const effOpex = m.totalAnnualOpex?.value ?? computedOpexSum;

  if (effRev !== undefined || m.projectCfads !== undefined || effOpex !== undefined) {
    const refs = [
      m.blendedCdrPricePerTon?.ref,
      m.annualCdrOfftakeRevenue?.ref,
      m.annual45qRevenue?.ref,
      m.net45qProceeds?.ref,
      m.totalAnnualRevenue?.ref,
      m.annualEnergyExpense?.ref,
      m.annualSorbentAndOmExpense?.ref,
      m.annualMrvAndStorageExpense?.ref,
      m.totalAnnualOpex?.ref,
      m.projectCfads?.ref,
    ].filter((x): x is DacCellRef => Boolean(x));

    const issues: string[] = [];
    let status: DacCheckStatus = "PASS";

    // Check CDR price × net removed tons vs CDR offtake revenue
    if (m.blendedCdrPricePerTon !== undefined && cdrRev !== undefined && effNetRemoved !== undefined) {
      const expCdrRev = effNetRemoved * m.blendedCdrPricePerTon.value;
      const expCdrGross = grossCap !== undefined ? grossCap * m.blendedCdrPricePerTon.value : undefined;
      const matchNet = Math.abs(cdrRev - expCdrRev) <= moneyTol(expCdrRev);
      const matchGross = expCdrGross !== undefined && Math.abs(cdrRev - expCdrGross) <= moneyTol(expCdrGross);
      if (!matchNet && !matchGross) {
        status = "FAIL";
        issues.push(`CDR Offtake Revenue (${fmtMoney(cdrRev, ccy)}) ≠ Net Tons × Blended Price (${fmtMoney(expCdrRev, ccy)})`);
      }
    }

    // Check Net §45Q Proceeds vs Gross §45Q × (1 - transfer discount)
    if (m.net45qProceeds !== undefined && m.annual45qRevenue !== undefined && m.transferDiscountPct !== undefined) {
      const expNet45q = m.annual45qRevenue.value * (1 - transferDisc / 100);
      if (Math.abs(m.net45qProceeds.value - expNet45q) > moneyTol(expNet45q)) {
        status = "FAIL";
        issues.push(`Net §45Q Proceeds (${fmtMoney(m.net45qProceeds.value, ccy)}) ≠ Gross §45Q × (1 − ${fmtPct(transferDisc, 1)}) = ${fmtMoney(expNet45q, ccy)}`);
      }
    }

    // RT193-09: Check Total Revenue tie whenever totalAnnualRevenue + (cdrRev or eff45qProceeds) exist (even if gross annual45qRevenue is omitted!)
    if (m.totalAnnualRevenue !== undefined && (cdrRev !== undefined || eff45qProceeds !== undefined)) {
      const sumNet = (cdrRev ?? 0) + (eff45qProceeds ?? 0) + ancRev;
      const sumGross = m.annual45qRevenue !== undefined ? (cdrRev ?? 0) + m.annual45qRevenue.value + ancRev : undefined;
      const matchesNet = Math.abs(m.totalAnnualRevenue.value - sumNet) <= moneyTol(sumNet);
      const matchesGross = sumGross !== undefined && Math.abs(m.totalAnnualRevenue.value - sumGross) <= moneyTol(sumGross);
      if (!matchesNet && !matchesGross) {
        status = "FAIL";
        issues.push(`Total Revenue (${fmtMoney(m.totalAnnualRevenue.value, ccy)}) ≠ CDR Offtake + §45Q Proceeds (${fmtMoney(sumNet, ccy)})`);
      }
    }

    // Check Total OpEx sum if both Total OpEx and >=2 subcomponents exist
    if (m.totalAnnualOpex !== undefined && opexParts.length >= 2 && computedOpexSum !== undefined) {
      if (Math.abs(m.totalAnnualOpex.value - computedOpexSum) > moneyTol(computedOpexSum)) {
        if (parsed.unmappedOpexLabels.length > 0 && m.totalAnnualOpex.value > computedOpexSum) {
          if (status === "PASS") status = "WATCH";
          warnings.push(`Additional OpEx line items (${parsed.unmappedOpexLabels.slice(0, 3).join(", ")}) account for ${fmtMoney(m.totalAnnualOpex.value - computedOpexSum, ccy)} above mapped energy/sorbent/MRV OpEx.`);
        } else {
          status = "FAIL";
          issues.push(`Total OpEx (${fmtMoney(m.totalAnnualOpex.value, ccy)}) ≠ Energy + Sorbent/O&M + MRV (${fmtMoney(computedOpexSum, ccy)})`);
        }
      }
    }

    // Check CFADS = Total Revenue - Total OpEx
    if (m.projectCfads !== undefined && effRev !== undefined && effOpex !== undefined) {
      const impliedCfads = effRev - effOpex;
      if (m.projectCfads.value > impliedCfads + moneyTol(impliedCfads)) {
        status = "FAIL";
        issues.push(`Reported CFADS (${fmtMoney(m.projectCfads.value, ccy)}) exceeds Total Revenue − OpEx (${fmtMoney(impliedCfads, ccy)})`);
      } else if (Math.abs(m.projectCfads.value - impliedCfads) > moneyTol(impliedCfads)) {
        // CFADS slightly below EBITDA can reflect cash taxes / maint capex; flag if >20% unexplained gap
        if (impliedCfads > 0 && (impliedCfads - m.projectCfads.value) / impliedCfads > 0.25) {
          if (status === "PASS") status = "WATCH";
          issues.push(`CFADS (${fmtMoney(m.projectCfads.value, ccy)}) is >25% below Revenue − OpEx (${fmtMoney(impliedCfads, ccy)}) — confirm cash taxes/MRV reserves`);
        }
      }
    }

    checks.push({
      id: "DAC-02B",
      category: "IRA §45Q Tax Credit, CDR Revenue Stack, CFADS & Capital Stack",
      title: "CDR + §45Q Revenue Stack, Energy/Sorbent/MRV OpEx & CFADS Bridge",
      status,
      expected: "Total Rev = CDR + §45Q · CFADS <= Total Rev − OpEx",
      actual: `Rev ${fmtMoney(effRev, ccy)} · OpEx ${fmtMoney(effOpex, ccy)} · CFADS ${fmtMoney(m.projectCfads?.value, ccy)}`,
      detail:
        issues.length === 0
          ? `Revenue stack (${fmtMoney(effRev, ccy)}), operating costs (${fmtMoney(effOpex, ccy)}), and Project CFADS (${fmtMoney(m.projectCfads?.value, ccy)}) reconcile cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // DAC-02C: Construction Sources = Uses & Senior Leverage (LTC %)
  const srcParts = [
    m.seniorProjectDebt?.value,
    m.doeDacHubGrant?.value,
    m.sponsorEquity?.value,
  ].filter((x): x is number => x !== undefined);
  const computedSources = srcParts.length >= 2 ? srcParts.reduce((a, b) => a + b, 0) : undefined;
  const suActual = m.totalFundingSources?.value ?? computedSources;
  const computedLtc =
    m.seniorProjectDebt !== undefined && effTotalCapex !== undefined && effTotalCapex > 0
      ? (m.seniorProjectDebt.value / effTotalCapex) * 100
      : undefined;
  const effLtc = m.leverageLtcPct?.value ?? computedLtc;

  if (suActual !== undefined || effLtc !== undefined) {
    const refs = [
      m.seniorProjectDebt?.ref,
      m.doeDacHubGrant?.ref,
      m.sponsorEquity?.ref,
      m.totalFundingSources?.ref,
      m.totalProjectCapex?.ref,
      m.leverageLtcPct?.ref,
    ].filter((x): x is DacCellRef => Boolean(x));

    const issues: string[] = [];
    let status: DacCheckStatus = "PASS";

    if (computedSources !== undefined && m.totalFundingSources !== undefined) {
      if (Math.abs(m.totalFundingSources.value - computedSources) > moneyTol(computedSources)) {
        status = "FAIL";
        issues.push(`Total Sources (${fmtMoney(m.totalFundingSources.value, ccy)}) ≠ Debt + DOE Grant + Equity (${fmtMoney(computedSources, ccy)})`);
      }
    }
    if (suActual !== undefined && effTotalCapex !== undefined) {
      if (Math.abs(suActual - effTotalCapex) > moneyTol(effTotalCapex)) {
        status = "FAIL";
        issues.push(`Sources (${fmtMoney(suActual, ccy)}) ≠ Uses / Total CapEx (${fmtMoney(effTotalCapex, ccy)})`);
      }
    }
    if (computedLtc !== undefined && m.leverageLtcPct !== undefined) {
      if (Math.abs(m.leverageLtcPct.value - computedLtc) > 1.0) {
        status = "FAIL";
        issues.push(`Reported LTC (${fmtPct(m.leverageLtcPct.value, 1)}) ≠ Senior Debt / Total CapEx (${fmtPct(computedLtc, 1)})`);
      }
    }
    if (effLtc !== undefined) {
      if (effLtc > failLtcPct) {
        status = "FAIL";
        issues.push(`Senior Leverage LTC (${fmtPct(effLtc, 1)}) breaches FOAK DAC hard ceiling ${fmtPct(failLtcPct, 1)}`);
      } else if (effLtc > maxLtcPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Senior Leverage LTC (${fmtPct(effLtc, 1)}) exceeds target ${fmtPct(maxLtcPct, 1)}`);
      }
    }

    checks.push({
      id: "DAC-02C",
      category: "IRA §45Q Tax Credit, CDR Revenue Stack, CFADS & Capital Stack",
      title: "Capital Stack Sources = Uses & Senior Leverage (LTC %)",
      status,
      expected: `Sources = Uses · LTC <= ${fmtPct(maxLtcPct, 1)}`,
      actual: `Sources ${fmtMoney(suActual, ccy)} · Uses ${fmtMoney(effTotalCapex, ccy)} · LTC ${fmtPct(effLtc, 1)}`,
      detail:
        issues.length === 0
          ? `Funding sources (${fmtMoney(suActual, ccy)}) balance total project CapEx (${fmtMoney(effTotalCapex, ccy)}) with conservative ${fmtPct(effLtc, 1)} Senior LTC.`
          : issues.join("; "),
      refs,
    });
  }

  // DAC-03A: Project DSCR & LLCR Debt Sizing
  const computedDscr =
    m.projectCfads !== undefined && m.annualDebtService !== undefined && m.annualDebtService.value > 0
      ? m.projectCfads.value / m.annualDebtService.value
      : undefined;
  const effDscr = m.projectDscr?.value ?? computedDscr;

  if (effDscr !== undefined || m.llcr !== undefined) {
    const refs = [
      m.projectCfads?.ref,
      m.annualDebtService?.ref,
      m.projectDscr?.ref,
      m.llcr?.ref,
    ].filter((x): x is DacCellRef => Boolean(x));

    const issues: string[] = [];
    let status: DacCheckStatus = "PASS";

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
        issues.push(`Project DSCR (${fmtMult(effDscr)}) below investment-grade DAC target ${fmtMult(minDscr)}`);
      }
    }
    if (m.llcr !== undefined) {
      if (m.llcr.value < failLlcr) {
        status = "FAIL";
        issues.push(`LLCR (${fmtMult(m.llcr.value)}) breaches hard floor ${fmtMult(failLlcr)}`);
      } else if (m.llcr.value < minLlcr) {
        if (status === "PASS") status = "WATCH";
        issues.push(`LLCR (${fmtMult(m.llcr.value)}) below target ${fmtMult(minLlcr)}`);
      }
    }

    checks.push({
      id: "DAC-03A",
      category: "Project Debt Sizing (DSCR/LLCR), DSRA & Offtake Tenor",
      title: "Project-Finance Debt Sizing (DSCR & LLCR)",
      status,
      expected: `DSCR >= ${fmtMult(minDscr)} · LLCR >= ${fmtMult(minLlcr)}`,
      actual: `DSCR ${fmtMult(effDscr)} · LLCR ${fmtMult(m.llcr?.value)}`,
      detail:
        issues.length === 0
          ? `Project debt sizing clears institutional coverage covenants (DSCR ${fmtMult(effDscr)}, LLCR ${fmtMult(m.llcr?.value)}).`
          : issues.join("; "),
      refs,
    });
  }

  // DAC-03B: DSRA Liquidity Runway & Offtake WALT vs Debt Tenor
  const computedDsraMos =
    m.dsraBalance !== undefined && m.annualDebtService !== undefined && m.annualDebtService.value > 0
      ? (m.dsraBalance.value / m.annualDebtService.value) * 12
      : undefined;
  const effDsraMos = m.dsraMonths?.value ?? computedDsraMos;

  if (effDsraMos !== undefined || m.offtakeWaltYrs !== undefined) {
    const refs = [
      m.dsraBalance?.ref,
      m.dsraMonths?.ref,
      m.annualDebtService?.ref,
      m.offtakeWaltYrs?.ref,
      m.debtTenorYrs?.ref,
    ].filter((x): x is DacCellRef => Boolean(x));

    const issues: string[] = [];
    let status: DacCheckStatus = "PASS";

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
        issues.push(`DSRA runway (${effDsraMos.toFixed(1)} mos) below ${minDsraMos.toFixed(1)}-month project-finance standard`);
      }
    }
    if (m.offtakeWaltYrs !== undefined) {
      if (m.offtakeWaltYrs.value < failWaltYrs) {
        status = "FAIL";
        issues.push(`CDR Offtake WALT (${m.offtakeWaltYrs.value.toFixed(1)} yrs) below hard floor ${failWaltYrs.toFixed(1)} yrs`);
      } else if (m.offtakeWaltYrs.value < minWaltYrs) {
        if (status === "PASS") status = "WATCH";
        issues.push(`CDR Offtake WALT (${m.offtakeWaltYrs.value.toFixed(1)} yrs) below target ${minWaltYrs.toFixed(1)} yrs`);
      }
      if (m.debtTenorYrs !== undefined && m.offtakeWaltYrs.value < m.debtTenorYrs.value - 0.5) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Offtake WALT (${m.offtakeWaltYrs.value.toFixed(1)} yrs) is shorter than Senior Debt Tenor (${m.debtTenorYrs.value.toFixed(1)} yrs) — merchant tail risk`);
      }
    }

    checks.push({
      id: "DAC-03B",
      category: "Project Debt Sizing (DSCR/LLCR), DSRA & Offtake Tenor",
      title: "DSRA Liquidity Runway & AMC/CDR Offtake WALT vs Debt Tenor",
      status,
      expected: `DSRA >= ${minDsraMos.toFixed(0)} mos · WALT >= ${minWaltYrs.toFixed(0)} yrs & >= Debt Tenor`,
      actual: `DSRA ${effDsraMos !== undefined ? `${effDsraMos.toFixed(1)} mos` : "—"} · WALT ${m.offtakeWaltYrs !== undefined ? `${m.offtakeWaltYrs.value.toFixed(1)} yrs` : "—"}`,
      detail:
        issues.length === 0
          ? `Liquidity reserve (${effDsraMos !== undefined ? `${effDsraMos.toFixed(1)} mos DSRA` : "—"}) and offtake tenor (${m.offtakeWaltYrs !== undefined ? `${m.offtakeWaltYrs.value.toFixed(1)} yrs WALT` : "—"}) support project debt amortization.`
          : issues.join("; "),
      refs,
    });
  }

  // DAC-04A: EPA Class VI Sequestration Well Injection Capacity & Geological Permanence (>= 1,000 yrs)
  const classViCap = m.classViInjectionCapacityTpy?.value;
  const reqInjection = grossCap ?? nameplate;
  const classViHeadroom =
    classViCap !== undefined && reqInjection !== undefined && reqInjection > 0 ? classViCap / reqInjection : undefined;

  if (classViCap !== undefined || m.permanenceYrs !== undefined) {
    const refs = [
      m.classViInjectionCapacityTpy?.ref,
      m.grossCapturedTpy?.ref,
      m.permanenceYrs?.ref,
    ].filter((x): x is DacCellRef => Boolean(x));

    const issues: string[] = [];
    let status: DacCheckStatus = "PASS";

    if (classViHeadroom !== undefined) {
      if (classViHeadroom < 1.0 - 1e-6) {
        status = "FAIL";
        issues.push(`EPA Class VI injection capacity (${fmtTons(classViCap)}) < Gross Capture (${fmtTons(reqInjection)}) — bottleneck ratio ${fmtMult(classViHeadroom)}`);
      } else if (classViHeadroom < 1.1) {
        status = "WATCH";
        issues.push(`Thin Class VI injection headroom (${fmtMult(classViHeadroom)} < 1.10x redundancy buffer)`);
      }
    }
    if (m.permanenceYrs !== undefined) {
      if (m.permanenceYrs.value < 100) {
        status = "FAIL";
        issues.push(`Storage permanence (${m.permanenceYrs.value.toFixed(0)} yrs) fails durable CDR minimum (>= 100 yrs; Frontier/Isometric require >= 1,000 yrs)`);
      } else if (m.permanenceYrs.value < 1000) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Storage permanence (${m.permanenceYrs.value.toFixed(0)} yrs) below 1,000-year geological durability standard`);
      }
    }

    checks.push({
      id: "DAC-04A",
      category: "Class VI Sequestration, Permanence & Sorbent/Water Ops",
      title: "EPA Class VI Injection Capacity Headroom & Geological Permanence",
      status,
      expected: "Class VI Capacity >= 1.10x Gross Capture · Permanence >= 1,000 yrs",
      actual: `Class VI ${fmtTons(classViCap)} (${fmtMult(classViHeadroom)}) · Permanence ${m.permanenceYrs !== undefined ? `${m.permanenceYrs.value.toFixed(0)} yrs` : "—"}`,
      detail:
        issues.length === 0
          ? `Permitted Class VI sequestration capacity (${fmtTons(classViCap)}, ${fmtMult(classViHeadroom)} headroom) and ${m.permanenceYrs !== undefined ? `${m.permanenceYrs.value.toFixed(0)}-year` : "geological"} permanence satisfy durable CDR criteria.`
          : issues.join("; "),
      refs,
    });
  }

  // DAC-04B: Sorbent/Solvent Lifetime & Water Intensity (tH2O/tCO2)
  if (m.sorbentLifetimeYrs !== undefined || m.waterIntensityTPerT !== undefined) {
    const refs = [m.sorbentLifetimeYrs?.ref, m.waterIntensityTPerT?.ref].filter((x): x is DacCellRef => Boolean(x));
    const issues: string[] = [];
    let status: DacCheckStatus = "PASS";

    if (m.sorbentLifetimeYrs !== undefined) {
      if (m.sorbentLifetimeYrs.value < 1.0) {
        status = "FAIL";
        issues.push(`Sorbent lifetime (${m.sorbentLifetimeYrs.value.toFixed(2)} yrs) < 1.0 yr drives unsustainable replacement OpEx`);
      } else if (m.sorbentLifetimeYrs.value < 2.0) {
        status = "WATCH";
        issues.push(`Short sorbent lifetime (${m.sorbentLifetimeYrs.value.toFixed(2)} yrs < 2.0-yr benchmark)`);
      }
    }
    if (m.waterIntensityTPerT !== undefined) {
      if (m.waterIntensityTPerT.value > 12.0) {
        status = "FAIL";
        issues.push(`Water intensity (${m.waterIntensityTPerT.value.toFixed(1)} tH2O/tCO2) exceeds 12.0 tH2O/t hard environmental limit`);
      } else if (m.waterIntensityTPerT.value > 6.0) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Elevated water intensity (${m.waterIntensityTPerT.value.toFixed(1)} tH2O/tCO2 > 6.0 benchmark — arid-site risk)`);
      }
    }

    checks.push({
      id: "DAC-04B",
      category: "Class VI Sequestration, Permanence & Sorbent/Water Ops",
      title: "Sorbent/Solvent Longevity & Water Intensity (tH2O/tCO2)",
      status,
      expected: "Sorbent Life >= 2.0 yrs · Water <= 6.0 tH2O/tCO2",
      actual: `Sorbent ${m.sorbentLifetimeYrs !== undefined ? `${m.sorbentLifetimeYrs.value.toFixed(1)} yrs` : "—"} · Water ${m.waterIntensityTPerT !== undefined ? `${m.waterIntensityTPerT.value.toFixed(1)} tH2O/t` : "—"}`,
      detail:
        issues.length === 0
          ? `Sorbent durability (${m.sorbentLifetimeYrs !== undefined ? `${m.sorbentLifetimeYrs.value.toFixed(1)} yrs` : "—"}) and water intensity (${m.waterIntensityTPerT !== undefined ? `${m.waterIntensityTPerT.value.toFixed(1)} tH2O/tCO2` : "—"}) meet operational targets.`
          : issues.join("; "),
      refs,
    });
  }

  // DAC-05A: Contracted CDR Offtake Coverage Ratio & Schedule Reconciliation
  const offtakers = parsed.offtakers;
  const volRows = offtakers.filter((o) => o.contractedTpy !== undefined);
  const sumOfftakerTpy = volRows.length > 0 ? volRows.reduce((s, o) => s + (o.contractedTpy ?? 0), 0) : undefined;
  const computedContractedPct =
    sumOfftakerTpy !== undefined && effNetRemoved !== undefined && effNetRemoved > 0
      ? (sumOfftakerTpy / effNetRemoved) * 100
      : undefined;
  const effContractedPct = m.contractedOfftakePct?.value ?? computedContractedPct;

  if (effContractedPct !== undefined || offtakers.length > 0) {
    const refs: DacCellRef[] = [
      ...(m.contractedOfftakePct ? [m.contractedOfftakePct.ref] : []),
      ...offtakers.slice(0, 4).flatMap((o) => o.refs.slice(0, 1)),
    ];
    const issues: string[] = [];
    let status: DacCheckStatus = "PASS";

    if (sumOfftakerTpy !== undefined && effNetRemoved !== undefined && sumOfftakerTpy > effNetRemoved * 1.02) {
      status = "FAIL";
      issues.push(`Contracted CDR offtake volume (${fmtTons(sumOfftakerTpy)}) oversells Net CO2 Removal (${fmtTons(effNetRemoved)})`);
    }
    if (effContractedPct !== undefined) {
      if (effContractedPct < failContractedPct) {
        status = "FAIL";
        issues.push(`Contracted CDR coverage (${fmtPct(effContractedPct, 1)}) below hard bankability floor ${fmtPct(failContractedPct, 1)}`);
      } else if (effContractedPct < minContractedPct) {
        if (status === "PASS") status = "WATCH";
        issues.push(`Contracted CDR coverage (${fmtPct(effContractedPct, 1)}) below target ${fmtPct(minContractedPct, 1)}`);
      }
    }

    // Reconcile schedule share sum & weighted price
    const shareRows = offtakers.filter((o) => o.sharePct !== undefined);
    if (shareRows.length > 0 && shareRows.length === offtakers.length) {
      const shareSum = shareRows.reduce((s, o) => s + (o.sharePct ?? 0), 0);
      if (Math.abs(shareSum - 100) > 1.5) {
        status = "FAIL";
        issues.push(`Offtaker schedule share sum (${fmtPct(shareSum, 1)}) ≠ 100.0%`);
      }
    } else if (shareRows.length > 0 && shareRows.length < offtakers.length && volRows.length < offtakers.length) {
      if (status === "PASS") status = "WATCH";
      issues.push("Partial share/volume weights across CDR offtaker schedule — verify completeness");
    }

    const pricedVolRows = offtakers.filter((o) => o.contractedTpy !== undefined && o.pricePerTon !== undefined);
    if (pricedVolRows.length === offtakers.length && pricedVolRows.length > 0 && sumOfftakerTpy && sumOfftakerTpy > 0 && m.blendedCdrPricePerTon !== undefined) {
      const waPrice = pricedVolRows.reduce((s, o) => s + o.contractedTpy! * o.pricePerTon!, 0) / sumOfftakerTpy;
      const priceTol = baseMat === 0 ? 1e-4 : Math.max(5.0, Math.abs(waPrice) * 0.015);
      if (Math.abs(m.blendedCdrPricePerTon.value - waPrice) > priceTol) {
        status = "FAIL";
        issues.push(`Blended CDR price (${ccySymbol(ccy)}${m.blendedCdrPricePerTon.value.toFixed(0)}/t) ≠ schedule weighted average (${ccySymbol(ccy)}${waPrice.toFixed(0)}/t)`);
      }
    }

    checks.push({
      id: "DAC-05A",
      category: "CDR Offtaker Credit & Concentration",
      title: "Contracted CDR Offtake Coverage & Schedule Volume/Price Reconciliation",
      status,
      expected: `Coverage >= ${fmtPct(minContractedPct, 1)} · Schedule <= Net Removal & Shares = 100%`,
      actual: `Coverage ${fmtPct(effContractedPct, 1)} · Schedule ${fmtTons(sumOfftakerTpy)} (${offtakers.length} buyers)`,
      detail:
        issues.length === 0
          ? `Contracted CDR coverage (${fmtPct(effContractedPct, 1)}) and buyer schedule (${offtakers.length} counterparties) reconcile cleanly.`
          : issues.join("; "),
      refs,
    });
  }

  // DAC-05B: Corporate/AMC CDR Buyer Credit Quality (IG Mix %) & Subsidiary-Normalized Concentration
  let igOfftakerSharePct: number | undefined;
  let maxOfftakerSharePct: number | undefined;
  let maxOfftakerName: string | undefined;

  if (offtakers.length > 0) {
    const useVolWeights = volRows.length === offtakers.length && (sumOfftakerTpy ?? 0) > 0;
    const shareRowsAll = offtakers.every((o) => o.sharePct !== undefined);
    const totalShareWeight = shareRowsAll ? offtakers.reduce((s, o) => s + (o.sharePct ?? 0), 0) : 0;

    const groups = new Map<string, { label: string; weight: number; igWeight: number; ratedWeight: number; refs: DacCellRef[] }>();
    let totalWeight = 0;
    let totalIg = 0;
    let totalRated = 0;

    for (const o of offtakers) {
      const w = useVolWeights
        ? (o.contractedTpy! / sumOfftakerTpy!) * 100
        : shareRowsAll && totalShareWeight > 0
          ? (o.sharePct! / totalShareWeight) * 100
          : 100 / offtakers.length;
      totalWeight += w;
      const g = groups.get(o.offtakerGroup) ?? { label: o.offtaker, weight: 0, igWeight: 0, ratedWeight: 0, refs: [] };
      g.weight += w;
      if (o.isInvestmentGrade !== undefined) {
        g.ratedWeight += w;
        totalRated += w;
        if (o.isInvestmentGrade) {
          g.igWeight += w;
          totalIg += w;
        }
      }
      g.refs.push(...o.refs);
      groups.set(o.offtakerGroup, g);
    }

    const anyRated = totalRated > 0;
    if (anyRated && totalWeight > 0) {
      igOfftakerSharePct = (totalIg / totalWeight) * 100;
    }

    let topGroup: { label: string; share: number; refs: DacCellRef[] } | undefined;
    for (const g of groups.values()) {
      const sh = totalWeight > 0 ? (g.weight / totalWeight) * 100 : 0;
      if (!topGroup || sh > topGroup.share) {
        topGroup = { label: g.label, share: sh, refs: g.refs };
      }
    }

    if (topGroup) {
      maxOfftakerSharePct = topGroup.share;
      maxOfftakerName = topGroup.label;

      const igFail = anyRated && igOfftakerSharePct !== undefined && igOfftakerSharePct < failIgPct;
      const igWatch = anyRated && igOfftakerSharePct !== undefined && igOfftakerSharePct < minIgPct;
      const concFail = topGroup.share > failConcPct;
      const concWatch = topGroup.share > maxConcPct;
      const status: DacCheckStatus =
        igFail || concFail ? "FAIL" : !anyRated || igWatch || concWatch ? "WATCH" : "PASS";

      checks.push({
        id: "DAC-05B",
        category: "CDR Offtaker Credit & Concentration",
        title: "CDR Buyer Credit Quality (IG Mix) & Subsidiary-Normalized Concentration",
        status,
        expected: `IG Mix >= ${fmtPct(minIgPct, 1)} · Top Buyer Group <= ${fmtPct(maxConcPct, 1)}`,
        actual: `IG ${anyRated ? fmtPct(igOfftakerSharePct, 1) : "Unrated"} · Top ${topGroup.label} (${fmtPct(topGroup.share, 1)})`,
        detail:
          status === "PASS"
            ? `Corporate/AMC CDR buyer book (${fmtPct(igOfftakerSharePct, 1)} IG, top buyer group ${topGroup.label} at ${fmtPct(topGroup.share, 1)}) provides bankable credit diversity.`
            : !anyRated && !concFail && !concWatch
              ? `Top buyer concentration (${topGroup.label} at ${fmtPct(topGroup.share, 1)}) clears limit, but counterparty credit ratings are missing.`
              : `Elevated CDR counterparty risk (${anyRated ? `${fmtPct(igOfftakerSharePct, 1)} IG` : "unrated"}, top buyer group ${topGroup.label} at ${fmtPct(topGroup.share, 1)}).`,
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
      metrics: { pathway: parsed.pathway, dacScore: 0, dacGrade: "F" },
      offtakers: parsed.offtakers,
      checks: [],
      warnings: ["Detected DAC / §45Q anchor but insufficient quantitative metrics to execute deterministic checks."],
      summary: "INCOMPLETE — Insufficient Direct-Air-Capture (DAC) / CDR metrics extracted.",
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const watchCount = checks.filter((c) => c.status === "WATCH").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  let score = Math.max(0, Math.min(100, 100 - failCount * 20 - watchCount * 8));
  if (failCount > 0) score = Math.min(score, 40);
  const grade: DacMetrics["dacGrade"] =
    score >= 95 ? "A+" : score >= 85 ? "A" : score >= 75 ? "B" : score >= 65 ? "C" : score >= 50 ? "D" : "F";
  const overallStatus: DacOverallStatus = failCount > 0 ? "FAIL" : watchCount > 0 ? "WATCH" : "PASS";

  const metricsOut: DacMetrics = {
    pathway: parsed.pathway,
    nameplateCapacityTpy: nameplate,
    utilizationPct: effUtil,
    grossCapturedTpy: grossCap,
    parasiticEmissionsTpy: parasiticTpy,
    parasiticSharePct: effParasiticPct,
    netRemovedTpy: effNetRemoved,
    thermalEnergyGjPerT: thermGj,
    electricEnergyKwhPerT: elecKwh,
    totalEnergyGjPerT: effTotalGj,
    waterIntensityTPerT: m.waterIntensityTPerT?.value,
    sorbentLifetimeYrs: m.sorbentLifetimeYrs?.value,
    lcocPerTon: m.lcocPerTon?.value,
    statutory45qMaxPerTon,
    claimed45qCreditPerTon: claimed45q,
    creditWindowYrs: m.creditWindowYrs?.value,
    epcCapturePlantCapex: epcCapex,
    classViWellCapex: wellCapex,
    totalProjectCapex: effTotalCapex,
    unitCapexPerTpy: effUnitCapex,
    blendedCdrPricePerTon: m.blendedCdrPricePerTon?.value,
    annualCdrOfftakeRevenue: cdrRev,
    annual45qRevenue: m.annual45qRevenue?.value,
    transferDiscountPct: m.transferDiscountPct?.value,
    net45qProceeds: eff45qProceeds,
    ancillaryRevenue: m.ancillaryRevenue?.value,
    totalAnnualRevenue: effRev,
    annualEnergyExpense: m.annualEnergyExpense?.value,
    annualSorbentAndOmExpense: m.annualSorbentAndOmExpense?.value,
    annualMrvAndStorageExpense: m.annualMrvAndStorageExpense?.value,
    totalAnnualOpex: effOpex,
    projectCfads: m.projectCfads?.value,
    seniorProjectDebt: m.seniorProjectDebt?.value,
    doeDacHubGrant: m.doeDacHubGrant?.value,
    sponsorEquity: m.sponsorEquity?.value,
    totalFundingSources: suActual,
    leverageLtcPct: effLtc,
    annualDebtService: m.annualDebtService?.value,
    projectDscr: effDscr,
    llcr: m.llcr?.value,
    dsraBalance: m.dsraBalance?.value,
    dsraMonths: effDsraMos,
    offtakeWaltYrs: m.offtakeWaltYrs?.value,
    debtTenorYrs: m.debtTenorYrs?.value,
    classViInjectionCapacityTpy: classViCap,
    classViHeadroomRatio: classViHeadroom,
    permanenceYrs: m.permanenceYrs?.value,
    contractedOfftakePct: effContractedPct,
    igOfftakerSharePct,
    maxOfftakerSharePct,
    maxOfftakerName,
    dacScore: score,
    dacGrade: grade,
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
    summary: `${overallStatus} — DAC/CDR Score ${score}/100 (${grade}) · ${passCount} Pass / ${watchCount} Watch / ${failCount} Fail · Net CDR ${fmtTons(effNetRemoved)} · §45Q ${claimed45q !== undefined ? `${ccySymbol(ccy)}${claimed45q.toFixed(0)}/t` : "—"} · DSCR ${fmtMult(effDscr)} · LLCR ${fmtMult(metricsOut.llcr)}`,
  };
}

export function formatDacCarbonRemovalMarkdown(report: DacAuditReport): string {
  const m = report.metrics;
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot Institutional Direct-Air-Capture (DAC) & Engineered Carbon-Removal (CDR) Project-Finance Audit Memo",
    "",
    `- **Engine Version:** v${mdCell(report.engineVersion, true)}`,
    `- **Source:** ${mdCell(report.sourceName, true)} (${report.sourceKind})`,
    `- **Period / Close:** ${mdCell(report.periodLabel, true)}`,
    `- **Pathway:** ${mdCell(m.pathway)}`,
    `- **Overall Verdict:** **${report.overallStatus}** — DAC/CDR Score **${m.dacScore}/100 (${m.dacGrade})** (${report.passCount} Pass / ${report.watchCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key DAC Mass-Balance, IRA §45Q & CDR Offtake Metrics (${mdCell(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Nameplate / Gross Captured / Parasitic (%) / Net CDR | ${fmtTons(m.nameplateCapacityTpy)} / ${fmtTons(m.grossCapturedTpy)} / ${fmtPct(m.parasiticSharePct, 1)} / ${fmtTons(m.netRemovedTpy)} |`,
    `| Thermal / Electric / Total Energy / LCOC | ${m.thermalEnergyGjPerT !== undefined ? `${m.thermalEnergyGjPerT.toFixed(2)} GJ/t` : "—"} / ${m.electricEnergyKwhPerT !== undefined ? `${m.electricEnergyKwhPerT.toFixed(0)} kWh/t` : "—"} / ${m.totalEnergyGjPerT !== undefined ? `${m.totalEnergyGjPerT.toFixed(2)} GJ/t` : "—"} / ${m.lcocPerTon !== undefined ? `${ccySymbol(ccy)}${m.lcocPerTon.toFixed(0)}/t` : "—"} |`,
    `| Statutory §45Q Base / Claimed §45Q / Annual §45Q Rev | ${m.statutory45qMaxPerTon !== undefined ? `$${m.statutory45qMaxPerTon.toFixed(0)}/t` : "—"} / ${m.claimed45qCreditPerTon !== undefined ? `${ccySymbol(ccy)}${m.claimed45qCreditPerTon.toFixed(2)}/t` : "—"} / ${fmtMoney(m.annual45qRevenue, ccy)} |`,
    `| Total CapEx / Unit CapEx ($/t-yr) / Senior LTC | ${fmtMoney(m.totalProjectCapex, ccy)} / ${m.unitCapexPerTpy !== undefined ? `${ccySymbol(ccy)}${m.unitCapexPerTpy.toFixed(0)}/t-yr` : "—"} / ${fmtPct(m.leverageLtcPct, 1)} |`,
    `| Blended CDR Price / Total Revenue / Total OpEx / CFADS | ${m.blendedCdrPricePerTon !== undefined ? `${ccySymbol(ccy)}${m.blendedCdrPricePerTon.toFixed(0)}/t` : "—"} / ${fmtMoney(m.totalAnnualRevenue, ccy)} / ${fmtMoney(m.totalAnnualOpex, ccy)} / ${fmtMoney(m.projectCfads, ccy)} |`,
    `| Project DSCR / LLCR / DSRA Runway / Offtake WALT | ${fmtMult(m.projectDscr)} / ${fmtMult(m.llcr)} / ${m.dsraMonths !== undefined ? `${m.dsraMonths.toFixed(1)} mos` : "—"} / ${m.offtakeWaltYrs !== undefined ? `${m.offtakeWaltYrs.toFixed(1)} yrs` : "—"} |`,
    `| Class VI Capacity (Headroom) / Permanence / Sorbent / Water | ${fmtTons(m.classViInjectionCapacityTpy)} (${fmtMult(m.classViHeadroomRatio)}) / ${m.permanenceYrs !== undefined ? `${m.permanenceYrs.toFixed(0)} yrs` : "—"} / ${m.sorbentLifetimeYrs !== undefined ? `${m.sorbentLifetimeYrs.toFixed(1)} yrs` : "—"} / ${m.waterIntensityTPerT !== undefined ? `${m.waterIntensityTPerT.toFixed(1)} tH2O/t` : "—"} |`,
    `| Contracted CDR Cov / IG Buyers / Top Buyer Group | ${fmtPct(m.contractedOfftakePct, 1)} / ${fmtPct(m.igOfftakerSharePct, 1)} / ${fmtPct(m.maxOfftakerSharePct, 1)} (${mdCell(m.maxOfftakerName ?? "—", true)}) |`,
    "",
  ];

  if (report.offtakers.length > 0) {
    lines.push("## Corporate & AMC CDR Offtaker Schedule", "", `| Offtaker | Rating | IG | Contracted tCO2/yr | CDR Price (${ccy}/t) | Share % |`, "| --- | --- | --- | --- | --- | --- |");
    for (const o of report.offtakers) {
      const igLabel = o.isInvestmentGrade === true ? "Yes" : o.isInvestmentGrade === false ? "No" : "Unrated";
      lines.push(
        `| ${mdCell(o.offtaker, true)} | ${mdCell(o.creditRating ?? "—", true)} | ${igLabel} | ${fmtTons(o.contractedTpy)} | ${o.pricePerTon !== undefined ? `${ccySymbol(ccy)}${o.pricePerTon.toFixed(0)}` : "—"} | ${fmtPct(o.sharePct, 1)} |`,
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
