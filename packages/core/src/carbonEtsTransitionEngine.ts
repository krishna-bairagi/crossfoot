/**
 * Crossfoot Institutional Carbon Credits, Emissions Trading System (EU ETS / UK ETS / CCA / RGGI / CBAM)
 * & SBTi Net-Zero Transition Liability Engine
 * (HISTORIC DOUBLE MILESTONE v16.2.0 — Enterprise Super-Engine #40 · 1,750 Canonical Functions!)
 *
 * Deterministic, zero-LLM audit of Corporate & Institutional GHG Emissions Inventories, Compliance
 * Emissions Trading Allowances (EUA / UKA / CCA / RGGI), CBAM Border Tax Exposure, IAS 37 / IFRS S2
 * Carbon Provisions, Voluntary Carbon Market (VCM) Offset Integrity & Multi-Facility ETS Schedules:
 *   1. GHG Emissions Inventory & SBTi Decarbonization (`CARBON_GHG_INVENTORY`):
 *      - Scope 1 + Scope 2 (Market-Based) = Scope 1+2 Operational Emissions (tCO2e)
 *      - Scope 1+2 + Scope 3 Value-Chain = Total GHG Footprint (tCO2e)
 *      - Carbon Intensity Proof (Emissions / Revenue in $M -> tCO2e / $M)
 *      - YoY Emissions Reduction Proof & SBTi 1.5°C Annual Pace Gate (>= 4.2% PASS, WATCH 0..4.2%, FAIL < 0%)
 *   2. Compliance ETS Allowance Position, CBAM & Cash Liability (`CARBON_ETS_LIABILITY`):
 *      - Verified ETS Emissions − Free ETS Allocation − Banked Allowances = Net Allowance Deficit / (Surplus)
 *      - Free Allocation Coverage Proof (Free Allocation / Verified ETS Emissions × 100)
 *      - Cash Compliance Liability Proof (max(0, Net Allowance Deficit) × Compliance Carbon Price)
 *      - ETS Hedge Coverage Proof & Gate (Hedged Allowances / Net Deficit >= 70% PASS, WATCH 40..70%, FAIL < 25%)
 *      - Accrued IAS 37 / IFRS S2 Carbon Liability Provision Proof vs Computed Liability
 *      - Carbon Cost EBITDA Margin Impact Gate (<= 5.0% PASS, WATCH 5..15%, FAIL > 25%)
 *      - CBAM Border Tax Proof (CBAM Import Tonnes × max(0, EU ETS Price − Origin Carbon Price))
 *   3. Voluntary Carbon Market (VCM) Offset & Neutralization Integrity (`CARBON_VCM_OFFSETS`):
 *      - Gross Emissions − Retired High-Integrity Offsets = Net Reported Emissions
 *      - SBTi Offset Reliance Cap Gate (Retired Offsets / Gross Emissions <= 10.0% PASS, WATCH 10..25%, non-overridable FAIL > 50% greenwashing!)
 *      - Carbon Removal Mix Quality Gate (>= 20.0% PASS, WATCH 5..20%, FAIL < 5.0%)
 *      - VCM Registry Verification Gate (Verra/Gold Standard/Puro Verified >= 95.0% PASS, WATCH 80..95%, FAIL < 80%)
 *   4. Multi-Facility / Jurisdiction ETS Compliance Schedule (`CARBON_FACILITY_SCHEDULE`):
 *      - Per-facility Net Deficit proof (Verified − Free = Net Deficit) & Compliance Cost proof (max(0, Net Deficit) × Price)
 *      - Duplicate facility detection, non-negativity guards, footing proofs & headline reconciliation
 *   5. Fail-Closed Formula Integrity Gate (`CARBON_EVAL_ERROR`) on active contributing sheets.
 */

import { CROSSFOOT_VERSION, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export type CarbonEtsCheckKind =
  | "CARBON_GHG_INVENTORY"
  | "CARBON_ETS_LIABILITY"
  | "CARBON_VCM_OFFSETS"
  | "CARBON_FACILITY_SCHEDULE"
  | "CARBON_EVAL_ERROR";

export type CarbonEtsCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface CarbonEtsCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind: "xlsx" | "pdf";
}

export interface CarbonEtsAuditCheck {
  id: string;
  kind: CarbonEtsCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "TONNES" | "PCT" | "INTENSITY" | "PRICE";
  currency: string;
  status: CarbonEtsCheckStatus;
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: CarbonEtsCellRef[];
}

export interface CarbonFacilityRow {
  facilityName: string;
  row: number;
  tableIdx: number;
  etsScheme?: string;
  verifiedEmissionsTonnes?: number;
  freeAllocationTonnes?: number;
  netDeficitTonnes?: number;
  carbonPricePerTonne?: number;
  complianceCost?: number;
  hedgedPct?: number;
  status?: string;
  refs: {
    verifiedEmissionsTonnes?: CarbonEtsCellRef;
    freeAllocationTonnes?: CarbonEtsCellRef;
    netDeficitTonnes?: CarbonEtsCellRef;
    complianceCost?: CarbonEtsCellRef;
  };
}

export interface CarbonEtsMetrics {
  currency: string;
  scope1EmissionsTonnes?: number;
  scope2EmissionsTonnes?: number;
  scope12EmissionsTonnes?: number;
  scope3EmissionsTonnes?: number;
  totalGhgEmissionsTonnes?: number;
  priorYearEmissionsTonnes?: number;
  yoyReductionPct?: number;
  revenueForIntensity?: number;
  carbonIntensityPerM?: number;
  verifiedEtsEmissionsTonnes?: number;
  freeEtsAllocationTonnes?: number;
  bankedAllowancesTonnes?: number;
  netAllowanceDeficitTonnes?: number;
  freeAllocationCoveragePct?: number;
  complianceCarbonPrice?: number;
  etsComplianceLiability?: number;
  hedgedAllowancesTonnes?: number;
  etsHedgeCoveragePct?: number;
  accruedCarbonProvision?: number;
  ebitdaForCarbon?: number;
  carbonCostEbitdaPct?: number;
  cbamImportTonnes?: number;
  cbamOriginCarbonPrice?: number;
  cbamBorderLiability?: number;
  retiredOffsetsTonnes?: number;
  netReportedEmissionsTonnes?: number;
  offsetReliancePct?: number;
  carbonRemovalSharePct?: number;
  verifiedRegistrySharePct?: number;
  facilityCount: number;
  scheduleTotalVerifiedTonnes?: number;
  scheduleTotalFreeTonnes?: number;
  scheduleTotalDeficitTonnes?: number;
  scheduleTotalComplianceCost?: number;
  carbonScore: number;
  carbonGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface CarbonEtsAuditOptions {
  currency?: string;
  materiality?: number;
  minSbtiReductionPct?: number; // default 4.2% (non-overridable FAIL < 0%)
  minHedgeCoveragePct?: number; // default 70.0% (non-overridable FAIL < 25%)
  maxOffsetReliancePct?: number; // default 10.0% (non-overridable FAIL > 50%)
  maxCarbonEbitdaPct?: number; // default 5.0% (non-overridable FAIL > 25%)
}

export interface CarbonEtsAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "combined";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: CarbonEtsMetrics;
  checks: CarbonEtsAuditCheck[];
  facilities: CarbonFacilityRow[];
  warnings: string[];
}

export interface CarbonEtsAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  sourceName?: string;
  options?: CarbonEtsAuditOptions;
}

type FieldKey =
  | "scope1EmissionsTonnes"
  | "scope2EmissionsTonnes"
  | "scope12EmissionsTonnes"
  | "scope3EmissionsTonnes"
  | "totalGhgEmissionsTonnes"
  | "priorYearEmissionsTonnes"
  | "yoyReductionPct"
  | "revenueForIntensity"
  | "carbonIntensityPerM"
  | "verifiedEtsEmissionsTonnes"
  | "freeEtsAllocationTonnes"
  | "bankedAllowancesTonnes"
  | "netAllowanceDeficitTonnes"
  | "freeAllocationCoveragePct"
  | "complianceCarbonPrice"
  | "etsComplianceLiability"
  | "hedgedAllowancesTonnes"
  | "etsHedgeCoveragePct"
  | "accruedCarbonProvision"
  | "ebitdaForCarbon"
  | "carbonCostEbitdaPct"
  | "cbamImportTonnes"
  | "cbamOriginCarbonPrice"
  | "cbamBorderLiability"
  | "retiredOffsetsTonnes"
  | "netReportedEmissionsTonnes"
  | "offsetReliancePct"
  | "carbonRemovalSharePct"
  | "verifiedRegistrySharePct";

interface ExtractedField {
  value: number;
  ref: CarbonEtsCellRef;
  score: number;
}

const TONNES_FIELDS = new Set<FieldKey>([
  "scope1EmissionsTonnes",
  "scope2EmissionsTonnes",
  "scope12EmissionsTonnes",
  "scope3EmissionsTonnes",
  "totalGhgEmissionsTonnes",
  "priorYearEmissionsTonnes",
  "verifiedEtsEmissionsTonnes",
  "freeEtsAllocationTonnes",
  "bankedAllowancesTonnes",
  "netAllowanceDeficitTonnes",
  "hedgedAllowancesTonnes",
  "cbamImportTonnes",
  "retiredOffsetsTonnes",
  "netReportedEmissionsTonnes",
]);

const PCT_FIELDS = new Set<FieldKey>([
  "yoyReductionPct",
  "freeAllocationCoveragePct",
  "etsHedgeCoveragePct",
  "carbonCostEbitdaPct",
  "offsetReliancePct",
  "carbonRemovalSharePct",
  "verifiedRegistrySharePct",
]);

const PRICE_FIELDS = new Set<FieldKey>(["complianceCarbonPrice", "cbamOriginCarbonPrice"]);
const INTENSITY_FIELDS = new Set<FieldKey>(["carbonIntensityPerM"]);
const MONEY_FIELDS = new Set<FieldKey>([
  "revenueForIntensity",
  "etsComplianceLiability",
  "accruedCarbonProvision",
  "ebitdaForCarbon",
  "cbamBorderLiability",
]);

const DISTINCTIVE_CARBON_ANCHORS = new Set<FieldKey>([
  "scope1EmissionsTonnes",
  "scope2EmissionsTonnes",
  "scope12EmissionsTonnes",
  "totalGhgEmissionsTonnes",
  "verifiedEtsEmissionsTonnes",
  "freeEtsAllocationTonnes",
  "netAllowanceDeficitTonnes",
  "etsComplianceLiability",
  "accruedCarbonProvision",
  "cbamBorderLiability",
  "retiredOffsetsTonnes",
]);

const CORE_CARBON_ANCHORS = new Set<FieldKey>([
  ...DISTINCTIVE_CARBON_ANCHORS,
  "scope3EmissionsTonnes",
  "complianceCarbonPrice",
  "hedgedAllowancesTonnes",
  "etsHedgeCoveragePct",
  "netReportedEmissionsTonnes",
  "offsetReliancePct",
  "carbonRemovalSharePct",
  "verifiedRegistrySharePct",
]);

const EXPLICIT_CARBON_SHEET_RE =
  /(?:^|[_\s\-/])(?:carbon|eu[\s_-]*ets|uk[\s_-]*ets|ets[\s_-]*(?:compliance|liability|allowances?|schedule)?|ghg|emissions?|sbti|net[\s_-]*zero|cbam|vcm|ifrs[\s_-]*s2)(?:$|[_\s\-/])/i;

const NON_CARBON_EXCLUSION_RE =
  /(?:^|[\s_\-/(\[])(?:saas|arr\b|eetc|aircraft[\s_-]*abs|railcar|ppp[\s_-]*concession|availability[\s_-]*payment|sub[\s_-]*line|subscription[\s_-]*line|borrowing[\s_-]*base|trade[\s_-]*finance|factoring|forfaiting|basel|cet1|solvency|asc[\s_-]*715|pbo\b|reit\b|cmbs|rmbs|clo[\s_-]*waterfall|income[\s_-]*statement|p&l|project[\s_-]*budget|capex[\s_-]*budget|nav[\s_-]*lending|lp[\s_-]*roster)(?:$|[\s_\-/)\]])/i;

const CURRENCY_SYM_MAP: Record<string, string> = {
  $: "USD", "US$": "USD", USD: "USD", "€": "EUR", EUR: "EUR", "£": "GBP", GBP: "GBP", "¥": "JPY", JPY: "JPY",
  CHF: "CHF", "C$": "CAD", CAD: "CAD", "A$": "AUD", AUD: "AUD", "NZ$": "NZD", NZD: "NZD", "S$": "SGD", SGD: "SGD",
  "HK$": "HKD", HKD: "HKD", "₹": "INR", INR: "INR", "₩": "KRW", KRW: "KRW", CNY: "CNY", SEK: "SEK", NOK: "NOK",
  DKK: "DKK", ZAR: "ZAR", "R$": "BRL", BRL: "BRL", "MX$": "MXN", MXN: "MXN", "NT$": "TWD", TWD: "TWD", PLN: "PLN",
  AED: "AED", SAR: "SAR",
};

const ROW_MONEY_EXACT_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK|R|MX|NT)\$|USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\s*\)/i;
const ROW_MONEY_BILLION_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK)\$|USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|INR|CNY)?\s*(?:b|bn|billions?)\s*\)|\b(?:in\s+)?billions?\b|[$€£¥]\s*B\b/i;
const ROW_MONEY_MILLION_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK)\$|USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|INR|CNY)?\s*(?:m|mm|mn|millions?)\s*\)|\b(?:in\s+)?millions?\b|[$€£¥]\s*(?:M|MM|MN)\b/i;
const ROW_MONEY_THOUSAND_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK)\$|USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|INR|CNY)?\s*(?:k|thousands?|\'000|000s?)\s*\)|\b(?:in\s+)?thousands?\b|[$€£¥]\s*K\b/i;
const NON_MONEY_QUANTITY_SCALE_RE = /\b(?:millions?|billions?|thousands?)\s+of\s+(?:tonnes?|metric\s+tons?|tons?|tco2e?|emissions?|credits?|allowances?|units?|shares?|barrels?)\b/i;
const INTENSITY_PER_MONEY_RE = /\b(?:t\s*co2e?|tonnes?|kg\s*co2e?)\s*\/\s*(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK)\$|USD|EUR|GBP|JPY|CAD|AUD|CHF)?\s*(?:m|mm|mn|b|bn|k)\b/i;

const TONNE_SCALE_MT_RE = /\(\s*(?:mt\s*co2e?|mt|million\s+(?:metric\s+)?tonnes?|mmt)\s*\)|\b(?:mt\s*co2e?|million\s+(?:metric\s+)?tonnes?)\b/i;
const TONNE_SCALE_KT_RE = /\(\s*(?:kt\s*co2e?|kt|thousand\s+(?:metric\s+)?tonnes?|'000\s*t(?:\s*co2e?)?)\s*\)|\b(?:kt\s*co2e?|thousand\s+(?:metric\s+)?tonnes?)\b/i;
const TONNE_SCALE_EXACT_RE = /\(\s*(?:t\s*co2e?|(?:metric\s+)?tonnes?|metric\s+tons?|euas?|ukas?|ccas?|allowances?|credits?)\s*\)/i;

function normalizeSubscripts(s: string): string {
  return s.replace(/\u2082/g, "2");
}

function detectMoneyScaleMultiplier(label: string, fallbackBanner: number): number {
  const norm = normalizeSubscripts(label);
  if (NON_MONEY_QUANTITY_SCALE_RE.test(norm) || INTENSITY_PER_MONEY_RE.test(norm)) return fallbackBanner;
  if (ROW_MONEY_BILLION_RE.test(norm)) return 1_000_000_000;
  if (ROW_MONEY_MILLION_RE.test(norm)) return 1_000_000;
  if (ROW_MONEY_THOUSAND_RE.test(norm)) return 1_000;
  if (ROW_MONEY_EXACT_RE.test(norm)) return 1;
  return fallbackBanner;
}

function detectTonneScaleMultiplier(label: string, fallbackTonneBanner: number): number {
  const norm = normalizeSubscripts(label);
  if (TONNE_SCALE_MT_RE.test(norm)) return 1_000_000;
  if (TONNE_SCALE_KT_RE.test(norm)) return 1_000;
  if (TONNE_SCALE_EXACT_RE.test(norm)) return 1;
  return fallbackTonneBanner;
}

function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  const codeM = text.match(/\b(USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\b/);
  if (codeM) return codeM[1]!.toUpperCase();
  if (/US\$/.test(text)) return "USD";
  if (/NZ\$/.test(text)) return "NZD";
  if (/HK\$/.test(text)) return "HKD";
  if (/C\$/.test(text)) return "CAD";
  if (/A\$/.test(text)) return "AUD";
  if (/S\$/.test(text)) return "SGD";
  if (/€/.test(text)) return "EUR";
  if (/£/.test(text)) return "GBP";
  if (/¥/.test(text)) return "JPY";
  if (/₹/.test(text)) return "INR";
  if (/\$/.test(text)) return "USD";
  return undefined;
}

function detectCurrencyFromNumFmt(nf?: string): string | undefined {
  if (!nf) return undefined;
  const bracketM = nf.match(/\[\$([^\-\]]+)/);
  if (bracketM) {
    const sym = bracketM[1]!.trim();
    if (CURRENCY_SYM_MAP[sym]) return CURRENCY_SYM_MAP[sym];
    if (sym === "$") return "USD";
  }
  const codeM = nf.match(/"(USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)"/);
  if (codeM) return codeM[1]!;
  if (/€/.test(nf)) return "EUR";
  if (/£/.test(nf)) return "GBP";
  if (/¥/.test(nf)) return "JPY";
  if (/\$/.test(nf)) return "USD";
  return undefined;
}

function isPercentFormat(nf?: string): boolean {
  if (!nf) return false;
  return /%/.test(nf.replace(/"[^"]*"/g, ""));
}

function colIndexToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const rem = (c - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out;
}

function normalizeLabel(raw: string): string {
  return normalizeSubscripts(raw)
    .replace(/[\x00-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

function getCellText(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "string") return v.trim();
  if (typeof v === "number" && Number.isFinite(v)) return String(v);
  return "";
}

function cellHasError(cell: XlsxCellModel | undefined): string | null {
  if (!cell) return null;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "string" && /^#(?:DIV\/0!|N\/A|VALUE!|REF!|NAME\?|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA)$/.test(v.trim())) {
    return v.trim();
  }
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#EVAL_ERROR!";
  return null;
}

interface ParsedCellVal {
  value: number;
  isPercent: boolean;
  isBps: boolean;
  isMultiple: boolean;
  isYears: boolean;
  isDays: boolean;
  hasExplicitScale: boolean;
  hasCurrencySymbol: boolean;
  isZeroDash: boolean;
}

function getParsedCellVal(cell: XlsxCellModel | undefined): ParsedCellVal | null {
  if (!cell || cellHasError(cell)) return null;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return {
      value: v,
      isPercent: false,
      isBps: Boolean(cell.isBpsFmt),
      isMultiple: false,
      isYears: false,
      isDays: false,
      hasExplicitScale: Boolean(cell.inlineSuffixScaled),
      hasCurrencySymbol: false,
      isZeroDash: Boolean(cell.isZeroDash),
    };
  }
  if (typeof v === "string") {
    const trimmed = v.trim();
    if (!trimmed) return null;
    if (/^[—–\-]+$/.test(trimmed)) {
      return {
        value: 0,
        isPercent: false,
        isBps: false,
        isMultiple: false,
        isYears: false,
        isDays: false,
        hasExplicitScale: false,
        hasCurrencySymbol: false,
        isZeroDash: true,
      };
    }
    if (/^(?:n\/a|na|tbd|none|nil|nm|n\.m\.)$/i.test(trimmed)) return null;
    const normTrimmed = normalizeSubscripts(trimmed);
    const isBps = /\bbps\s*$/i.test(normTrimmed);
    const isMult = /\bx\s*$/i.test(normTrimmed) || /\d\s*x\s*$/i.test(normTrimmed);
    const isYrs = /\b(?:yrs?|years?)\s*$/i.test(normTrimmed);
    const isDays = /\b(?:days?)\s*$/i.test(normTrimmed);
    const hasCurr = /[$€£¥₹₩]|(?:US|C|A|NZ|S|HK)\$|\b(?:USD|EUR|GBP|JPY|CAD|AUD|CHF|SGD|INR)\b/.test(normTrimmed);
    const inlineTonneScale =
      /\bmt\s*co2e?\s*$/i.test(normTrimmed) || /\bmmt\s*$/i.test(normTrimmed)
        ? 1_000_000
        : /\bkt\s*co2e?\s*$/i.test(normTrimmed)
          ? 1_000
          : 1;
    const stripped = normTrimmed
      .replace(/\s*(?:mt\s*co2e?|kt\s*co2e?|t\s*co2e?|mmt|(?:metric\s+)?tonnes?|euas?|ukas?|ccas?|\/t(?:\s*co2e?)?|x|yrs?|years?|days?|bps)\s*$/i, "")
      .trim();
    const p = parseFinancialNumber(stripped);
    if (!p) return null;
    const scaledVal = (Number(p.valueMicro) / 1_000_000) * (p.scaleMultiplier > 1n ? 1 : inlineTonneScale);
    return {
      value: scaledVal,
      isPercent: p.isPercent,
      isBps,
      isMultiple: isMult,
      isYears: isYrs,
      isDays: isDays,
      hasExplicitScale: p.scaleMultiplier > 1n || inlineTonneScale > 1,
      hasCurrencySymbol: hasCurr,
      isZeroDash: p.isZeroDash,
    };
  }
  return null;
}

export function formatCarbonMoney(val: number | undefined, currency = "EUR"): string {
  if (val === undefined || !Number.isFinite(val)) return "—";
  const sym = currency === "EUR" ? "€" : currency === "GBP" ? "£" : currency === "JPY" ? "¥" : "$";
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1_000_000_000) return `${sign}${sym}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${sym}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${sym}${(abs / 1_000).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(0)}`;
}

export function formatTonnes(val: number | undefined): string {
  if (val === undefined || !Number.isFinite(val)) return "—";
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1_000_000) return `${sign}${(abs / 1_000_000).toFixed(2)}Mt`;
  if (abs >= 1_000) return `${sign}${(abs / 1_000).toFixed(1)}kt`;
  return `${sign}${abs.toFixed(0)}t`;
}

interface FieldRule {
  key: FieldKey;
  score: number;
  re: RegExp;
  anti?: RegExp;
}

const FIELD_RULES: FieldRule[] = [
  // 1. GHG Emissions Inventory
  {
    key: "scope1EmissionsTonnes",
    score: 13,
    re: /\bscope\s*1\b.*\b(?:emissions?|ghg|carbon|co2e?|direct|tonnes?|t\s*co2e?|mt\s*co2e?|kt\s*co2e?)\b|\b(?:verified|direct|ghg|carbon)\s+scope\s*1\b/i,
    anti: /%|\b(?:scope\s*2|scope\s*3|1\s*\+\s*2|1\s*&\s*2|1\s*and\s*2|intensity|pct|percent|reduction|cost|liability|price|contract|phase|budget|capex|headcount|prep|mechanical|contingency|audit\s+scope)\b/i,
  },
  {
    key: "scope2EmissionsTonnes",
    score: 13,
    re: /\bscope\s*2\b.*\b(?:emissions?|ghg|carbon|co2e?|indirect|market[\s-]*based|location[\s-]*based|tonnes?|t\s*co2e?|mt\s*co2e?|kt\s*co2e?)\b|\b(?:indirect|market[\s-]*based|location[\s-]*based|ghg|carbon)\s+scope\s*2\b/i,
    anti: /%|\b(?:scope\s*1|scope\s*3|1\s*\+\s*2|1\s*&\s*2|intensity|pct|percent|reduction|cost|liability|price|contract|phase|budget|capex|headcount|prep|mechanical|contingency|audit\s+scope)\b/i,
  },
  {
    key: "scope12EmissionsTonnes",
    score: 14,
    re: /\b(?:scope\s*1\s*(?:\+|&|and)\s*2|operational\s+ghg)\s*(?:emissions?|footprint)?\b/i,
    anti: /%|\b(?:scope\s*3|intensity|pct|percent|reduction|prior|previous|baseline|cost|liability|contract|phase|budget|capex|headcount)\b/i,
  },
  {
    key: "scope3EmissionsTonnes",
    score: 13,
    re: /\bscope\s*3\b.*\b(?:emissions?|ghg|carbon|co2e?|value[\s-]*chain|indirect|upstream|downstream|tonnes?|t\s*co2e?|mt\s*co2e?|kt\s*co2e?)\b|\b(?:value[\s-]*chain|upstream|downstream|ghg|carbon)\s+scope\s*3\b/i,
    anti: /%|\b(?:scope\s*1|scope\s*2|intensity|pct|percent|reduction|cost|liability|contract|phase|budget|capex|headcount|prep|mechanical|contingency|audit\s+scope)\b/i,
  },
  {
    key: "totalGhgEmissionsTonnes",
    score: 14,
    re: /\b(?:total\s+(?:gross\s+)?(?:ghg|carbon)\s+(?:emissions?|footprint)|gross\s+(?:ghg|carbon)\s+emissions?|total\s+scope\s*1\s*,?\s*2\s*(?:&|and|\+)\s*3)\b/i,
    anti: /%|\b(?:net|prior|previous|baseline|intensity|pct|percent|reduction|cost|liability|ets|verified)\b/i,
  },
  {
    key: "priorYearEmissionsTonnes",
    score: 12,
    re: /\b(?:prior[\s-]*year|previous[\s-]*year|baseline)\s+(?:ghg|carbon|scope\s*1\s*(?:\+|&|and)\s*2|total)?\s*emissions?\b/i,
    anti: /%|\b(?:pct|percent|reduction|intensity|cost)\b/i,
  },
  {
    key: "yoyReductionPct",
    score: 13,
    re: /\b(?:yoy|annual|year[\s-]*over[\s-]*year)\s+(?:ghg|carbon|emissions?)\s+reduction(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:target|sbti\s+target|required|minimum)\b/i,
  },
  {
    key: "revenueForIntensity",
    score: 11,
    re: /\b(?:total\s+revenue|corporate\s+revenue|consolidated\s+revenue|revenue\s+for\s+carbon\s+intensity)\b/i,
    anti: /%|\b(?:intensity|growth|margin|per|pct|percent)\b/i,
  },
  {
    key: "carbonIntensityPerM",
    score: 13,
    re: /\b(?:carbon|ghg|emissions?)\s+intensity\b/i,
    anti: /%|\b(?:reduction|change|target|pct|percent)\b/i,
  },

  // 2. ETS Compliance & CBAM Liability
  {
    key: "verifiedEtsEmissionsTonnes",
    score: 14,
    re: /\b(?:verified\s+(?:(?:eu|uk)\s+)?(?:ets|cca|rggi)\s+(?:regulated\s+)?emissions?|ets[\s-]*(?:regulated|covered)\s+emissions?|regulated\s+ets\s+emissions?|verified\s+(?:ghg|ets)\s+emissions?)\b/i,
    anti: /%|\b(?:free|allocation|deficit|surplus|cost|liability|price|pct|percent)\b/i,
  },
  {
    key: "freeEtsAllocationTonnes",
    score: 14,
    re: /\b(?:free\s+(?:(?:eu|uk)\s+)?ets\s+allocations?|free\s+carbon\s+allowances?|allocated\s+free\s+allowances?|free\s+allocations?)\b/i,
    anti: /%|\b(?:coverage|ratio|share|pct|percent|cost|value)\b/i,
  },
  {
    key: "bankedAllowancesTonnes",
    score: 13,
    re: /\b(?:banked\s+(?:carryover\s+)?(?:ets\s+)?allowances?|carryover\s+(?:ets\s+)?allowances?|surplus\s+banked\s+allowances?)\b/i,
    anti: /%|\b(?:cost|value|pct|percent)\b/i,
  },
  {
    key: "netAllowanceDeficitTonnes",
    score: 14,
    re: /\b(?:net\s+(?:ets\s+)?allowance\s+(?:deficit|shortfall|position)|ets\s+(?:allowance\s+)?(?:deficit|shortfall)|net\s+compliance\s+deficit)\b/i,
    anti: /%|\b(?:cost|liability|price|pct|percent|hedged)\b/i,
  },
  {
    key: "freeAllocationCoveragePct",
    score: 13,
    re: /\bfree\s+allocation\s+(?:coverage|ratio|share)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
  },
  {
    key: "complianceCarbonPrice",
    score: 13,
    re: /\b(?:compliance\s+carbon\s+price|(?:eu|uk)\s*ets\s+(?:allowance\s+|futures?\s+|spot\s+)?price|(?:eua|uka|cca|rggi)\s+(?:spot\s+|futures?\s+)?price|ets\s+carbon\s+price|carbon\s+price\s*\()/i,
    anti: /%|\b(?:origin|foreign|domestic|cbam\s+origin|shadow|internal|breakeven|pct|percent)\b/i,
  },
  {
    key: "etsComplianceLiability",
    score: 14,
    re: /\b(?:ets\s+(?:cash\s+)?compliance\s+(?:liability|cost)|total\s+(?:ets\s+)?carbon\s+compliance\s+(?:cost|liability)|cash\s+carbon\s+compliance\s+cost)\b/i,
    anti: /%|\b(?:ebitda|margin|pct|percent|provision|accrued|cbam)\b/i,
  },
  {
    key: "hedgedAllowancesTonnes",
    score: 13,
    re: /\b(?:hedged\s+(?:ets\s+)?allowances?|forward\s+hedged\s+allowances?|eua\s+hedged\s+volume)\b/i,
    anti: /%|\b(?:coverage|ratio|pct|percent|cost|value)\b/i,
  },
  {
    key: "etsHedgeCoveragePct",
    score: 13,
    re: /\b(?:ets\s+hedge\s+(?:coverage|ratio)|allowance\s+hedge\s+(?:coverage|ratio)|carbon\s+hedge\s+coverage)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|policy|target)\b/i,
  },
  {
    key: "accruedCarbonProvision",
    score: 13,
    re: /\b(?:accrued\s+carbon\s+(?:liability\s+)?provision|ias\s*37\s+carbon\s+provision|ifrs\s*s2\s+carbon\s+(?:liability|provision)|ifric\s*3\s+(?:carbon\s+)?(?:liability|provision)|balance\s+sheet\s+carbon\s+(?:liability|provision)|ets\s+liability\s+provision)\b/i,
    anti: /%|\b(?:pct|percent|ebitda)\b/i,
  },
  {
    key: "ebitdaForCarbon",
    score: 11,
    re: /\b(?:adjusted\s+ebitda|consolidated\s+ebitda|operating\s+ebitda|ebitda)\b/i,
    anti: /%|\b(?:margin|impact|carbon\s+cost|pct|percent|multiple|x\b)\b/i,
  },
  {
    key: "carbonCostEbitdaPct",
    score: 13,
    re: /\b(?:carbon\s+cost\s*(?:%|\/|to|as\s*%\s*of)\s*ebitda|carbon\s+(?:cost\s+)?ebitda\s+(?:impact|margin\s+impact))(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
  },
  {
    key: "cbamImportTonnes",
    score: 13,
    re: /\b(?:cbam\s+(?:covered\s+)?import\s+(?:emissions?|tonnes?)|cbam\s+embedded\s+emissions?)\b/i,
    anti: /%|\b(?:cost|liability|price|tax|pct|percent)\b/i,
  },
  {
    key: "cbamOriginCarbonPrice",
    score: 13,
    re: /\b(?:cbam\s+origin\s+carbon\s+price|origin\s+(?:country\s+)?carbon\s+price|foreign\s+carbon\s+price\s+paid)\b/i,
  },
  {
    key: "cbamBorderLiability",
    score: 14,
    re: /\b(?:cbam\s+(?:border\s+)?(?:tax\s+)?(?:liability|exposure|cost)|cbam\s+(?:tax|certificate\s+cost|certificates?\s+liability)|carbon\s+border\s+adjustment\s+liability)\b/i,
    anti: /%|\b(?:pct|percent|tonnes?)\b/i,
  },

  // 3. VCM Offsets & Net-Zero Integrity
  {
    key: "retiredOffsetsTonnes",
    score: 13,
    re: /\b(?:retired\s+(?:vcm\s+|high[\s-]*integrity\s+)?(?:carbon\s+)?offsets?|carbon\s+credits?\s+retired|vcm\s+credits?\s+retired|offsets?\s+retired)\b/i,
    anti: /%|\b(?:reliance|share|mix|pct|percent|cost|price|verified\s+registry)\b/i,
  },
  {
    key: "netReportedEmissionsTonnes",
    score: 13,
    re: /\b(?:net\s+reported\s+(?:ghg|carbon)\s+emissions?|net\s+(?:ghg|carbon)\s+emissions?\s+after\s+offsets?|residual\s+net\s+emissions?)\b/i,
    anti: /%|\b(?:pct|percent|reduction|intensity|deficit)\b/i,
  },
  {
    key: "offsetReliancePct",
    score: 13,
    re: /\b(?:offset\s+reliance|vcm\s+offset\s+(?:share|reliance)|offsets?\s+as\s*%\s*of\s*gross)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:cap|max|limit|sbti\s+limit)\b/i,
  },
  {
    key: "carbonRemovalSharePct",
    score: 13,
    re: /\b(?:carbon\s+removal\s+(?:share|mix|pct)|removal\s+credits?\s+(?:share|mix))(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|target)\b/i,
  },
  {
    key: "verifiedRegistrySharePct",
    score: 13,
    re: /\b(?:vcm\s+registry\s+verification\s*(?:rate|share)?|verified\s+registry\s+(?:credits?\s+)?(?:rate|share))(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|target)\b/i,
  },
];

function matchFieldKey(rawLabel: string): { key: FieldKey; score: number } | null {
  const lbl = normalizeLabel(rawLabel);
  if (!lbl) return null;
  let best: { key: FieldKey; score: number } | null = null;
  for (const r of FIELD_RULES) {
    if (r.anti && r.anti.test(lbl)) continue;
    if (r.re.test(lbl)) {
      if (!best || r.score > best.score) best = { key: r.key, score: r.score };
    }
  }
  return best;
}

const FAC_SUBTOTAL_SKIP_RE = /(?:\bsub[\s-]*totals?\b|^(?:eu\s*ets|uk\s*ets|cca|rggi|region|segment)\b.*\btotals?\b|^total\s+(?:eu\s*ets|uk\s*ets|cca|rggi)\b)/i;
const FAC_TOTAL_STOP_RE = /^(?:grand\s+total|consolidated\s+total|totals?|total\s+(?:facilities|installations?|plants?|sites?|ets(?:\s+schedule)?|(?:eu|uk)\s*ets|cca|rggi|emissions?|compliance|portfolio)|all\s+facilities|aggregate\s+total)(?:\s*[:\-–—]|\s*\(.*\))?$/i;

interface FacilityFooting {
  sheet: string;
  tableIdx: number;
  start: number;
  end: number;
  verified?: ExtractedField;
  freeAlloc?: ExtractedField;
  netDeficit?: ExtractedField;
  cost?: ExtractedField;
}

function parseSheetFieldsAndFacilities(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  facilities: CarbonFacilityRow[],
  footings: FacilityFooting[],
  tableCounter: { next: number },
): void {
  let maxRow = 0;
  let maxCol = 0;
  const rowNonEmptyCounts = new Map<number, number>();
  const rowHasNumericCol2Plus = new Set<number>();
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    if (getCellText(cell)) rowNonEmptyCounts.set(cell.row, (rowNonEmptyCounts.get(cell.row) ?? 0) + 1);
    if (cell.col >= 2 && getParsedCellVal(cell)) rowHasNumericCol2Plus.add(cell.row);
  }
  if (maxRow === 0 || maxCol === 0) return;

  const occupiedCells = new Set<string>();
  const markRangeOccupied = (rowIdx: number, startCol: number, endCol: number) => {
    for (let cc = startCol; cc <= endCol; cc++) occupiedCells.add(`${rowIdx},${cc}`);
  };

  const parseFacHeaderBlocks = (rowIdx: number) => {
    type Cand = {
      startCol: number;
      endCol: number;
      fac?: number;
      scheme?: number;
      ver?: number;
      free?: number;
      def?: number;
      price?: number;
      cost?: number;
      hedge?: number;
      status?: number;
    };
    const blocks: Cand[] = [];
    let cur: Cand = { startCol: 1, endCol: 1 };
    const flush = () => {
      if (cur.fac !== undefined && cur.ver !== undefined && (cur.free !== undefined || cur.def !== undefined || cur.cost !== undefined)) {
        blocks.push(cur);
      }
    };
    for (let c = 1; c <= maxCol; c++) {
      const txt = getCellText(sheet.cells.get(`${colIndexToLetter(c)}${rowIdx}`));
      if (!txt) {
        if (cur.fac !== undefined || cur.ver !== undefined) {
          flush();
          cur = { startCol: c + 1, endCol: c + 1 };
        }
        continue;
      }
      const h = normalizeLabel(txt);
      if (!h) continue;
      const isFacHdr = /\b(?:facility|plant|installation|site|jurisdiction|asset)\b/i.test(h) && !/\b(?:scheme|status|price|cost|emissions?|deficit)\b/i.test(h);
      if (isFacHdr && cur.fac !== undefined) {
        flush();
        cur = { startCol: c, endCol: c };
      }
      if (cur.fac === undefined && cur.ver === undefined) cur.startCol = c;
      cur.endCol = c;
      if (cur.fac === undefined && isFacHdr) cur.fac = c;
      else if (cur.scheme === undefined && /\b(?:ets\s+scheme|scheme|regime|registry|program)\b/i.test(h)) cur.scheme = c;
      else if (cur.ver === undefined && /\b(?:verified|regulated|ets)\s+emissions?\b/i.test(h) && !/\b(?:free|deficit|cost|price|%)\b/i.test(h)) cur.ver = c;
      else if (cur.free === undefined && /\b(?:free\s+allocation|free\s+allowances?)\b/i.test(h) && !/%|\bpct\b/i.test(h)) cur.free = c;
      else if (cur.def === undefined && /\b(?:net\s+deficit|allowance\s+deficit|shortfall|net\s+position)\b/i.test(h) && !/\b(?:cost|price|%)\b/i.test(h)) cur.def = c;
      else if (cur.price === undefined && /\b(?:carbon\s+price|eua\s+price|price\s*\/|unit\s+price)\b/i.test(h)) cur.price = c;
      else if (cur.cost === undefined && /\b(?:compliance\s+cost|compliance\s+liability|ets\s+cost|carbon\s+cost)\b/i.test(h) && !/%|\bpct\b/i.test(h)) cur.cost = c;
      else if (cur.hedge === undefined && /\b(?:hedged|hedge\s+cov|hedge\s+%)\b/i.test(h)) cur.hedge = c;
      else if (cur.status === undefined && /\b(?:status|compliance\s+status)\b/i.test(h)) cur.status = c;
    }
    flush();
    return blocks;
  };

  let firstSchedRow = Infinity;
  for (let r = 1; r <= maxRow; r++) {
    if (parseFacHeaderBlocks(r).length > 0) {
      firstSchedRow = r;
      break;
    }
  }

  let moneyBannerScale = 1;
  let tonneBannerScale = 1;
  for (const cell of sheet.cells.values()) {
    if (cell.row <= 6 && cell.row < firstSchedRow) {
      if (rowHasNumericCol2Plus.has(cell.row)) continue;
      const cnt = rowNonEmptyCounts.get(cell.row) ?? 0;
      if (cnt >= 3 && cell.row > 1) continue;
      const txt = getCellText(cell);
      if (txt) {
        const normTxt = normalizeSubscripts(txt);
        const isNonMoneyBanner = NON_MONEY_QUANTITY_SCALE_RE.test(normTxt) || INTENSITY_PER_MONEY_RE.test(normTxt);
        const ms = isNonMoneyBanner ? 1 : Math.max(Number(detectScaleBanner(normTxt)) || 1, detectMoneyScaleMultiplier(normTxt, 1));
        if (ms > moneyBannerScale) moneyBannerScale = ms;
        const ts = detectTonneScaleMultiplier(normTxt, 1);
        if (ts > tonneBannerScale) tonneBannerScale = ts;
      }
    }
  }

  let rScan = 1;
  while (rScan <= maxRow) {
    const blocks = parseFacHeaderBlocks(rScan);
    if (blocks.length > 0) {
      let maxEndRow = rScan;
      for (const cand of blocks) {
        if (cand.fac === undefined) continue;
        markRangeOccupied(rScan, cand.startCol, cand.endCol);
        const start = facilities.length;
        const curTableIdx = tableCounter.next;
        const hdrMoneyScale = (col?: number) => {
          if (col === undefined) return moneyBannerScale;
          return detectMoneyScaleMultiplier(getCellText(sheet.cells.get(`${colIndexToLetter(col)}${rScan}`)), moneyBannerScale);
        };
        const hdrTonneScale = (col?: number) => {
          if (col === undefined) return tonneBannerScale;
          return detectTonneScaleMultiplier(getCellText(sheet.cells.get(`${colIndexToLetter(col)}${rScan}`)), tonneBannerScale);
        };
        const verScale = hdrTonneScale(cand.ver);
        const freeScale = hdrTonneScale(cand.free);
        const defScale = hdrTonneScale(cand.def);
        const costScale = hdrMoneyScale(cand.cost);
        const hedgeHdrHasPct = cand.hedge !== undefined && /%|\bpct\b|\bpercent/i.test(getCellText(sheet.cells.get(`${colIndexToLetter(cand.hedge)}${rScan}`)));

        let totVer: ExtractedField | undefined;
        let totFree: ExtractedField | undefined;
        let totDef: ExtractedField | undefined;
        let totCost: ExtractedField | undefined;
        let rr = rScan + 1;
        for (; rr <= maxRow; rr++) {
          const overlapHdr = parseFacHeaderBlocks(rr).some((b) => !(b.endCol < cand.startCol || b.startCol > cand.endCol));
          if (overlapHdr) { rr--; break; }
          const rawFac = getCellText(sheet.cells.get(`${colIndexToLetter(cand.fac)}${rr}`));
          if (!rawFac) {
            let anyIn = false;
            for (let cc = cand.startCol; cc <= cand.endCol; cc++) {
              if (getCellText(sheet.cells.get(`${colIndexToLetter(cc)}${rr}`))) { anyIn = true; break; }
            }
            if (!anyIn) break;
            continue;
          }
          markRangeOccupied(rr, cand.startCol, cand.endCol);
          const hasNextFacilityRow =
            rr < maxRow &&
            Boolean(getCellText(sheet.cells.get(`${colIndexToLetter(cand.fac)}${rr + 1}`))) &&
            !parseFacHeaderBlocks(rr + 1).some((b) => !(b.endCol < cand.startCol || b.startCol > cand.endCol));
          if (FAC_SUBTOTAL_SKIP_RE.test(rawFac) && (!FAC_TOTAL_STOP_RE.test(rawFac) || hasNextFacilityRow)) continue;

          const readScaled = (col: number | undefined, colScale: number): { val: number; ref: CarbonEtsCellRef } | undefined => {
            if (col === undefined) return undefined;
            const addr = `${colIndexToLetter(col)}${rr}`;
            const cell = sheet.cells.get(addr);
            const p = getParsedCellVal(cell);
            if (!p || p.isPercent || p.isBps || isPercentFormat(cell?.numFmt) || p.isMultiple) return undefined;
            const sc = p.hasExplicitScale ? 1 : colScale;
            return { val: p.value * sc, ref: { sheet: sheet.name, address: addr, label: rawFac, sourceKind: "xlsx" } };
          };
          const readPrice = (col: number | undefined): number | undefined => {
            if (col === undefined) return undefined;
            const cell = sheet.cells.get(`${colIndexToLetter(col)}${rr}`);
            const p = getParsedCellVal(cell);
            if (!p || p.isZeroDash || p.isPercent || p.isBps || p.isMultiple) return undefined;
            return p.value;
          };
          const readPct = (col: number | undefined, hdrHasPct: boolean): number | undefined => {
            if (col === undefined) return undefined;
            const cell = sheet.cells.get(`${colIndexToLetter(col)}${rr}`);
            const p = getParsedCellVal(cell);
            if (!p || p.isZeroDash || p.isMultiple) return undefined;
            if (p.isBps) return p.value / 100;
            if (p.isPercent) return p.value;
            if (isPercentFormat(cell?.numFmt)) return p.value * 100;
            if (!hdrHasPct && p.value !== 0 && Math.abs(p.value) <= 1.0) return p.value * 100;
            return p.value;
          };

          if (FAC_TOTAL_STOP_RE.test(rawFac)) {
            const vM = readScaled(cand.ver, verScale);
            const fM = readScaled(cand.free, freeScale);
            const dM = readScaled(cand.def, defScale);
            const cM = readScaled(cand.cost, costScale);
            if (vM) totVer = { value: vM.val, ref: vM.ref, score: 10 };
            if (fM) totFree = { value: fM.val, ref: fM.ref, score: 10 };
            if (dM) totDef = { value: dM.val, ref: dM.ref, score: 10 };
            if (cM) totCost = { value: cM.val, ref: cM.ref, score: 10 };
            break;
          }

          const vM = readScaled(cand.ver, verScale);
          const fM = readScaled(cand.free, freeScale);
          const dM = readScaled(cand.def, defScale);
          const cM = readScaled(cand.cost, costScale);
          const pr = readPrice(cand.price);
          const hg = readPct(cand.hedge, hedgeHdrHasPct);
          const schemeTxt = cand.scheme !== undefined ? normalizeLabel(getCellText(sheet.cells.get(`${colIndexToLetter(cand.scheme)}${rr}`))) : undefined;
          const statusTxt = cand.status !== undefined ? normalizeLabel(getCellText(sheet.cells.get(`${colIndexToLetter(cand.status)}${rr}`))) : undefined;

          if (vM || dM || cM) {
            facilities.push({
              facilityName: normalizeLabel(rawFac),
              row: rr,
              tableIdx: curTableIdx,
              etsScheme: schemeTxt || undefined,
              verifiedEmissionsTonnes: vM?.val,
              freeAllocationTonnes: fM?.val,
              netDeficitTonnes: dM?.val,
              carbonPricePerTonne: pr,
              complianceCost: cM?.val,
              hedgedPct: hg,
              status: statusTxt || undefined,
              refs: {
                verifiedEmissionsTonnes: vM?.ref,
                freeAllocationTonnes: fM?.ref,
                netDeficitTonnes: dM?.ref,
                complianceCost: cM?.ref,
              },
            });
          }
        }
        if (facilities.length > start) {
          tableCounter.next++;
          if (totVer || totFree || totDef || totCost) {
            footings.push({
              sheet: sheet.name,
              tableIdx: curTableIdx,
              start,
              end: facilities.length,
              verified: totVer,
              freeAlloc: totFree,
              netDeficit: totDef,
              cost: totCost,
            });
          }
        }
        if (rr > maxEndRow) maxEndRow = rr;
      }
      rScan = maxEndRow + 1;
      continue;
    }
    rScan++;
  }

  // Key-value column selection (up to row 12, skipping Variance/Covenant/Projected cols)
  let bestCol: number | undefined;
  let bestColScore = -Infinity;
  const projectedCols = new Set<number>();
  const varianceCols = new Set<number>();
  for (let r = 1; r <= Math.min(12, maxRow); r++) {
    for (let c = 2; c <= maxCol; c++) {
      if (occupiedCells.has(`${r},${c}`)) continue;
      const h = normalizeLabel(getCellText(sheet.cells.get(`${colIndexToLetter(c)}${r}`)));
      if (!h) continue;
      if (/\b(?:variance|delta|diff(?:erence)?|chg|change|covenant|limit|threshold|target|notes?)\b/i.test(h)) {
        varianceCols.add(c);
        continue;
      }
      if (/\b(?:projected|forecast|budget|plan|pro\s+forma|stress|prior)\b/i.test(h)) {
        projectedCols.add(c);
        continue;
      }
      let score = 0;
      const yrM = h.match(/\b(20\d{2})\b/);
      if (yrM) score += Number(yrM[1]) * 10;
      if (/\b(?:actual|current|reported|verified|as\s+of|latest|fy|q[1-4])\b/i.test(h)) score += 500;
      if (score > bestColScore) {
        bestColScore = score;
        bestCol = c;
      }
    }
  }

  for (let r = 1; r <= maxRow; r++) {
    let labelCol: number | undefined;
    let labelTxt = "";
    for (let c = 1; c <= Math.min(3, maxCol); c++) {
      if (occupiedCells.has(`${r},${c}`)) continue;
      const txt = getCellText(sheet.cells.get(`${colIndexToLetter(c)}${r}`));
      if (txt && /[A-Za-z]/.test(txt)) {
        labelCol = c;
        labelTxt = txt;
        break;
      }
    }
    if (!labelTxt || labelCol === undefined) continue;
    const matched = matchFieldKey(labelTxt);
    if (!matched) continue;

    const candidateCols: number[] = [];
    if (bestCol !== undefined && bestCol > labelCol && !occupiedCells.has(`${r},${bestCol}`)) candidateCols.push(bestCol);
    for (let c = maxCol; c > labelCol; c--) {
      if (c === bestCol || projectedCols.has(c) || varianceCols.has(c) || occupiedCells.has(`${r},${c}`)) continue;
      candidateCols.push(c);
    }
    if (candidateCols.length === 0) {
      for (let c = maxCol; c > labelCol; c--) {
        if ((projectedCols.has(c) || varianceCols.has(c)) && !occupiedCells.has(`${r},${c}`)) candidateCols.push(c);
      }
    }

    for (const c of candidateCols) {
      const addr = `${colIndexToLetter(c)}${r}`;
      const cell = sheet.cells.get(addr);
      const p = getParsedCellVal(cell);
      if (!p) continue;
      const nf = cell?.numFmt ?? "";
      const isPct = PCT_FIELDS.has(matched.key);
      const isTonnes = TONNES_FIELDS.has(matched.key);
      const isPrice = PRICE_FIELDS.has(matched.key);
      const isInt = INTENSITY_FIELDS.has(matched.key);
      const isMoney = MONEY_FIELDS.has(matched.key);

      if ((isMoney || isTonnes || isPrice || isInt) && (isPercentFormat(nf) || p.isPercent || p.isBps || p.isMultiple || p.isYears || p.isDays)) continue;
      if (isPct && (p.isMultiple || p.isYears || p.isDays)) continue;
      if (isPct && !p.isPercent && !p.isBps && !isPercentFormat(nf) && (p.hasExplicitScale || p.hasCurrencySymbol)) continue;

      let finalVal: number;
      if (p.isZeroDash) {
        finalVal = 0;
      } else if (isPct) {
        const lblHasExplicitPct = /%|\bpct\b|\bpercent/i.test(labelTxt) || matched.key === "yoyReductionPct" || matched.key === "carbonCostEbitdaPct";
        if (p.isBps) finalVal = p.value / 100;
        else if (p.isPercent) finalVal = p.value;
        else if (isPercentFormat(nf)) finalVal = p.value * 100;
        else if (!lblHasExplicitPct && p.value !== 0 && Math.abs(p.value) <= 1.0) finalVal = p.value * 100;
        else finalVal = p.value;
      } else if (isTonnes) {
        const scale = p.hasExplicitScale ? 1 : detectTonneScaleMultiplier(labelTxt, tonneBannerScale);
        finalVal = p.value * scale;
      } else if (isPrice || isInt) {
        finalVal = p.value;
      } else {
        const scale = p.hasExplicitScale ? 1 : detectMoneyScaleMultiplier(labelTxt, moneyBannerScale);
        finalVal = p.value * scale;
      }

      const existing = fields.get(matched.key);
      if (!existing || matched.score > existing.score) {
        fields.set(matched.key, {
          value: finalVal,
          ref: { sheet: sheet.name, address: addr, label: normalizeLabel(labelTxt), sourceKind: "xlsx" },
          score: matched.score,
        });
      }
      break;
    }
  }
}

function pdfCellScaledMoney(cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number], tableScale: number, rowLabel: string): number {
  const base = Number(cell.parsed.valueMicro) / 1_000_000;
  if (cell.parsed.scaleMultiplier > 1n || cell.scaleSource !== "none") return base;
  if (cell.appliedScale > 1n) return base * Number(cell.appliedScale);
  return base * detectMoneyScaleMultiplier(rowLabel, tableScale);
}

function pdfCellUnscaled(cell: PdfExtractionResult["tables"][number]["rows"][number]["cells"][number]): number {
  const rawVal = Number(cell.parsed.valueMicro) / 1_000_000;
  if (cell.scaleSource === "banner" || cell.scaleSource === "row_override") {
    const div = cell.appliedScale > 1n ? Number(cell.appliedScale) : cell.parsed.scaleMultiplier > 1n ? Number(cell.parsed.scaleMultiplier) : 1;
    if (div > 1) return rawVal / div;
  }
  return rawVal;
}

function parsePdfCarbonEts(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  facilities: CarbonFacilityRow[],
  footings: FacilityFooting[],
  tableCounter: { next: number },
): void {
  const classifyFacHdr = (h: string): "ver" | "free" | "def" | "price" | "cost" | "hedge" | null => {
    const n = normalizeLabel(h);
    if (!n) return null;
    if (/\b(?:carbon\s+price|eua\s+price|price\s*\/|unit\s+price)\b/i.test(n)) return "price";
    if (/\b(?:compliance\s+cost|compliance\s+liability|ets\s+cost|carbon\s+cost)\b/i.test(n)) return "cost";
    if (/\b(?:hedged|hedge\s+cov|hedge\s+%)\b/i.test(n)) return "hedge";
    if (/\b(?:net\s+deficit|allowance\s+deficit|shortfall)\b/i.test(n)) return "def";
    if (/\b(?:free\s+allocation|free\s+allowances?)\b/i.test(n)) return "free";
    if (/\b(?:verified|regulated|ets)\s+emissions?\b/i.test(n)) return "ver";
    return null;
  };

  for (const tbl of pdf.tables) {
    const bannerScale = tbl.bannerScale > 1n ? Number(tbl.bannerScale) : 1;
    const tonneBanner = detectTonneScaleMultiplier(`${tbl.title} ${tbl.headers.join(" ")}`, 1);
    const hdrs = tbl.headers.map((h) => normalizeLabel(h));
    const hasFacHdr = hdrs.length > 0 && /\b(?:facility|plant|installation|site|jurisdiction)\b/i.test(hdrs[0]!);
    const numericRoles: Array<{ role: "ver" | "free" | "def" | "price" | "cost" | "hedge"; hdrHasPct: boolean }> = [];
    for (let i = 1; i < hdrs.length; i++) {
      const r = classifyFacHdr(hdrs[i]!);
      if (r) numericRoles.push({ role: r, hdrHasPct: /%|\bpct\b|\bpercent/i.test(hdrs[i]!) });
    }
    if (hasFacHdr && numericRoles.some((x) => x.role === "ver")) {
      const start = facilities.length;
      const curTableIdx = tableCounter.next;
      let totVer: ExtractedField | undefined;
      let totFree: ExtractedField | undefined;
      let totDef: ExtractedField | undefined;
      let totCost: ExtractedField | undefined;
      for (let ri = 0; ri < tbl.rows.length; ri++) {
        const row = tbl.rows[ri]!;
        const lbl = normalizeLabel(row.label);
        const hasNextPdfRow = ri + 1 < tbl.rows.length && Boolean(normalizeLabel(tbl.rows[ri + 1]!.label));
        if (!lbl || (FAC_SUBTOTAL_SKIP_RE.test(lbl) && (!FAC_TOTAL_STOP_RE.test(lbl) || hasNextPdfRow))) continue;
        type PdfC = PdfExtractionResult["tables"][number]["rows"][number]["cells"][number];
        let vC: PdfC | undefined, fC: PdfC | undefined, dC: PdfC | undefined, pC: PdfC | undefined, cC: PdfC | undefined, hC: PdfC | undefined;
        let hPctFlag = false;
        for (let ci = 0; ci < row.cells.length; ci++) {
          const cell = row.cells[ci]!;
          const byH = classifyFacHdr(cell.colHeader ?? "");
          const role = byH ?? numericRoles[ci]?.role ?? null;
          if (role === "ver" && !vC) vC = cell;
          else if (role === "free" && !fC) fC = cell;
          else if (role === "def" && !dC) dC = cell;
          else if (role === "price" && !pC) pC = cell;
          else if (role === "cost" && !cC) cC = cell;
          else if (role === "hedge" && !hC) { hC = cell; hPctFlag = /%|\bpct\b|\bpercent/i.test(cell.colHeader ?? ""); }
        }
        const pdfAddr = `${tbl.id}:R${row.rowIndex}`;
        const hasNonTonneSuffix = (c: PdfC) => /\b(?:bps|yrs?|years?|days?)\s*$/i.test(c.rawText.trim()) || /\d\s*x\s*$/i.test(c.rawText.trim());
        const readT = (c?: PdfC) => {
          if (!c || c.parsed.isPercent || hasNonTonneSuffix(c)) return undefined;
          const rawN = normalizeSubscripts(c.rawText.trim());
          const inlineTs = /\bmt\s*co2e?\s*$/i.test(rawN) ? 1_000_000 : /\bkt\s*co2e?\s*$/i.test(rawN) ? 1_000 : 1;
          if (c.parsed.scaleMultiplier > 1n) return Number(c.parsed.valueMicro) / 1_000_000;
          if (inlineTs > 1) return pdfCellUnscaled(c) * inlineTs;
          return pdfCellUnscaled(c) * detectTonneScaleMultiplier(c.colHeader ?? "", tonneBanner);
        };
        const readM = (c?: PdfC) => (c && !c.parsed.isPercent && !hasNonTonneSuffix(c) ? pdfCellScaledMoney(c, bannerScale, c.colHeader ?? lbl) : undefined);
        if (FAC_TOTAL_STOP_RE.test(lbl)) {
          const vv = readT(vC), ff = readT(fC), dd = readT(dC), cc = readM(cC);
          if (vv !== undefined) totVer = { value: vv, ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          if (ff !== undefined) totFree = { value: ff, ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          if (dd !== undefined) totDef = { value: dd, ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          if (cc !== undefined) totCost = { value: cc, ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          break;
        }
        const ver = readT(vC);
        const free = readT(fC);
        const def = readT(dC);
        const cost = readM(cC);
        const pr = pC && !pC.parsed.isPercent && !hasNonTonneSuffix(pC) ? pdfCellUnscaled(pC) : undefined;
        const hg = hC
          ? (() => {
              const u = pdfCellUnscaled(hC);
              if (/\bbps\s*$/i.test(hC.rawText.trim())) return u / 100;
              if (hC.parsed.isPercent) return u;
              return !hPctFlag && u !== 0 && Math.abs(u) <= 1 ? u * 100 : u;
            })()
          : undefined;
        if (ver !== undefined || def !== undefined || cost !== undefined) {
          facilities.push({
            facilityName: lbl,
            row: row.rowIndex + 1,
            tableIdx: curTableIdx,
            verifiedEmissionsTonnes: ver,
            freeAllocationTonnes: free,
            netDeficitTonnes: def,
            carbonPricePerTonne: pr,
            complianceCost: cost,
            hedgedPct: hg,
            refs: {
              verifiedEmissionsTonnes: ver !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
              freeAllocationTonnes: free !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
              netDeficitTonnes: def !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
              complianceCost: cost !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
            },
          });
        }
      }
      if (facilities.length > start) {
        tableCounter.next++;
        if (totVer || totFree || totDef || totCost) {
          footings.push({ sheet: `PDF p.${tbl.page}`, tableIdx: curTableIdx, start, end: facilities.length, verified: totVer, freeAlloc: totFree, netDeficit: totDef, cost: totCost });
        }
      }
      continue;
    }

    let bestPdfCol = -1;
    let bestPdfScore = -Infinity;
    for (let i = 1; i < hdrs.length; i++) {
      const h = hdrs[i]!;
      let sc = 0;
      if (/\b(?:variance|delta|diff|target|limit)\b/i.test(h)) sc -= 10000;
      if (/\b(?:projected|forecast|budget|plan|prior)\b/i.test(h)) sc -= 5000;
      const yrM = h.match(/\b(20\d{2})\b/);
      if (yrM) sc += Number(yrM[1]) * 10;
      if (/\b(?:actual|current|reported|verified|latest)\b/i.test(h)) sc += 500;
      if (sc > bestPdfScore) { bestPdfScore = sc; bestPdfCol = i - 1; }
    }

    for (const row of tbl.rows) {
      const matched = matchFieldKey(row.label);
      if (!matched || row.cells.length === 0) continue;
      const cell = (bestPdfCol >= 0 ? row.cells[bestPdfCol] : undefined) ?? row.cells[row.cells.length - 1]!;
      if (!cell) continue;
      const raw = normalizeSubscripts(cell.rawText.trim());
      const isBps = /\bbps\s*$/i.test(raw);
      const isNonTonne = /\b(?:yrs?|years?|days?)\s*$/i.test(raw) || /\d\s*x\s*$/i.test(raw);
      const isPct = PCT_FIELDS.has(matched.key);
      const isTonnes = TONNES_FIELDS.has(matched.key);
      const isPrice = PRICE_FIELDS.has(matched.key);
      const isInt = INTENSITY_FIELDS.has(matched.key);
      if (!isPct && (cell.parsed.isPercent || isBps || isNonTonne)) continue;
      if (isPct && isNonTonne) continue;
      if (isTonnes && Boolean(detectCurrencyFromText(raw))) continue;
      let val: number;
      if (cell.parsed.isZeroDash) {
        val = 0;
      } else if (isPct) {
        const u = pdfCellUnscaled(cell);
        const lblHasExplicitPct = /%|\bpct\b|\bpercent/i.test(row.label) || matched.key === "yoyReductionPct" || matched.key === "carbonCostEbitdaPct";
        val = isBps ? u / 100 : cell.parsed.isPercent ? u : !lblHasExplicitPct && u !== 0 && Math.abs(u) <= 1 ? u * 100 : u;
      } else if (isTonnes) {
        const inlineTs = /\bmt\s*co2e?\s*$/i.test(raw) ? 1_000_000 : /\bkt\s*co2e?\s*$/i.test(raw) ? 1_000 : 1;
        if (cell.parsed.scaleMultiplier > 1n) val = Number(cell.parsed.valueMicro) / 1_000_000;
        else if (inlineTs > 1) val = pdfCellUnscaled(cell) * inlineTs;
        else val = pdfCellUnscaled(cell) * detectTonneScaleMultiplier(row.label, tonneBanner);
      } else if (isPrice || isInt) {
        val = pdfCellUnscaled(cell);
      } else {
        val = pdfCellScaledMoney(cell, bannerScale, row.label);
      }
      const existing = fields.get(matched.key);
      if (!existing || matched.score > existing.score) {
        fields.set(matched.key, {
          value: val,
          ref: { sheet: `PDF p.${tbl.page}`, address: `${tbl.id}:R${row.rowIndex}`, label: normalizeLabel(row.label), sourceKind: "pdf" },
          score: matched.score,
        });
      }
    }
  }

  for (const nc of pdf.narrativeClaims ?? []) {
    const matched = matchFieldKey(nc.label);
    if (!matched || fields.has(matched.key) || nc.parsed.isZeroDash) continue;
    const rawNc = normalizeSubscripts(nc.rawText.trim());
    const isBps = /\bbps\s*$/i.test(rawNc);
    const isPct = PCT_FIELDS.has(matched.key);
    const isTonnes = TONNES_FIELDS.has(matched.key);
    if (!isPct && (nc.parsed.isPercent || isBps)) continue;
    if (isTonnes && Boolean(detectCurrencyFromText(rawNc))) continue;
    if (isPct && !nc.parsed.isPercent && !isBps && (Boolean(detectCurrencyFromText(rawNc)) || nc.parsed.scaleMultiplier > 1n)) continue;
    let base = Number(nc.parsed.valueMicro) / 1_000_000;
    if (isPct) {
      if (isBps) base = base / 100;
      else if (!nc.parsed.isPercent && !/%|\bpct\b|\bpercent/i.test(nc.label) && matched.key !== "yoyReductionPct" && matched.key !== "carbonCostEbitdaPct" && base !== 0 && Math.abs(base) <= 1) {
        base = base * 100;
      }
    } else if (isTonnes && nc.parsed.scaleMultiplier <= 1n) {
      const inlineTs = /\bmt\s*co2e?\s*$/i.test(rawNc) ? 1_000_000 : /\bkt\s*co2e?\s*$/i.test(rawNc) ? 1_000 : 1;
      base = base * (inlineTs > 1 ? inlineTs : detectTonneScaleMultiplier(nc.label, 1));
    }
    fields.set(matched.key, {
      value: base,
      ref: { sheet: `PDF p.${nc.page}`, address: `Claim:${nc.id}`, label: normalizeLabel(nc.label), sourceKind: "pdf" },
      score: matched.score - 2,
    });
  }
}

export function runCarbonEtsTransitionAudit(input: CarbonEtsAuditInput): CarbonEtsAuditReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "carbon_ets_transition";
  const sourceKind: CarbonEtsAuditReport["sourceKind"] =
    input.xlsxModel && input.pdfModel ? "combined" : input.xlsxModel ? "xlsx" : "pdf";

  const opt = input.options ?? {};
  const fin = (v: number | undefined, def: number, lo: number, hi: number): number =>
    v !== undefined && Number.isFinite(v) ? Math.max(lo, Math.min(hi, v)) : def;
  const minSbtiReductionPct = fin(opt.minSbtiReductionPct, 4.2, 0.0, 25.0);
  const minHedgeCoveragePct = fin(opt.minHedgeCoveragePct, 70.0, 25.0, 100.0);
  const maxOffsetReliancePct = fin(opt.maxOffsetReliancePct, 10.0, 1.0, 50.0);
  const maxCarbonEbitdaPct = fin(opt.maxCarbonEbitdaPct, 5.0, 1.0, 25.0);
  const hasExplicitMat = opt.materiality !== undefined && Number.isFinite(opt.materiality) && opt.materiality >= 0;
  const moneyTol = hasExplicitMat ? opt.materiality! : 1_000;

  let currency = opt.currency ? opt.currency.toUpperCase() : "";
  const fields = new Map<FieldKey, ExtractedField>();
  const facilities: CarbonFacilityRow[] = [];
  const footings: FacilityFooting[] = [];
  const checks: CarbonEtsAuditCheck[] = [];
  const warnings: string[] = [];
  const tableCounter = { next: 0 };

  let explicitSheetsCount = 0;
  let primarySheet = "Carbon_ETS_Summary";
  let hasNonCarbonActive = false;

  if (input.xlsxModel) {
    const sheets = input.xlsxModel.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    interface ParsedSheet {
      sheet: XlsxSheetModel;
      isExplicit: boolean;
      sFields: Map<FieldKey, ExtractedField>;
      sRows: CarbonFacilityRow[];
      sFootings: FacilityFooting[];
      sRank: number;
    }
    const parsedSheets: ParsedSheet[] = [];
    for (const sheet of sheets) {
      const isExp = EXPLICIT_CARBON_SHEET_RE.test(sheet.name);
      if (isExp) explicitSheetsCount++;
      const sFields = new Map<FieldKey, ExtractedField>();
      const sRows: CarbonFacilityRow[] = [];
      const sFootings: FacilityFooting[] = [];
      parseSheetFieldsAndFacilities(sheet, sFields, sRows, sFootings, tableCounter);
      const yrM = sheet.name.match(/20(\d{2})/);
      parsedSheets.push({ sheet, isExplicit: isExp, sFields, sRows, sFootings, sRank: yrM ? 2000 + Number(yrM[1]) : 0 });
    }

    parsedSheets.sort((a, b) => {
      if (a.isExplicit !== b.isExplicit) return a.isExplicit ? -1 : 1;
      if (a.sRank !== b.sRank) return b.sRank - a.sRank;
      return b.sFields.size + b.sRows.length - (a.sFields.size + a.sRows.length);
    });

    const primaryPs = parsedSheets[0];
    if (primaryPs) primarySheet = primaryPs.sheet.name;

    if (!currency) {
      for (const ps of parsedSheets) {
        for (const cell of ps.sheet.cells.values()) {
          if (cell.row <= 6) {
            const c = detectCurrencyFromText(getCellText(cell));
            if (c) { currency = c; break; }
          }
        }
        if (currency) break;
      }
      if (!currency) {
        for (const ps of parsedSheets) {
          for (const cell of ps.sheet.cells.values()) {
            const c = detectCurrencyFromNumFmt(cell.numFmt);
            if (c) { currency = c; break; }
          }
          if (currency) break;
        }
      }
    }

    const activeSheetNames = new Set<string>();
    const maxRank = parsedSheets
      .filter((p) => !/\b(?:prior|old|archive|historical|backup)\b/i.test(p.sheet.name))
      .reduce((mx, p) => Math.max(mx, p.sRank), 0);
    for (const ps of parsedSheets) {
      if (maxRank > 0 && ps.sRank > 0 && ps.sRank < maxRank && !ps.isExplicit) continue;
      if (primaryPs?.isExplicit && !ps.isExplicit && /\b(?:prior|old|archive|historical|backup)\b/i.test(ps.sheet.name)) continue;
      let contributed = ps.isExplicit;
      for (const [k, v] of ps.sFields.entries()) {
        if (!fields.has(k)) { fields.set(k, v); contributed = true; }
      }
      const off = facilities.length;
      if (ps.sRows.length > 0) contributed = true;
      facilities.push(...ps.sRows);
      for (const f of ps.sFootings) footings.push({ ...f, start: f.start + off, end: f.end + off });
      if (contributed) activeSheetNames.add(ps.sheet.name);
    }

    const sheetsToScan = activeSheetNames.size > 0 ? sheets.filter((s) => activeSheetNames.has(s.name)) : sheets;
    let errIdx = 0;
    for (const s of sheetsToScan) {
      if (NON_CARBON_EXCLUSION_RE.test(s.name)) hasNonCarbonActive = true;
      for (const [addr, cell] of s.cells.entries()) {
        if (cell.row <= 3 && NON_CARBON_EXCLUSION_RE.test(getCellText(cell))) hasNonCarbonActive = true;
        const err = cellHasError(cell);
        if (err) {
          errIdx++;
          if (errIdx <= 20) {
            checks.push({
              id: `CARBON-ERR-${errIdx}`,
              kind: "CARBON_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency: currency || "EUR",
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. Carbon ETS compliance & IAS 37 transition liabilities cannot be certified with broken formulas.`,
              refs: [{ sheet: s.name, address: addr, label: err, sourceKind: "xlsx" }],
            });
          }
        }
      }
    }
  }

  if (input.pdfModel) {
    if (!currency) {
      for (const tbl of input.pdfModel.tables) {
        const c = detectCurrencyFromText(tbl.title) ?? detectCurrencyFromText(tbl.headers.join(" "));
        if (c) { currency = c; break; }
      }
    }
    parsePdfCarbonEts(input.pdfModel, fields, facilities, footings, tableCounter);
  }
  if (!currency) currency = "EUR";

  let distinctiveCount = 0;
  for (const k of DISTINCTIVE_CARBON_ANCHORS) if (fields.has(k)) distinctiveCount++;
  let coreCount = 0;
  for (const k of CORE_CARBON_ANCHORS) if (fields.has(k)) coreCount++;

  const hasExplicitPdfCarbon = Boolean(
    input.pdfModel?.tables.some((t) => EXPLICIT_CARBON_SHEET_RE.test(`${t.title ?? ""} ${t.headers.join(" ")}`)),
  );
  const effectiveExplicit = explicitSheetsCount + (hasExplicitPdfCarbon ? 1 : 0);
  const hasHardCarbonAnchor =
    fields.has("scope1EmissionsTonnes") ||
    fields.has("verifiedEtsEmissionsTonnes") ||
    fields.has("freeEtsAllocationTonnes") ||
    fields.has("etsComplianceLiability") ||
    fields.has("retiredOffsetsTonnes");

  if (
    (hasNonCarbonActive && !hasHardCarbonAnchor) ||
    (distinctiveCount === 0 && !(effectiveExplicit > 0 && facilities.length > 0)) ||
    (coreCount < 2 && facilities.length === 0)
  ) {
    warnings.push(
      "Insufficient Carbon / ETS / SBTi Net-Zero anchors detected (need >= 1 distinctive anchor among Scope 1/2/3 Emissions, Verified ETS Emissions, Free Allocation, ETS Compliance Liability, CBAM, or Retired Offsets + >= 1 supporting metric or Facility ETS Schedule).",
    );
    const hasRelevantErrors = (effectiveExplicit > 0 || distinctiveCount > 0) && checks.some((c) => c.status === "FAIL");
    const keptChecks = hasRelevantErrors ? checks : [];
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: hasRelevantErrors ? "FAIL" : "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: keptChecks.length,
      metrics: { currency, facilityCount: 0, carbonScore: 0, carbonGrade: "F" },
      checks: keptChecks,
      facilities: [],
      warnings,
    };
  }

  const getVal = (k: FieldKey): number | undefined => fields.get(k)?.value;
  const getRef = (k: FieldKey): CarbonEtsCellRef | undefined => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): CarbonEtsCellRef[] => keys.map((k) => getRef(k)).filter(Boolean) as CarbonEtsCellRef[];
  const addCheck = (c: Omit<CarbonEtsAuditCheck, "severity">) => {
    checks.push({
      ...c,
      severity: c.status === "PASS" ? "GREEN" : c.status === "WARNING" ? "AMBER" : "RED",
    });
  };

  const scope1 = getVal("scope1EmissionsTonnes");
  const scope2 = getVal("scope2EmissionsTonnes");
  const scope12 = getVal("scope12EmissionsTonnes");
  const scope3 = getVal("scope3EmissionsTonnes");
  const totalGhg = getVal("totalGhgEmissionsTonnes");
  const priorGhg = getVal("priorYearEmissionsTonnes");
  const yoyRedPct = getVal("yoyReductionPct");
  const revForInt = getVal("revenueForIntensity");
  const intensity = getVal("carbonIntensityPerM");
  const verifiedEts = getVal("verifiedEtsEmissionsTonnes");
  const freeAlloc = getVal("freeEtsAllocationTonnes");
  const bankedAlloc = getVal("bankedAllowancesTonnes");
  const netDeficit = getVal("netAllowanceDeficitTonnes");
  const freeCovPct = getVal("freeAllocationCoveragePct");
  const carbonPrice = getVal("complianceCarbonPrice");
  const etsLiab = getVal("etsComplianceLiability");
  const hedgedTonnes = getVal("hedgedAllowancesTonnes");
  const hedgeCovPct = getVal("etsHedgeCoveragePct");
  const accruedProv = getVal("accruedCarbonProvision");
  const ebitda = getVal("ebitdaForCarbon");
  const carbonEbitdaPct = getVal("carbonCostEbitdaPct");
  const cbamTonnes = getVal("cbamImportTonnes");
  const cbamOriginPrice = getVal("cbamOriginCarbonPrice");
  const cbamLiab = getVal("cbamBorderLiability");
  const retiredOffsets = getVal("retiredOffsetsTonnes");
  const netReported = getVal("netReportedEmissionsTonnes");
  const offsetRelPct = getVal("offsetReliancePct");
  const removalSharePct = getVal("carbonRemovalSharePct");
  const verifiedRegPct = getVal("verifiedRegistrySharePct");

  // Input integrity guards (non-negative emissions, prices, allocations, percentages in [0,100])
  const checkNonNeg = (k: FieldKey, id: string, title: string, unit: CarbonEtsAuditCheck["unit"], strictPos = false) => {
    const v = getVal(k);
    if (v === undefined) return;
    if (strictPos ? v <= 0 : v < 0) {
      addCheck({
        id,
        kind: "CARBON_GHG_INVENTORY",
        sheetName: getRef(k)?.sheet ?? primarySheet,
        category: "Input Integrity",
        title,
        expectedValue: strictPos ? 1 : 0,
        actualValue: v,
        unit,
        currency,
        status: "FAIL",
        detail: `${title} reported ${v} (must be ${strictPos ? "> 0" : ">= 0"}).`,
        refs: collectRefs(k),
      });
    }
  };
  checkNonNeg("scope1EmissionsTonnes", "CARBON-S1-NEG", "Scope 1 Emissions Non-Negative", "TONNES");
  checkNonNeg("scope2EmissionsTonnes", "CARBON-S2-NEG", "Scope 2 Emissions Non-Negative", "TONNES");
  checkNonNeg("scope3EmissionsTonnes", "CARBON-S3-NEG", "Scope 3 Emissions Non-Negative", "TONNES");
  checkNonNeg("totalGhgEmissionsTonnes", "CARBON-TOTAL-GHG-NEG", "Total GHG Emissions Non-Negative", "TONNES");
  checkNonNeg("priorYearEmissionsTonnes", "CARBON-PRIOR-NONPOS", "Prior Year Emissions Must Be Positive", "TONNES", true);
  checkNonNeg("verifiedEtsEmissionsTonnes", "CARBON-ETS-VER-NEG", "Verified ETS Emissions Non-Negative", "TONNES");
  checkNonNeg("freeEtsAllocationTonnes", "CARBON-ETS-FREE-NEG", "Free ETS Allocation Non-Negative", "TONNES");
  checkNonNeg("bankedAllowancesTonnes", "CARBON-BANKED-NEG", "Banked Allowances Non-Negative", "TONNES");
  checkNonNeg("hedgedAllowancesTonnes", "CARBON-HEDGED-NEG", "Hedged Allowances Non-Negative", "TONNES");
  checkNonNeg("complianceCarbonPrice", "CARBON-PRICE-NONPOS", "Compliance Carbon Price Must Be Positive", "PRICE", true);
  checkNonNeg("etsComplianceLiability", "CARBON-ETS-LIAB-NEG", "ETS Compliance Liability Non-Negative", "MONEY");
  checkNonNeg("accruedCarbonProvision", "CARBON-PROVISION-NEG", "Accrued Carbon Provision Non-Negative", "MONEY");
  checkNonNeg("cbamImportTonnes", "CARBON-CBAM-TONNES-NEG", "CBAM Import Emissions Non-Negative", "TONNES");
  checkNonNeg("cbamOriginCarbonPrice", "CARBON-CBAM-ORIGIN-PRICE-NEG", "CBAM Origin Carbon Price Non-Negative", "PRICE");
  checkNonNeg("cbamBorderLiability", "CARBON-CBAM-LIAB-NEG", "CBAM Border Liability Non-Negative", "MONEY");
  checkNonNeg("retiredOffsetsTonnes", "CARBON-OFFSETS-NEG", "Retired Carbon Offsets Non-Negative", "TONNES");
  checkNonNeg("etsHedgeCoveragePct", "CARBON-HEDGE-PCT-NEG", "ETS Hedge Coverage % Non-Negative", "PCT");

  const checkPctRange = (k: FieldKey, id: string, title: string) => {
    const v = getVal(k);
    if (v === undefined) return;
    if (v < 0 || v > 100) {
      addCheck({
        id,
        kind: "CARBON_VCM_OFFSETS",
        sheetName: getRef(k)?.sheet ?? primarySheet,
        category: "Input Integrity",
        title,
        expectedValue: 100,
        actualValue: v,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `${title} reported ${v.toFixed(2)}% (must be within [0%, 100%]).`,
        refs: collectRefs(k),
      });
    }
  };
  checkPctRange("freeAllocationCoveragePct", "CARBON-FREE-COV-RANGE", "Free Allocation Coverage % Within [0%, 100%]");
  checkPctRange("offsetReliancePct", "CARBON-OFFSET-REL-RANGE", "Offset Reliance % Within [0%, 100%]");
  checkPctRange("carbonRemovalSharePct", "CARBON-REMOVAL-RANGE", "Carbon Removal Share % Within [0%, 100%]");
  checkPctRange("verifiedRegistrySharePct", "CARBON-REGISTRY-RANGE", "VCM Registry Verification % Within [0%, 100%]");
  checkNonNeg("carbonCostEbitdaPct", "CARBON-EBITDA-PCT-NEG", "Carbon Cost % EBITDA Non-Negative", "PCT");

  // ── 1. GHG EMISSIONS INVENTORY & SBTi DECARBONIZATION ──
  const effScope12 = scope12 ?? (scope1 !== undefined && scope2 !== undefined ? scope1 + scope2 : undefined);
  if (scope1 !== undefined && scope2 !== undefined && scope12 !== undefined) {
    const exp = scope1 + scope2;
    const diff = scope12 - exp;
    const tol = Math.max(10, Math.abs(exp) * 0.005);
    addCheck({
      id: "CARBON-S12-BRIDGE",
      kind: "CARBON_GHG_INVENTORY",
      sheetName: getRef("scope12EmissionsTonnes")?.sheet ?? primarySheet,
      category: "GHG Emissions Inventory",
      title: "Operational Emissions Bridge (Scope 1 + Scope 2 = Scope 1+2)",
      expectedValue: exp,
      actualValue: scope12,
      variance: diff,
      unit: "TONNES",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `Scope 1 (${formatTonnes(scope1)}) + Scope 2 (${formatTonnes(scope2)}) = ${formatTonnes(exp)} vs Reported ${formatTonnes(scope12)}.`,
      refs: collectRefs("scope1EmissionsTonnes", "scope2EmissionsTonnes", "scope12EmissionsTonnes"),
    });
  }

  if (effScope12 !== undefined && scope3 !== undefined && totalGhg !== undefined) {
    const exp = effScope12 + scope3;
    const diff = totalGhg - exp;
    const tol = Math.max(10, Math.abs(exp) * 0.005);
    addCheck({
      id: "CARBON-TOTAL-GHG-BRIDGE",
      kind: "CARBON_GHG_INVENTORY",
      sheetName: getRef("totalGhgEmissionsTonnes")?.sheet ?? primarySheet,
      category: "GHG Emissions Inventory",
      title: "Total GHG Footprint Bridge (Scope 1+2 + Scope 3 = Total GHG)",
      expectedValue: exp,
      actualValue: totalGhg,
      variance: diff,
      unit: "TONNES",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `Scope 1+2 (${formatTonnes(effScope12)}) + Scope 3 (${formatTonnes(scope3)}) = ${formatTonnes(exp)} vs Reported ${formatTonnes(totalGhg)}.`,
      refs: collectRefs("scope12EmissionsTonnes", "scope1EmissionsTonnes", "scope2EmissionsTonnes", "scope3EmissionsTonnes", "totalGhgEmissionsTonnes"),
    });
  }

  const effGrossGhg = totalGhg ?? (effScope12 !== undefined && scope3 !== undefined ? effScope12 + scope3 : effScope12);

  let computedIntensity: number | undefined;
  if (revForInt !== undefined && revForInt > 0 && (effScope12 !== undefined || effGrossGhg !== undefined)) {
    const revM = revForInt / 1_000_000;
    const int12 = effScope12 !== undefined ? effScope12 / revM : undefined;
    const intTot = effGrossGhg !== undefined ? effGrossGhg / revM : undefined;
    if (intensity !== undefined) {
      const pick =
        int12 !== undefined && intTot !== undefined
          ? Math.abs(intensity - int12) <= Math.abs(intensity - intTot) ? int12 : intTot
          : (int12 ?? intTot)!;
      computedIntensity = pick;
      const diff = intensity - pick;
      const tol = Math.max(0.5, Math.abs(pick) * 0.01);
      addCheck({
        id: "CARBON-INTENSITY-PROOF",
        kind: "CARBON_GHG_INVENTORY",
        sheetName: getRef("carbonIntensityPerM")?.sheet ?? primarySheet,
        category: "GHG Emissions Inventory",
        title: "Carbon Intensity Proof (Emissions tCO2e / Revenue $M)",
        expectedValue: pick,
        actualValue: intensity,
        variance: diff,
        unit: "INTENSITY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Computed Carbon Intensity = ${pick.toFixed(1)} tCO2e/${currency}M vs Reported ${intensity.toFixed(1)}.`,
        refs: collectRefs("scope12EmissionsTonnes", "totalGhgEmissionsTonnes", "revenueForIntensity", "carbonIntensityPerM"),
      });
    } else {
      computedIntensity = int12 ?? intTot;
    }
  }

  let computedYoyRed: number | undefined;
  const priorLabel = getRef("priorYearEmissionsTonnes")?.label ?? "";
  const priorIsScope12 = /scope\s*1\s*(?:\+|&|and)\s*2|operational/i.test(priorLabel);
  const currentForYoy = priorIsScope12 && effScope12 !== undefined ? effScope12 : effGrossGhg;
  if (priorGhg !== undefined && priorGhg > 0 && currentForYoy !== undefined) {
    computedYoyRed = ((priorGhg - currentForYoy) / priorGhg) * 100;
    if (yoyRedPct !== undefined) {
      const diff = yoyRedPct - computedYoyRed;
      addCheck({
        id: "CARBON-YOY-RED-PROOF",
        kind: "CARBON_GHG_INVENTORY",
        sheetName: getRef("yoyReductionPct")?.sheet ?? primarySheet,
        category: "GHG Emissions Inventory",
        title: "YoY Emissions Reduction Proof ((Prior − Current) / Prior)",
        expectedValue: computedYoyRed,
        actualValue: yoyRedPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Computed YoY Reduction = ${computedYoyRed.toFixed(2)}% (${priorIsScope12 ? "Scope 1+2" : "Total GHG"} basis) vs Reported ${yoyRedPct.toFixed(2)}%.`,
        refs: collectRefs("priorYearEmissionsTonnes", priorIsScope12 ? "scope12EmissionsTonnes" : "totalGhgEmissionsTonnes", "yoyReductionPct"),
      });
    }
  }
  const effYoyRed = computedYoyRed !== undefined && yoyRedPct !== undefined ? Math.min(computedYoyRed, yoyRedPct) : (yoyRedPct ?? computedYoyRed);
  if (effYoyRed !== undefined) {
    const status: CarbonEtsCheckStatus = effYoyRed < 0 ? "FAIL" : effYoyRed < minSbtiReductionPct ? "WARNING" : "PASS";
    addCheck({
      id: "CARBON-SBTI-PACE-GATE",
      kind: "CARBON_GHG_INVENTORY",
      sheetName: getRef("yoyReductionPct")?.sheet ?? getRef("priorYearEmissionsTonnes")?.sheet ?? primarySheet,
      category: "GHG Emissions Inventory",
      title: `SBTi 1.5°C Annual Decarbonization Gate (>= ${minSbtiReductionPct.toFixed(1)}%/yr PASS, FAIL < 0%)`,
      expectedValue: minSbtiReductionPct,
      actualValue: effYoyRed,
      variance: effYoyRed - minSbtiReductionPct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Annual reduction (${effYoyRed.toFixed(2)}%) meets SBTi 1.5°C trajectory (>= ${minSbtiReductionPct.toFixed(1)}%/yr).`
          : status === "WARNING"
            ? `WATCH: Annual reduction (${effYoyRed.toFixed(2)}%) lags SBTi 1.5°C benchmark (${minSbtiReductionPct.toFixed(1)}%/yr).`
            : `OFF-TRACK: Emissions INCREASED (${effYoyRed.toFixed(2)}% reduction) — SBTi transition pathway breach!`,
      refs: collectRefs("yoyReductionPct", "priorYearEmissionsTonnes", "totalGhgEmissionsTonnes"),
    });
  }

  // ── 2. COMPLIANCE ETS ALLOWANCES, HEDGE COVERAGE, IAS 37 PROVISION & CBAM ──
  const computedDeficit =
    verifiedEts !== undefined && (freeAlloc !== undefined || bankedAlloc !== undefined)
      ? verifiedEts - (freeAlloc ?? 0) - (bankedAlloc ?? 0)
      : undefined;
  if (computedDeficit !== undefined && netDeficit !== undefined) {
    const diff = netDeficit - computedDeficit;
    const tol = Math.max(10, Math.abs(verifiedEts!) * 0.005);
    addCheck({
      id: "CARBON-ETS-DEFICIT-BRIDGE",
      kind: "CARBON_ETS_LIABILITY",
      sheetName: getRef("netAllowanceDeficitTonnes")?.sheet ?? primarySheet,
      category: "Compliance ETS & CBAM",
      title: "ETS Net Allowance Deficit Bridge (Verified − Free Allocation − Banked)",
      expectedValue: computedDeficit,
      actualValue: netDeficit,
      variance: diff,
      unit: "TONNES",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `Verified (${formatTonnes(verifiedEts)}) − Free (${formatTonnes(freeAlloc ?? 0)}) − Banked (${formatTonnes(bankedAlloc ?? 0)}) = ${formatTonnes(computedDeficit)} vs Reported ${formatTonnes(netDeficit)}.`,
      refs: collectRefs("verifiedEtsEmissionsTonnes", "freeEtsAllocationTonnes", "bankedAllowancesTonnes", "netAllowanceDeficitTonnes"),
    });
  }

  let computedFreeCovPct: number | undefined;
  if (verifiedEts !== undefined && verifiedEts > 0 && freeAlloc !== undefined) {
    computedFreeCovPct = (freeAlloc / verifiedEts) * 100;
    if (freeCovPct !== undefined) {
      const diff = freeCovPct - computedFreeCovPct;
      addCheck({
        id: "CARBON-FREE-ALLOC-PROOF",
        kind: "CARBON_ETS_LIABILITY",
        sheetName: getRef("freeAllocationCoveragePct")?.sheet ?? primarySheet,
        category: "Compliance ETS & CBAM",
        title: "Free Allocation Coverage Proof (Free Allocation / Verified ETS Emissions)",
        expectedValue: computedFreeCovPct,
        actualValue: freeCovPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Computed Free Allocation Coverage = ${computedFreeCovPct.toFixed(2)}% vs Reported ${freeCovPct.toFixed(2)}%.`,
        refs: collectRefs("freeEtsAllocationTonnes", "verifiedEtsEmissionsTonnes", "freeAllocationCoveragePct"),
      });
    }
  }

  const effDeficit = netDeficit ?? computedDeficit;
  let computedEtsLiab: number | undefined;
  if (effDeficit !== undefined && carbonPrice !== undefined && carbonPrice > 0) {
    computedEtsLiab = Math.max(0, effDeficit) * carbonPrice;
    if (etsLiab !== undefined) {
      const diff = etsLiab - computedEtsLiab;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(computedEtsLiab) * 0.005);
      addCheck({
        id: "CARBON-ETS-LIABILITY-PROOF",
        kind: "CARBON_ETS_LIABILITY",
        sheetName: getRef("etsComplianceLiability")?.sheet ?? primarySheet,
        category: "Compliance ETS & CBAM",
        title: "ETS Cash Compliance Liability Proof (max(0, Net Deficit) × Carbon Price)",
        expectedValue: computedEtsLiab,
        actualValue: etsLiab,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `${formatTonnes(Math.max(0, effDeficit))} × ${currency} ${carbonPrice.toFixed(2)}/t = ${formatCarbonMoney(computedEtsLiab, currency)} vs Reported ${formatCarbonMoney(etsLiab, currency)}.`,
        refs: collectRefs("netAllowanceDeficitTonnes", "complianceCarbonPrice", "etsComplianceLiability"),
      });
    }
  }

  // Hedge Coverage Proof & Gate
  let computedHedgePct: number | undefined;
  if (hedgedTonnes !== undefined && effDeficit !== undefined && effDeficit > 0) {
    computedHedgePct = (hedgedTonnes / effDeficit) * 100;
    if (hedgeCovPct !== undefined) {
      const diff = hedgeCovPct - computedHedgePct;
      addCheck({
        id: "CARBON-HEDGE-COV-PROOF",
        kind: "CARBON_ETS_LIABILITY",
        sheetName: getRef("etsHedgeCoveragePct")?.sheet ?? primarySheet,
        category: "Compliance ETS & CBAM",
        title: "ETS Hedge Coverage Proof (Hedged Allowances / Net Allowance Deficit)",
        expectedValue: computedHedgePct,
        actualValue: hedgeCovPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Computed Hedge Coverage = ${computedHedgePct.toFixed(2)}% vs Reported ${hedgeCovPct.toFixed(2)}%.`,
        refs: collectRefs("hedgedAllowancesTonnes", "netAllowanceDeficitTonnes", "etsHedgeCoveragePct"),
      });
    }
  }
  const effHedgePct = computedHedgePct !== undefined && hedgeCovPct !== undefined ? Math.min(computedHedgePct, hedgeCovPct) : (hedgeCovPct ?? computedHedgePct);
  if (effDeficit !== undefined && effDeficit <= 0) {
    if (effHedgePct !== undefined || hedgedTonnes !== undefined) {
      addCheck({
        id: "CARBON-HEDGE-COV-GATE",
        kind: "CARBON_ETS_LIABILITY",
        sheetName: getRef("netAllowanceDeficitTonnes")?.sheet ?? primarySheet,
        category: "Compliance ETS & CBAM",
        title: "ETS Allowance Hedge Coverage Gate (Net Allowance Surplus)",
        expectedValue: 0,
        actualValue: effDeficit,
        unit: "TONNES",
        currency,
        status: "PASS",
        detail: `PASS: Entity holds a Net Allowance Surplus / Zero Deficit (${formatTonnes(effDeficit)}); no compliance deficit hedging required.`,
        refs: collectRefs("netAllowanceDeficitTonnes", "etsHedgeCoveragePct", "hedgedAllowancesTonnes"),
      });
    }
  } else if (effHedgePct !== undefined) {
    const isOverHedged = (computedHedgePct !== undefined && computedHedgePct > 105.0) || effHedgePct > 105.0;
    const status: CarbonEtsCheckStatus = effHedgePct < 25.0 ? "FAIL" : effHedgePct < minHedgeCoveragePct || isOverHedged ? "WARNING" : "PASS";
    addCheck({
      id: "CARBON-HEDGE-COV-GATE",
      kind: "CARBON_ETS_LIABILITY",
      sheetName: getRef("etsHedgeCoveragePct")?.sheet ?? getRef("hedgedAllowancesTonnes")?.sheet ?? primarySheet,
      category: "Compliance ETS & CBAM",
      title: `ETS Allowance Hedge Coverage Gate (>= ${minHedgeCoveragePct.toFixed(1)}% PASS, non-overridable FAIL < 25.0%)`,
      expectedValue: minHedgeCoveragePct,
      actualValue: effHedgePct,
      variance: effHedgePct - minHedgeCoveragePct,
      unit: "PCT",
      currency,
      status,
      detail:
        isOverHedged
          ? `WATCH: ETS Hedge Coverage (${(computedHedgePct ?? effHedgePct).toFixed(2)}%) exceeds 105% of net deficit — speculative over-hedging exposure.`
          : status === "PASS"
            ? `PASS: ETS Hedge Coverage (${effHedgePct.toFixed(2)}%) clears >= ${minHedgeCoveragePct.toFixed(1)}% treasury hedging policy.`
            : status === "WARNING"
              ? `WATCH: ETS Hedge Coverage (${effHedgePct.toFixed(2)}%) is below ${minHedgeCoveragePct.toFixed(1)}% policy target.`
              : `UNHEDGED CARBON RISK: Hedge Coverage (${effHedgePct.toFixed(2)}%) fell below 25.0% floor!`,
      refs: collectRefs("etsHedgeCoveragePct", "hedgedAllowancesTonnes"),
    });
  }

  // IAS 37 / IFRS S2 Accrued Provision Reconciliation
  const effEtsLiab = etsLiab ?? computedEtsLiab;
  if (accruedProv !== undefined && effEtsLiab !== undefined) {
    const diff = accruedProv - effEtsLiab;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(effEtsLiab) * 0.01);
    const status: CarbonEtsCheckStatus = accruedProv + tol < effEtsLiab ? "FAIL" : Math.abs(diff) <= tol ? "PASS" : "WARNING";
    addCheck({
      id: "CARBON-IAS37-PROVISION-PROOF",
      kind: "CARBON_ETS_LIABILITY",
      sheetName: getRef("accruedCarbonProvision")?.sheet ?? primarySheet,
      category: "Compliance ETS & CBAM",
      title: "IAS 37 / IFRS S2 Accrued Carbon Provision Adequacy (>= Compliance Liability)",
      expectedValue: effEtsLiab,
      actualValue: accruedProv,
      variance: diff,
      unit: "MONEY",
      currency,
      status,
      detail: `Accrued Balance Sheet Carbon Provision (${formatCarbonMoney(accruedProv, currency)}) vs Computed Compliance Liability (${formatCarbonMoney(effEtsLiab, currency)}).`,
      refs: collectRefs("accruedCarbonProvision", "etsComplianceLiability"),
    });
  }

  // CBAM Border Tax Proof
  let computedCbam: number | undefined;
  if (cbamTonnes !== undefined && carbonPrice !== undefined && carbonPrice > 0) {
    const spread = Math.max(0, carbonPrice - (cbamOriginPrice ?? 0));
    computedCbam = Math.max(0, cbamTonnes) * spread;
    if (cbamLiab !== undefined) {
      const diff = cbamLiab - computedCbam;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(computedCbam) * 0.005);
      addCheck({
        id: "CARBON-CBAM-PROOF",
        kind: "CARBON_ETS_LIABILITY",
        sheetName: getRef("cbamBorderLiability")?.sheet ?? primarySheet,
        category: "Compliance ETS & CBAM",
        title: "EU CBAM Border Tax Liability Proof (CBAM Tonnes × (EU ETS Price − Origin Price))",
        expectedValue: computedCbam,
        actualValue: cbamLiab,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `${formatTonnes(cbamTonnes)} × ${currency} ${spread.toFixed(2)}/t spread = ${formatCarbonMoney(computedCbam, currency)} vs Reported ${formatCarbonMoney(cbamLiab, currency)}.`,
        refs: collectRefs("cbamImportTonnes", "complianceCarbonPrice", "cbamOriginCarbonPrice", "cbamBorderLiability"),
      });
    }
  }

  // Carbon Cost EBITDA Impact Proof & Gate
  const totalCarbonCost = (effEtsLiab ?? 0) + (cbamLiab ?? computedCbam ?? 0);
  let computedCarbonEbitdaPct: number | undefined;
  const hasCarbonCost = effEtsLiab !== undefined || cbamLiab !== undefined || computedCbam !== undefined;
  if (ebitda !== undefined && ebitda > 0 && hasCarbonCost) {
    computedCarbonEbitdaPct = (totalCarbonCost / ebitda) * 100;
    if (carbonEbitdaPct !== undefined) {
      const diff = carbonEbitdaPct - computedCarbonEbitdaPct;
      addCheck({
        id: "CARBON-EBITDA-IMPACT-PROOF",
        kind: "CARBON_ETS_LIABILITY",
        sheetName: getRef("carbonCostEbitdaPct")?.sheet ?? primarySheet,
        category: "Compliance ETS & CBAM",
        title: "Carbon Cost / EBITDA Margin Impact Proof",
        expectedValue: computedCarbonEbitdaPct,
        actualValue: carbonEbitdaPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Total Carbon Cost (${formatCarbonMoney(totalCarbonCost, currency)}) / EBITDA (${formatCarbonMoney(ebitda, currency)}) = ${computedCarbonEbitdaPct.toFixed(2)}% vs Reported ${carbonEbitdaPct.toFixed(2)}%.`,
        refs: collectRefs("etsComplianceLiability", "cbamBorderLiability", "ebitdaForCarbon", "carbonCostEbitdaPct"),
      });
    }
  }
  const effCarbonEbitdaPct =
    computedCarbonEbitdaPct !== undefined && carbonEbitdaPct !== undefined
      ? Math.max(computedCarbonEbitdaPct, carbonEbitdaPct)
      : (carbonEbitdaPct ?? computedCarbonEbitdaPct);
  if (ebitda !== undefined && ebitda <= 0 && totalCarbonCost > 0) {
    addCheck({
      id: "CARBON-EBITDA-IMPACT-GATE",
      kind: "CARBON_ETS_LIABILITY",
      sheetName: getRef("ebitdaForCarbon")?.sheet ?? primarySheet,
      category: "Compliance ETS & CBAM",
      title: `Carbon Cost EBITDA Burden Gate (<= ${maxCarbonEbitdaPct.toFixed(1)}% PASS, non-overridable FAIL > 25.0%)`,
      expectedValue: maxCarbonEbitdaPct,
      actualValue: 100,
      unit: "PCT",
      currency,
      status: "FAIL",
      detail: `SOLVENCY TRANSITION STRESS: Non-positive EBITDA (${formatCarbonMoney(ebitda, currency)}) cannot absorb ${formatCarbonMoney(totalCarbonCost, currency)} of cash carbon compliance liability!`,
      refs: collectRefs("ebitdaForCarbon", "etsComplianceLiability", "cbamBorderLiability"),
    });
  } else if (effCarbonEbitdaPct !== undefined) {
    const status: CarbonEtsCheckStatus = effCarbonEbitdaPct > 25.0 ? "FAIL" : effCarbonEbitdaPct > maxCarbonEbitdaPct ? "WARNING" : "PASS";
    addCheck({
      id: "CARBON-EBITDA-IMPACT-GATE",
      kind: "CARBON_ETS_LIABILITY",
      sheetName: getRef("carbonCostEbitdaPct")?.sheet ?? primarySheet,
      category: "Compliance ETS & CBAM",
      title: `Carbon Cost EBITDA Burden Gate (<= ${maxCarbonEbitdaPct.toFixed(1)}% PASS, non-overridable FAIL > 25.0%)`,
      expectedValue: maxCarbonEbitdaPct,
      actualValue: effCarbonEbitdaPct,
      variance: effCarbonEbitdaPct - maxCarbonEbitdaPct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Carbon compliance burden (${effCarbonEbitdaPct.toFixed(2)}% of EBITDA) stays within <= ${maxCarbonEbitdaPct.toFixed(1)}%.`
          : status === "WARNING"
            ? `WATCH: Carbon compliance burden (${effCarbonEbitdaPct.toFixed(2)}% of EBITDA) exceeds ${maxCarbonEbitdaPct.toFixed(1)}% margin threshold.`
            : `SOLVENCY TRANSITION STRESS: Carbon cost consumes ${effCarbonEbitdaPct.toFixed(2)}% of EBITDA (> 25% ceiling)!`,
      refs: collectRefs("carbonCostEbitdaPct", "etsComplianceLiability", "ebitdaForCarbon"),
    });
  }

  // ── 3. VCM OFFSET RETIREMENT & SBTi INTEGRITY ──
  if (effGrossGhg !== undefined && retiredOffsets !== undefined && netReported !== undefined) {
    const expNet = effGrossGhg - Math.abs(retiredOffsets);
    const diff = netReported - expNet;
    const tol = Math.max(10, Math.abs(effGrossGhg) * 0.005);
    addCheck({
      id: "CARBON-NET-REPORTED-BRIDGE",
      kind: "CARBON_VCM_OFFSETS",
      sheetName: getRef("netReportedEmissionsTonnes")?.sheet ?? primarySheet,
      category: "VCM Offsets & Net-Zero Integrity",
      title: "Net Reported Emissions Bridge (Gross GHG − Retired Offsets = Net Emissions)",
      expectedValue: expNet,
      actualValue: netReported,
      variance: diff,
      unit: "TONNES",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `Gross (${formatTonnes(effGrossGhg)}) − Retired Offsets (${formatTonnes(retiredOffsets)}) = ${formatTonnes(expNet)} vs Reported ${formatTonnes(netReported)}.`,
      refs: collectRefs("totalGhgEmissionsTonnes", "retiredOffsetsTonnes", "netReportedEmissionsTonnes"),
    });
  }

  let computedOffsetRelPct: number | undefined;
  if (retiredOffsets !== undefined && effGrossGhg !== undefined && effGrossGhg > 0) {
    computedOffsetRelPct = (Math.abs(retiredOffsets) / effGrossGhg) * 100;
    if (offsetRelPct !== undefined) {
      const diff = offsetRelPct - computedOffsetRelPct;
      addCheck({
        id: "CARBON-OFFSET-RELIANCE-PROOF",
        kind: "CARBON_VCM_OFFSETS",
        sheetName: getRef("offsetReliancePct")?.sheet ?? primarySheet,
        category: "VCM Offsets & Net-Zero Integrity",
        title: "Offset Reliance Proof (Retired Offsets / Gross Emissions)",
        expectedValue: computedOffsetRelPct,
        actualValue: offsetRelPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Computed Offset Reliance = ${computedOffsetRelPct.toFixed(2)}% vs Reported ${offsetRelPct.toFixed(2)}%.`,
        refs: collectRefs("retiredOffsetsTonnes", "totalGhgEmissionsTonnes", "offsetReliancePct"),
      });
    }
  }
  const effOffsetRelPct =
    computedOffsetRelPct !== undefined && offsetRelPct !== undefined
      ? Math.max(computedOffsetRelPct, offsetRelPct)
      : (offsetRelPct ?? computedOffsetRelPct);
  if (effOffsetRelPct !== undefined) {
    const status: CarbonEtsCheckStatus = effOffsetRelPct > 50.0 ? "FAIL" : effOffsetRelPct > maxOffsetReliancePct ? "WARNING" : "PASS";
    addCheck({
      id: "CARBON-OFFSET-RELIANCE-GATE",
      kind: "CARBON_VCM_OFFSETS",
      sheetName: getRef("offsetReliancePct")?.sheet ?? getRef("retiredOffsetsTonnes")?.sheet ?? primarySheet,
      category: "VCM Offsets & Net-Zero Integrity",
      title: `SBTi Offset Reliance Cap (<= ${maxOffsetReliancePct.toFixed(1)}% PASS, non-overridable FAIL > 50.0% Greenwashing)`,
      expectedValue: maxOffsetReliancePct,
      actualValue: effOffsetRelPct,
      variance: effOffsetRelPct - maxOffsetReliancePct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Offset reliance (${effOffsetRelPct.toFixed(2)}%) respects SBTi <= ${maxOffsetReliancePct.toFixed(1)}% residual neutralization cap.`
          : status === "WARNING"
            ? `WATCH: Offset reliance (${effOffsetRelPct.toFixed(2)}%) exceeds ${maxOffsetReliancePct.toFixed(1)}% SBTi residual threshold.`
            : `GREENWASHING RED FLAG: Offset reliance (${effOffsetRelPct.toFixed(2)}%) exceeds 50.0% of gross emissions!`,
      refs: collectRefs("offsetReliancePct", "retiredOffsetsTonnes"),
    });
  }

  if (removalSharePct !== undefined) {
    const status: CarbonEtsCheckStatus = removalSharePct < 5.0 ? "FAIL" : removalSharePct < 20.0 ? "WARNING" : "PASS";
    addCheck({
      id: "CARBON-REMOVAL-QUALITY-GATE",
      kind: "CARBON_VCM_OFFSETS",
      sheetName: getRef("carbonRemovalSharePct")?.sheet ?? primarySheet,
      category: "VCM Offsets & Net-Zero Integrity",
      title: "Carbon Removal Mix Quality Gate (>= 20.0% PASS, FAIL < 5.0%)",
      expectedValue: 20.0,
      actualValue: removalSharePct,
      variance: removalSharePct - 20.0,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Permanent carbon removal share (${removalSharePct.toFixed(2)}%) clears >= 20.0% Oxford/SBTi quality tier.`
          : status === "WARNING"
            ? `WATCH: Carbon removal share (${removalSharePct.toFixed(2)}%) is below 20.0% target.`
            : `LOW-INTEGRITY OFFSETS: Carbon removal share (${removalSharePct.toFixed(2)}%) is below 5.0% floor!`,
      refs: collectRefs("carbonRemovalSharePct"),
    });
  }

  if (verifiedRegPct !== undefined) {
    const status: CarbonEtsCheckStatus = verifiedRegPct < 80.0 ? "FAIL" : verifiedRegPct < 95.0 ? "WARNING" : "PASS";
    addCheck({
      id: "CARBON-REGISTRY-VERIFICATION-GATE",
      kind: "CARBON_VCM_OFFSETS",
      sheetName: getRef("verifiedRegistrySharePct")?.sheet ?? primarySheet,
      category: "VCM Offsets & Net-Zero Integrity",
      title: "VCM Registry Verification Gate (Verra/GS/Puro >= 95.0% PASS, FAIL < 80.0%)",
      expectedValue: 95.0,
      actualValue: verifiedRegPct,
      variance: verifiedRegPct - 95.0,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: ${verifiedRegPct.toFixed(2)}% of retired credits carry tier-1 registry verification.`
          : status === "WARNING"
            ? `WATCH: Verified registry share (${verifiedRegPct.toFixed(2)}%) is below 95.0% assurance bar.`
            : `ASSURANCE FAILURE: Only ${verifiedRegPct.toFixed(2)}% of offsets are tier-1 registry verified (< 80% floor)!`,
      refs: collectRefs("verifiedRegistrySharePct"),
    });
  }

  // ── 4. MULTI-FACILITY ETS COMPLIANCE SCHEDULE ──
  let schedTotalVer: number | undefined;
  let schedTotalFree: number | undefined;
  let schedTotalDef: number | undefined;
  let schedTotalCost: number | undefined;

  if (facilities.length > 0) {
    const primaryIdx = facilities[0]!.tableIdx;
    const distinctTables = new Set(facilities.map((f) => f.tableIdx));
    const multiTbl = distinctTables.size > 1;
    if (multiTbl) warnings.push(`Multiple Facility ETS tables (${distinctTables.size}) detected; headline reconciliation scoped to primary table.`);
    const tid = (t: number) => (multiTbl ? `-T${t}` : "");

    const seen = new Set<string>();
    let dupIdx = 0;
    for (const f of facilities) {
      const k = `${f.tableIdx}:${f.facilityName.toLowerCase()}`;
      if (seen.has(k)) {
        dupIdx++;
        addCheck({
          id: dupIdx === 1 ? `CARBON-SCHED-DUP${tid(f.tableIdx)}` : `CARBON-SCHED-DUP-${dupIdx}${tid(f.tableIdx)}`,
          kind: "CARBON_FACILITY_SCHEDULE",
          sheetName: f.refs.verifiedEmissionsTonnes?.sheet ?? primarySheet,
          category: "Facility ETS Schedule",
          title: `Duplicate Facility in ETS Schedule (${f.facilityName})`,
          unit: "TONNES",
          currency,
          status: "FAIL",
          detail: `Facility "${f.facilityName}" appears multiple times in the same ETS compliance schedule.`,
          refs: [f.refs.verifiedEmissionsTonnes, f.refs.complianceCost].filter(Boolean) as CarbonEtsCellRef[],
        });
      }
      seen.add(k);

      if (f.verifiedEmissionsTonnes !== undefined && f.verifiedEmissionsTonnes < 0) {
        addCheck({
          id: `CARBON-SCHED-NEG-VER-${f.row}${tid(f.tableIdx)}`,
          kind: "CARBON_FACILITY_SCHEDULE",
          sheetName: f.refs.verifiedEmissionsTonnes?.sheet ?? primarySheet,
          category: "Facility ETS Schedule",
          title: `Negative Verified Emissions — ${f.facilityName}`,
          expectedValue: 0,
          actualValue: f.verifiedEmissionsTonnes,
          unit: "TONNES",
          currency,
          status: "FAIL",
          detail: `Facility "${f.facilityName}" reports negative verified emissions (${formatTonnes(f.verifiedEmissionsTonnes)}).`,
          refs: f.refs.verifiedEmissionsTonnes ? [f.refs.verifiedEmissionsTonnes] : [],
        });
      }
      if (f.freeAllocationTonnes !== undefined && f.freeAllocationTonnes < 0) {
        addCheck({
          id: `CARBON-SCHED-NEG-FREE-${f.row}${tid(f.tableIdx)}`,
          kind: "CARBON_FACILITY_SCHEDULE",
          sheetName: f.refs.freeAllocationTonnes?.sheet ?? primarySheet,
          category: "Facility ETS Schedule",
          title: `Negative Free Allocation — ${f.facilityName}`,
          expectedValue: 0,
          actualValue: f.freeAllocationTonnes,
          unit: "TONNES",
          currency,
          status: "FAIL",
          detail: `Facility "${f.facilityName}" reports negative free allocation (${formatTonnes(f.freeAllocationTonnes)}).`,
          refs: f.refs.freeAllocationTonnes ? [f.refs.freeAllocationTonnes] : [],
        });
      }
      if (f.complianceCost !== undefined && f.complianceCost < 0) {
        addCheck({
          id: `CARBON-SCHED-NEG-COST-${f.row}${tid(f.tableIdx)}`,
          kind: "CARBON_FACILITY_SCHEDULE",
          sheetName: f.refs.complianceCost?.sheet ?? primarySheet,
          category: "Facility ETS Schedule",
          title: `Negative Compliance Cost — ${f.facilityName}`,
          expectedValue: 0,
          actualValue: f.complianceCost,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Facility "${f.facilityName}" reports negative compliance cost (${formatCarbonMoney(f.complianceCost, currency)}).`,
          refs: f.refs.complianceCost ? [f.refs.complianceCost] : [],
        });
      }
      if (f.carbonPricePerTonne !== undefined && f.carbonPricePerTonne <= 0) {
        addCheck({
          id: `CARBON-SCHED-NONPOS-PRICE-${f.row}${tid(f.tableIdx)}`,
          kind: "CARBON_FACILITY_SCHEDULE",
          sheetName: f.refs.verifiedEmissionsTonnes?.sheet ?? primarySheet,
          category: "Facility ETS Schedule",
          title: `Non-Positive Carbon Price — ${f.facilityName}`,
          expectedValue: 1,
          actualValue: f.carbonPricePerTonne,
          unit: "PRICE",
          currency,
          status: "FAIL",
          detail: `Facility "${f.facilityName}" reports non-positive carbon price (${f.carbonPricePerTonne}).`,
          refs: [f.refs.verifiedEmissionsTonnes, f.refs.complianceCost].filter(Boolean) as CarbonEtsCellRef[],
        });
      }
      if (f.hedgedPct !== undefined && (f.hedgedPct < 0 || f.hedgedPct > 100)) {
        addCheck({
          id: `CARBON-SCHED-HEDGE-RANGE-${f.row}${tid(f.tableIdx)}`,
          kind: "CARBON_FACILITY_SCHEDULE",
          sheetName: f.refs.verifiedEmissionsTonnes?.sheet ?? primarySheet,
          category: "Facility ETS Schedule",
          title: `Out-of-Range Hedged % — ${f.facilityName}`,
          expectedValue: 100,
          actualValue: f.hedgedPct,
          unit: "PCT",
          currency,
          status: "FAIL",
          detail: `Facility "${f.facilityName}" reports Hedged % of ${f.hedgedPct.toFixed(2)}% (must be within [0%, 100%]).`,
          refs: [f.refs.verifiedEmissionsTonnes, f.refs.complianceCost].filter(Boolean) as CarbonEtsCellRef[],
        });
      }

      if (f.verifiedEmissionsTonnes !== undefined && f.freeAllocationTonnes !== undefined && f.netDeficitTonnes !== undefined) {
        const expDef = f.verifiedEmissionsTonnes - f.freeAllocationTonnes;
        const diff = f.netDeficitTonnes - expDef;
        const tol = Math.max(10, Math.abs(f.verifiedEmissionsTonnes) * 0.005);
        addCheck({
          id: `CARBON-SCHED-DEF-${f.row}${tid(f.tableIdx)}`,
          kind: "CARBON_FACILITY_SCHEDULE",
          sheetName: f.refs.netDeficitTonnes?.sheet ?? primarySheet,
          category: "Facility ETS Schedule",
          title: `Facility Net Deficit Proof — ${f.facilityName}`,
          expectedValue: expDef,
          actualValue: f.netDeficitTonnes,
          variance: diff,
          unit: "TONNES",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Verified (${formatTonnes(f.verifiedEmissionsTonnes)}) − Free (${formatTonnes(f.freeAllocationTonnes)}) = ${formatTonnes(expDef)} vs Reported ${formatTonnes(f.netDeficitTonnes)}.`,
          refs: [f.refs.verifiedEmissionsTonnes, f.refs.freeAllocationTonnes, f.refs.netDeficitTonnes].filter(Boolean) as CarbonEtsCellRef[],
        });
      }

      const facDef = f.netDeficitTonnes ?? (f.verifiedEmissionsTonnes !== undefined && f.freeAllocationTonnes !== undefined ? f.verifiedEmissionsTonnes - f.freeAllocationTonnes : undefined);
      const facPrice = f.carbonPricePerTonne ?? carbonPrice;
      if (facDef !== undefined && facPrice !== undefined && facPrice > 0 && f.complianceCost !== undefined) {
        const expCost = Math.max(0, facDef) * facPrice;
        const diff = f.complianceCost - expCost;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(expCost) * 0.005);
        addCheck({
          id: `CARBON-SCHED-COST-${f.row}${tid(f.tableIdx)}`,
          kind: "CARBON_FACILITY_SCHEDULE",
          sheetName: f.refs.complianceCost?.sheet ?? primarySheet,
          category: "Facility ETS Schedule",
          title: `Facility Compliance Cost Proof — ${f.facilityName}`,
          expectedValue: expCost,
          actualValue: f.complianceCost,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `${formatTonnes(Math.max(0, facDef))} × ${currency} ${facPrice.toFixed(2)}/t = ${formatCarbonMoney(expCost, currency)} vs Reported ${formatCarbonMoney(f.complianceCost, currency)}.`,
          refs: [f.refs.netDeficitTonnes, f.refs.complianceCost].filter(Boolean) as CarbonEtsCellRef[],
        });
      }
    }

    const pRows = facilities.filter((f) => f.tableIdx === primaryIdx);
    if (pRows.some((r) => r.verifiedEmissionsTonnes !== undefined)) schedTotalVer = pRows.reduce((a, r) => a + (r.verifiedEmissionsTonnes ?? 0), 0);
    if (pRows.some((r) => r.freeAllocationTonnes !== undefined)) schedTotalFree = pRows.reduce((a, r) => a + (r.freeAllocationTonnes ?? 0), 0);
    if (pRows.some((r) => r.netDeficitTonnes !== undefined)) schedTotalDef = pRows.reduce((a, r) => a + (r.netDeficitTonnes ?? 0), 0);
    if (pRows.some((r) => r.complianceCost !== undefined)) schedTotalCost = pRows.reduce((a, r) => a + (r.complianceCost ?? 0), 0);

    for (const ft of footings) {
      const slice = facilities.slice(ft.start, ft.end);
      if (ft.verified) {
        const s = slice.reduce((a, r) => a + (r.verifiedEmissionsTonnes ?? 0), 0);
        const diff = ft.verified.value - s;
        addCheck({
          id: `CARBON-SCHED-FOOT-VER${tid(ft.tableIdx)}`,
          kind: "CARBON_FACILITY_SCHEDULE",
          sheetName: ft.sheet,
          category: "Facility ETS Schedule",
          title: "Facility Schedule Verified Emissions Footing Proof",
          expectedValue: s,
          actualValue: ft.verified.value,
          variance: diff,
          unit: "TONNES",
          currency,
          status: Math.abs(diff) <= Math.max(10, Math.abs(s) * 0.005) ? "PASS" : "FAIL",
          detail: `Sum of Facility Verified Emissions (${formatTonnes(s)}) vs Total Row (${formatTonnes(ft.verified.value)}).`,
          refs: [ft.verified.ref],
        });
      }
      if (ft.freeAlloc) {
        const s = slice.reduce((a, r) => a + (r.freeAllocationTonnes ?? 0), 0);
        const diff = ft.freeAlloc.value - s;
        addCheck({
          id: `CARBON-SCHED-FOOT-FREE${tid(ft.tableIdx)}`,
          kind: "CARBON_FACILITY_SCHEDULE",
          sheetName: ft.sheet,
          category: "Facility ETS Schedule",
          title: "Facility Schedule Free Allocation Footing Proof",
          expectedValue: s,
          actualValue: ft.freeAlloc.value,
          variance: diff,
          unit: "TONNES",
          currency,
          status: Math.abs(diff) <= Math.max(10, Math.abs(s) * 0.005) ? "PASS" : "FAIL",
          detail: `Sum of Free Allocation (${formatTonnes(s)}) vs Total Row (${formatTonnes(ft.freeAlloc.value)}).`,
          refs: [ft.freeAlloc.ref],
        });
      }
      if (ft.netDeficit) {
        const s = slice.reduce((a, r) => a + (r.netDeficitTonnes ?? 0), 0);
        const diff = ft.netDeficit.value - s;
        addCheck({
          id: `CARBON-SCHED-FOOT-DEF${tid(ft.tableIdx)}`,
          kind: "CARBON_FACILITY_SCHEDULE",
          sheetName: ft.sheet,
          category: "Facility ETS Schedule",
          title: "Facility Schedule Net Deficit Footing Proof",
          expectedValue: s,
          actualValue: ft.netDeficit.value,
          variance: diff,
          unit: "TONNES",
          currency,
          status: Math.abs(diff) <= Math.max(10, Math.abs(s) * 0.005) ? "PASS" : "FAIL",
          detail: `Sum of Facility Net Deficits (${formatTonnes(s)}) vs Total Row (${formatTonnes(ft.netDeficit.value)}).`,
          refs: [ft.netDeficit.ref],
        });
      }
      if (ft.cost) {
        const s = slice.reduce((a, r) => a + (r.complianceCost ?? 0), 0);
        const diff = ft.cost.value - s;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(s) * 0.005);
        addCheck({
          id: `CARBON-SCHED-FOOT-COST${tid(ft.tableIdx)}`,
          kind: "CARBON_FACILITY_SCHEDULE",
          sheetName: ft.sheet,
          category: "Facility ETS Schedule",
          title: "Facility Schedule Compliance Cost Footing Proof",
          expectedValue: s,
          actualValue: ft.cost.value,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Sum of Facility Compliance Costs (${formatCarbonMoney(s, currency)}) vs Total Row (${formatCarbonMoney(ft.cost.value, currency)}).`,
          refs: [ft.cost.ref],
        });
      }
    }

    if (schedTotalVer !== undefined && verifiedEts !== undefined) {
      const diff = schedTotalVer - verifiedEts;
      addCheck({
        id: "CARBON-SCHED-HEADLINE-VER",
        kind: "CARBON_FACILITY_SCHEDULE",
        sheetName: pRows[0]?.refs.verifiedEmissionsTonnes?.sheet ?? primarySheet,
        category: "Facility ETS Schedule",
        title: "Facility Schedule Verified Emissions Reconciles to Headline",
        expectedValue: verifiedEts,
        actualValue: schedTotalVer,
        variance: diff,
        unit: "TONNES",
        currency,
        status: Math.abs(diff) <= Math.max(10, Math.abs(verifiedEts) * 0.005) ? "PASS" : "FAIL",
        detail: `Schedule Verified (${formatTonnes(schedTotalVer)}) vs Headline Verified ETS (${formatTonnes(verifiedEts)}).`,
        refs: collectRefs("verifiedEtsEmissionsTonnes"),
      });
    }
    if (schedTotalFree !== undefined && freeAlloc !== undefined) {
      const withBanked = bankedAlloc !== undefined && bankedAlloc > 0 ? freeAlloc + bankedAlloc : undefined;
      const targetFree =
        withBanked !== undefined && Math.abs(schedTotalFree - withBanked) < Math.abs(schedTotalFree - freeAlloc)
          ? withBanked
          : freeAlloc;
      const diff = schedTotalFree - targetFree;
      addCheck({
        id: "CARBON-SCHED-HEADLINE-FREE",
        kind: "CARBON_FACILITY_SCHEDULE",
        sheetName: pRows[0]?.refs.freeAllocationTonnes?.sheet ?? primarySheet,
        category: "Facility ETS Schedule",
        title: "Facility Schedule Free Allocation Reconciles to Headline",
        expectedValue: targetFree,
        actualValue: schedTotalFree,
        variance: diff,
        unit: "TONNES",
        currency,
        status: Math.abs(diff) <= Math.max(10, Math.abs(targetFree) * 0.005) ? "PASS" : "FAIL",
        detail: `Schedule Free Allocation (${formatTonnes(schedTotalFree)}) vs Headline ${targetFree === withBanked ? "Free + Banked" : "Free Allocation"} (${formatTonnes(targetFree)}).`,
        refs: collectRefs("freeEtsAllocationTonnes", "bankedAllowancesTonnes"),
      });
    }
    if (schedTotalDef !== undefined && effDeficit !== undefined) {
      const diff = schedTotalDef - effDeficit;
      addCheck({
        id: "CARBON-SCHED-HEADLINE-DEF",
        kind: "CARBON_FACILITY_SCHEDULE",
        sheetName: pRows[0]?.refs.netDeficitTonnes?.sheet ?? primarySheet,
        category: "Facility ETS Schedule",
        title: "Facility Schedule Net Deficit Reconciles to Headline",
        expectedValue: effDeficit,
        actualValue: schedTotalDef,
        variance: diff,
        unit: "TONNES",
        currency,
        status: Math.abs(diff) <= Math.max(10, Math.abs(effDeficit) * 0.005) ? "PASS" : "FAIL",
        detail: `Schedule Net Deficit (${formatTonnes(schedTotalDef)}) vs Headline Net Deficit (${formatTonnes(effDeficit)}).`,
        refs: collectRefs("netAllowanceDeficitTonnes"),
      });
    }
    if (schedTotalCost !== undefined && etsLiab !== undefined) {
      const diff = schedTotalCost - etsLiab;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(etsLiab) * 0.005);
      addCheck({
        id: "CARBON-SCHED-HEADLINE-COST",
        kind: "CARBON_FACILITY_SCHEDULE",
        sheetName: pRows[0]?.refs.complianceCost?.sheet ?? primarySheet,
        category: "Facility ETS Schedule",
        title: "Facility Schedule Compliance Cost Reconciles to Headline ETS Liability",
        expectedValue: etsLiab,
        actualValue: schedTotalCost,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Schedule Cost (${formatCarbonMoney(schedTotalCost, currency)}) vs Headline ETS Liability (${formatCarbonMoney(etsLiab, currency)}).`,
        refs: collectRefs("etsComplianceLiability"),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const totalChecks = checks.length;

  const hasCritical = checks.some(
    (c) =>
      c.status === "FAIL" &&
      (c.kind === "CARBON_EVAL_ERROR" ||
        c.id === "CARBON-SBTI-PACE-GATE" ||
        c.id === "CARBON-HEDGE-COV-GATE" ||
        c.id === "CARBON-IAS37-PROVISION-PROOF" ||
        c.id === "CARBON-EBITDA-IMPACT-GATE" ||
        c.id === "CARBON-OFFSET-RELIANCE-GATE" ||
        c.id === "CARBON-REMOVAL-QUALITY-GATE" ||
        c.id === "CARBON-REGISTRY-VERIFICATION-GATE" ||
        c.id === "CARBON-ETS-LIABILITY-PROOF" ||
        c.id === "CARBON-CBAM-PROOF" ||
        c.id === "CARBON-INTENSITY-PROOF" ||
        c.id.endsWith("-NEG") ||
        c.id.endsWith("-NONPOS") ||
        c.id.endsWith("-RANGE") ||
        c.id.endsWith("-BRIDGE") ||
        c.id.startsWith("CARBON-SCHED-")),
  );

  let carbonScore = totalChecks === 0 ? 0 : Math.round(((passCount + warningCount * 0.6) / totalChecks) * 100);
  if (hasCritical && carbonScore > 55) carbonScore = 55;
  carbonScore = Math.max(0, Math.min(100, carbonScore));

  const carbonGrade: CarbonEtsMetrics["carbonGrade"] =
    carbonScore >= 95 ? "A+" : carbonScore >= 85 ? "A" : carbonScore >= 75 ? "B" : carbonScore >= 65 ? "C" : carbonScore >= 50 ? "D" : "F";
  const overallStatus: CarbonEtsAuditReport["overallStatus"] =
    totalChecks === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  if (totalChecks === 0) warnings.push("Carbon / ETS anchors were detected, but insufficient paired metrics were present to run deterministic proofs.");

  return {
    version: CROSSFOOT_VERSION,
    sourceName,
    sourceKind,
    evaluatedAtIso: new Date().toISOString(),
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency,
      scope1EmissionsTonnes: scope1,
      scope2EmissionsTonnes: scope2,
      scope12EmissionsTonnes: effScope12,
      scope3EmissionsTonnes: scope3,
      totalGhgEmissionsTonnes: effGrossGhg,
      priorYearEmissionsTonnes: priorGhg,
      yoyReductionPct: yoyRedPct ?? computedYoyRed,
      revenueForIntensity: revForInt,
      carbonIntensityPerM: intensity ?? computedIntensity,
      verifiedEtsEmissionsTonnes: verifiedEts,
      freeEtsAllocationTonnes: freeAlloc,
      bankedAllowancesTonnes: bankedAlloc,
      netAllowanceDeficitTonnes: effDeficit,
      freeAllocationCoveragePct: freeCovPct ?? computedFreeCovPct,
      complianceCarbonPrice: carbonPrice,
      etsComplianceLiability: effEtsLiab,
      hedgedAllowancesTonnes: hedgedTonnes,
      etsHedgeCoveragePct: hedgeCovPct ?? computedHedgePct,
      accruedCarbonProvision: accruedProv,
      ebitdaForCarbon: ebitda,
      carbonCostEbitdaPct: carbonEbitdaPct ?? computedCarbonEbitdaPct,
      cbamImportTonnes: cbamTonnes,
      cbamOriginCarbonPrice: cbamOriginPrice,
      cbamBorderLiability: cbamLiab ?? computedCbam,
      retiredOffsetsTonnes: retiredOffsets,
      netReportedEmissionsTonnes: netReported,
      offsetReliancePct: offsetRelPct ?? computedOffsetRelPct,
      carbonRemovalSharePct: removalSharePct,
      verifiedRegistrySharePct: verifiedRegPct,
      facilityCount: overallStatus === "INCOMPLETE" ? 0 : facilities.length,
      scheduleTotalVerifiedTonnes: schedTotalVer,
      scheduleTotalFreeTonnes: schedTotalFree,
      scheduleTotalDeficitTonnes: schedTotalDef,
      scheduleTotalComplianceCost: schedTotalCost,
      carbonScore,
      carbonGrade,
    },
    checks,
    facilities: overallStatus === "INCOMPLETE" ? [] : facilities,
    warnings,
  };
}

function escMdInline(s: string): string {
  return s
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
    .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/[\r\n]+/g, " ")
    .replace(/[\\|`[\]()<>]/g, (ch) => `\\${ch}`);
}

function escMdCodeSpan(s: string): string {
  const clean = s
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
    .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/[\r\n`]+/g, " ");
  return `\`${clean}\``;
}

export function renderCarbonEtsTransitionMarkdown(
  report: CarbonEtsAuditReport,
  engagement?: { clientName?: string; engagementPeriod?: string; periodLabel?: string; preparedBy?: string; reviewer?: string },
): string {
  const m = report.metrics;
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const periodStr = engagement?.engagementPeriod ?? engagement?.periodLabel;
  const lines: string[] = [
    `# Crossfoot Institutional Carbon Credits, ETS & SBTi Net-Zero Transition Liability Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${report.version} (HISTORIC Enterprise Super-Engine #40 · 1,750 Canonical Functions!)`,
    `- **Source:** ${escMdCodeSpan(report.sourceName)} (${report.sourceKind.toUpperCase()})`,
  ];
  if (engagement?.clientName) lines.push(`- **Entity / Issuer:** ${escMdInline(engagement.clientName)}`);
  if (periodStr) lines.push(`- **Period:** ${escMdInline(periodStr)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMdInline(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMdInline(engagement.reviewer)}`);
  lines.push(
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.carbonScore}/100 (${m.carbonGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive Carbon ETS, CBAM & SBTi Transition Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| Scope 1 / Scope 2 / Scope 3 / Total GHG | ${formatTonnes(m.scope1EmissionsTonnes)} / ${formatTonnes(m.scope2EmissionsTonnes)} / ${formatTonnes(m.scope3EmissionsTonnes)} / ${formatTonnes(m.totalGhgEmissionsTonnes)} |`,
    `| YoY Reduction (SBTi) / Carbon Intensity | ${fp(m.yoyReductionPct)} / ${m.carbonIntensityPerM !== undefined ? `${m.carbonIntensityPerM.toFixed(1)} t/${m.currency}M` : "—"} |`,
    `| Verified ETS / Free Alloc / Net Deficit / Free Cov | ${formatTonnes(m.verifiedEtsEmissionsTonnes)} / ${formatTonnes(m.freeEtsAllocationTonnes)} / ${formatTonnes(m.netAllowanceDeficitTonnes)} / ${fp(m.freeAllocationCoveragePct)} |`,
    `| ETS Liability / IAS 37 Provision / CBAM / Hedge Cov | ${formatCarbonMoney(m.etsComplianceLiability, m.currency)} / ${formatCarbonMoney(m.accruedCarbonProvision, m.currency)} / ${formatCarbonMoney(m.cbamBorderLiability, m.currency)} / ${fp(m.etsHedgeCoveragePct)} |`,
    `| Retired Offsets / Reliance / Removal Mix / Registry Ver | ${formatTonnes(m.retiredOffsetsTonnes)} / ${fp(m.offsetReliancePct)} / ${fp(m.carbonRemovalSharePct)} / ${fp(m.verifiedRegistrySharePct)} |`,
    "",
  );
  if (report.facilities.length > 0) {
    lines.push(
      "## Facility / Jurisdiction ETS Compliance Schedule",
      "",
      "| Facility | Scheme | Verified (tCO2e) | Free Alloc | Net Deficit | Carbon Price | Compliance Cost | Hedged |",
      "|---|---|---:|---:|---:|---:|---:|---:|",
    );
    for (const f of report.facilities) {
      lines.push(
        `| ${escMdInline(f.facilityName)} | ${escMdInline(f.etsScheme ?? "—")} | ${formatTonnes(f.verifiedEmissionsTonnes)} | ${formatTonnes(f.freeAllocationTonnes)} | ${formatTonnes(f.netDeficitTonnes)} | ${f.carbonPricePerTonne !== undefined ? `${m.currency} ${f.carbonPricePerTonne.toFixed(2)}` : "—"} | ${formatCarbonMoney(f.complianceCost, m.currency)} | ${fp(f.hedgedPct)} |`,
      );
    }
    lines.push("");
  }
  lines.push(
    "## Deterministic Carbon ETS & Transition Proofs",
    "",
    "| ID | Status | Category | Check | Detail |",
    "|---|---|---|---|---|",
  );
  for (const c of report.checks) {
    lines.push(`| ${escMdInline(c.id)} | **${c.status}** | ${escMdInline(c.category)} | ${escMdInline(c.title)} | ${escMdInline(c.detail)} |`);
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Scope Notes & Warnings", "");
    for (const w of report.warnings) lines.push(`- ${escMdInline(w)}`);
  }
  return lines.join("\n");
}
