/**
 * Crossfoot Institutional Maritime Shipping, Dry-Bulk / Tanker / LNG Fleet Financing,
 * TCE Charter-Rate, Poseidon Principles AER & Vessel Collateral LTV/ACR Engine
 * (v16.4.0 — Enterprise Super-Engine #42 · 1,770 Canonical Functions!)
 *
 * Deterministic, zero-LLM audit of Institutional Maritime Bank Syndicates, Ship Mortgage Facilities,
 * Export Credit Agency (ECA) Fleet Loans, Charter-Free Valuations & IMO/Poseidon ESG Compliance:
 *   1. Fleet Valuation, LTV, Minimum Security Value (ACR) & Scrap Floor (`SHIP_LTV_ACR`):
 *      - Fleet LTV Proof & Gate (Total Ship Debt / Fleet Charter-Free Market Value × 100 <= 65% PASS, WATCH 65..80%, non-overridable FAIL > 80%)
 *      - Asset Cover Ratio / VMC Proof & Gate (Fleet Market Value / Total Ship Debt × 100 >= 135% PASS, WATCH 115..135%, non-overridable FAIL < 115%)
 *      - Fleet Demolition / Scrap Value Proof (Total LDT × Scrap Price $/LDT = Fleet Scrap Value)
 *      - Fleet Average Age Gate (<= 12.0 yrs PASS, WATCH 12..20 yrs, non-overridable FAIL > 20.0 yrs)
 *   2. Time Charter Equivalent (TCE), Daily Cash Breakeven, DSCR & Liquidity (`SHIP_TCE_DSCR`):
 *      - TCE Rate Proof ((Gross Voyage Revenue − Voyage Expenses) / Operating Days = TCE $/day)
 *      - Daily Cash Breakeven Bridge (Daily OPEX + Daily G&A + Daily Debt Service + Daily Drydock Reserve = Daily Cash Breakeven $/day)
 *      - TCE vs Cash Breakeven Headroom Gate (TCE >= Breakeven PASS, < Breakeven cash-burn FAIL!)
 *      - Contracted Charter Coverage Gate (>= 50% PASS, WATCH 15..50%, FAIL < 15% spot-rate risk)
 *      - Fleet DSCR Proof & Gate (Fleet EBITDA / Annual Debt Service >= 1.25x PASS, WATCH 1.00..1.25x, non-overridable FAIL < 1.00x)
 *      - Minimum Free Liquidity per Vessel Gate (Unrestricted Liquidity / Vessel Count >= $1.0M/vessel PASS, WATCH $0.5M..$1.0M, non-overridable FAIL < $0.5M/vessel)
 *   3. IMO CII / Poseidon Principles AER Alignment & Fleet Utilization (`SHIP_POSEIDON_ESG`):
 *      - Poseidon Principles Alignment Delta Proof ((Actual AER − IMO Trajectory AER) / IMO Trajectory AER × 100)
 *      - Poseidon Principles Alignment Gate (<= 0.0% aligned PASS, WATCH 0..+15%, non-overridable FAIL > +15% stranded-asset risk)
 *      - Fleet Utilization / Off-Hire Gate (>= 95.0% PASS, WATCH 85..95%, FAIL < 85.0%)
 *   4. Vessel-by-Vessel Mortgage Collateral & Charter Schedule (`SHIP_VESSEL_SCHEDULE`):
 *      - Per-vessel LTV proof, ACR proof, Scrap Value proof, duplicate vessel & non-negativity checks, footings & headline reconciliations
 *   5. Fail-Closed Formula Integrity Gate (`SHIP_EVAL_ERROR`) on active contributing sheets.
 */

import { CROSSFOOT_VERSION, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export type ShipDebtCheckKind =
  | "SHIP_LTV_ACR"
  | "SHIP_TCE_DSCR"
  | "SHIP_POSEIDON_ESG"
  | "SHIP_VESSEL_SCHEDULE"
  | "SHIP_EVAL_ERROR";

export type ShipDebtCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface ShipDebtCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind: "xlsx" | "pdf";
}

export interface ShipDebtAuditCheck {
  id: string;
  kind: ShipDebtCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "X" | "RATE_DAY" | "YRS" | "AER" | "LDT";
  currency: string;
  status: ShipDebtCheckStatus;
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: ShipDebtCellRef[];
}

export interface ShipVesselRow {
  vesselName: string;
  row: number;
  tableIdx: number;
  vesselType?: string;
  ageYears?: number;
  ldt?: number;
  marketValue?: number;
  allocatedDebt?: number;
  vesselLtvPct?: number;
  vesselAcrPct?: number;
  tceDailyRate?: number;
  charterExpiry?: string;
  refs: {
    marketValue?: ShipDebtCellRef;
    allocatedDebt?: ShipDebtCellRef;
    vesselLtvPct?: ShipDebtCellRef;
    vesselAcrPct?: ShipDebtCellRef;
  };
}

export interface ShipDebtMetrics {
  currency: string;
  vesselCount?: number;
  fleetMarketValue?: number;
  totalShipDebt?: number;
  fleetLtvPct?: number;
  assetCoverRatioPct?: number;
  fleetTotalLdt?: number;
  scrapPricePerLdt?: number;
  fleetScrapValue?: number;
  fleetAvgAgeYears?: number;
  grossVoyageRevenue?: number;
  voyageExpenses?: number;
  operatingDays?: number;
  tceDailyRate?: number;
  dailyOpex?: number;
  dailyGna?: number;
  dailyDebtService?: number;
  dailyDrydockReserve?: number;
  dailyCashBreakeven?: number;
  charterCoveragePct?: number;
  fleetEbitda?: number;
  annualDebtService?: number;
  fleetDscrX?: number;
  unrestrictedLiquidity?: number;
  liquidityPerVessel?: number;
  actualAer?: number;
  imoTrajectoryAer?: number;
  poseidonDeltaPct?: number;
  fleetUtilizationPct?: number;
  scheduleVesselCount: number;
  scheduleTotalMarketValue?: number;
  scheduleTotalDebt?: number;
  scheduleTotalLdt?: number;
  shipDebtScore: number;
  shipDebtGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface ShipDebtAuditOptions {
  currency?: string;
  materiality?: number;
  maxLtvPct?: number; // default 65.0% (non-overridable FAIL > 80%)
  minAcrPct?: number; // default 135.0% (non-overridable FAIL < 115%)
  minDscrX?: number; // default 1.25x (non-overridable FAIL < 1.00x)
  minLiqPerVesselM?: number; // default 1.0 ($M/vessel; non-overridable FAIL < 0.5)
  maxFleetAgeYears?: number; // default 12.0 yrs (non-overridable FAIL > 20.0 yrs)
  maxPoseidonDeltaPct?: number; // default 0.0% (non-overridable FAIL > +15.0%)
}

export interface ShipDebtAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "combined";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: ShipDebtMetrics;
  checks: ShipDebtAuditCheck[];
  vessels: ShipVesselRow[];
  warnings: string[];
}

export interface ShipDebtAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  sourceName?: string;
  options?: ShipDebtAuditOptions;
}

type FieldKey =
  | "vesselCount"
  | "fleetMarketValue"
  | "totalShipDebt"
  | "fleetLtvPct"
  | "assetCoverRatioPct"
  | "fleetTotalLdt"
  | "scrapPricePerLdt"
  | "fleetScrapValue"
  | "fleetAvgAgeYears"
  | "grossVoyageRevenue"
  | "voyageExpenses"
  | "operatingDays"
  | "tceDailyRate"
  | "dailyOpex"
  | "dailyGna"
  | "dailyDebtService"
  | "dailyDrydockReserve"
  | "dailyCashBreakeven"
  | "charterCoveragePct"
  | "fleetEbitda"
  | "annualDebtService"
  | "fleetDscrX"
  | "unrestrictedLiquidity"
  | "liquidityPerVessel"
  | "actualAer"
  | "imoTrajectoryAer"
  | "poseidonDeltaPct"
  | "fleetUtilizationPct";

interface ExtractedField {
  value: number;
  ref: ShipDebtCellRef;
  score: number;
}

const PCT_FIELDS = new Set<FieldKey>([
  "fleetLtvPct",
  "assetCoverRatioPct",
  "charterCoveragePct",
  "poseidonDeltaPct",
  "fleetUtilizationPct",
]);

const MULT_FIELDS = new Set<FieldKey>(["fleetDscrX"]);
const UNSCALED_UNIT_FIELDS = new Set<FieldKey>([
  "vesselCount",
  "fleetAvgAgeYears",
  "operatingDays",
  "scrapPricePerLdt",
  "tceDailyRate",
  "dailyOpex",
  "dailyGna",
  "dailyDebtService",
  "dailyDrydockReserve",
  "dailyCashBreakeven",
  "actualAer",
  "imoTrajectoryAer",
]);
const LDT_FIELDS = new Set<FieldKey>(["fleetTotalLdt"]);

const DISTINCTIVE_SHIP_ANCHORS = new Set<FieldKey>([
  "fleetMarketValue",
  "totalShipDebt",
  "assetCoverRatioPct",
  "tceDailyRate",
  "dailyCashBreakeven",
  "fleetTotalLdt",
  "fleetScrapValue",
  "actualAer",
  "poseidonDeltaPct",
  "grossVoyageRevenue",
]);

const CORE_SHIP_ANCHORS = new Set<FieldKey>([
  ...DISTINCTIVE_SHIP_ANCHORS,
  "vesselCount",
  "fleetLtvPct",
  "scrapPricePerLdt",
  "fleetAvgAgeYears",
  "voyageExpenses",
  "operatingDays",
  "dailyOpex",
  "charterCoveragePct",
  "fleetEbitda",
  "annualDebtService",
  "fleetDscrX",
  "unrestrictedLiquidity",
  "imoTrajectoryAer",
  "fleetUtilizationPct",
]);

const EXPLICIT_SHIP_SHEET_RE =
  /(?:^|[_\s\-/])(?:maritime|ship[\s_-]*(?:finance|debt|mortgage|loan|collateral)|fleet[\s_-]*(?:finance|debt|valuation|collateral|ltv|schedule)|vessel[\s_-]*(?:schedule|collateral|roster|fleet)|tce[\s_-]*(?:summary|schedule)?|poseidon[\s_-]*principles|tanker[\s_-]*fleet|dry[\s_-]*bulk|lng[\s_-]*carrier)(?:$|[_\s\-/])/i;

const NON_SHIP_EXCLUSION_RE =
  /(?:^|[\s_\-/(\[])(?:saas|arr|cre[\s_-]*debt|construction[\s_-]*loan|carbon|eu[\s_-]*ets|cbam|sbti|eetc|aircraft[\s_-]*abs|railcar|ppp[\s_-]*concession|availability[\s_-]*payment|sub[\s_-]*line|subscription[\s_-]*line|trade[\s_-]*finance|factoring|forfaiting|basel|cet1|solvency|asc[\s_-]*715|pbo|clo[\s_-]*waterfall|income[\s_-]*statement|p&l|lbo|buyout|bdc|1940[\s_-]*act|corporate[\s_-]*debt|trucking|pipeline)(?:$|[\s_\-/)\]])/i;

const CURRENCY_SYM_MAP: Record<string, string> = {
  $: "USD", "US$": "USD", USD: "USD", "€": "EUR", EUR: "EUR", "£": "GBP", GBP: "GBP", "¥": "JPY", JPY: "JPY",
  CHF: "CHF", "C$": "CAD", CAD: "CAD", "A$": "AUD", AUD: "AUD", "NZ$": "NZD", NZD: "NZD", "S$": "SGD", SGD: "SGD",
  "HK$": "HKD", HKD: "HKD", "₹": "INR", INR: "INR", "₩": "KRW", KRW: "KRW", CNY: "CNY", SEK: "SEK", NOK: "NOK",
  DKK: "DKK", ZAR: "ZAR", "R$": "BRL", BRL: "BRL", "MX$": "MXN", MXN: "MXN", "NT$": "TWD", TWD: "TWD", PLN: "PLN",
  AED: "AED", SAR: "SAR",
};

const FORMAT_CCY_PREFIX: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  JPY: "¥",
  CAD: "C$",
  AUD: "A$",
  NZD: "NZ$",
  SGD: "S$",
  HKD: "HK$",
  INR: "₹",
  KRW: "₩",
  BRL: "R$",
  MXN: "MX$",
  TWD: "NT$",
};

const ROW_MONEY_EXACT_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK|R|MX|NT)\$|USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\s*\)/i;
const ROW_MONEY_BILLION_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK|R|MX|NT)\$|USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)?\s*(?:b|bn|billions?)\s*\)|\b(?:in\s+)?billions?\b|[$€£¥]\s*B\b/i;
const ROW_MONEY_MILLION_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK|R|MX|NT)\$|USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)?\s*(?:m|mm|mn|millions?)\s*\)|\b(?:in\s+)?millions?\b|[$€£¥]\s*(?:M|MM|MN)\b/i;
const ROW_MONEY_THOUSAND_RE = /\(\s*(?:in\s+)?(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK|R|MX|NT)\$|USD|EUR|GBP|JPY|CAD|AUD|NZD|CHF|INR|KRW|SEK|NOK|DKK|HKD|SGD|CNY|ZAR|BRL|MXN|TWD|PLN|AED|SAR)?\s*(?:k|thousands?|\'000|000s?)\s*\)|\b(?:in\s+)?thousands?\b|[$€£¥]\s*K\b/i;
const NON_MONEY_QUANTITY_RE = /\b(?:millions?|billions?|thousands?)\s+of\s+(?:dwt|ldt|teu|cbm|tons?|tonnes?|days?|vessels?|ships?)\b/i;
const PER_DAY_OR_UNIT_RE = /\/\s*(?:day|d\b|ldt|dwt|teu|cbm)\b|\bper\s+(?:day|ldt|dwt|teu|cbm)\b/i;

function detectMoneyScaleMultiplier(label: string, fallbackBanner: number): number {
  if (NON_MONEY_QUANTITY_RE.test(label) || PER_DAY_OR_UNIT_RE.test(label)) return 1;
  if (ROW_MONEY_BILLION_RE.test(label)) return 1_000_000_000;
  if (ROW_MONEY_MILLION_RE.test(label)) return 1_000_000;
  if (ROW_MONEY_THOUSAND_RE.test(label)) return 1_000;
  if (ROW_MONEY_EXACT_RE.test(label)) return 1;
  return fallbackBanner;
}

const LDT_SCALE_K_RE = /\b(?:k\s*ldt|'000s?\s*ldt|000s?\s*ldt)\b|\(\s*(?:in\s+)?(?:k|thousands?|'000|000s?)\s*(?:ldt)?\s*\)/i;
const DAILY_RATE_SCALE_K_RE = /(?:[$€£¥₹₩]\s*k|thousands?|'000|000s?)\s*(?:\/\s*d(?:ay)?|per\s+day)\b|\(\s*(?:[$€£¥₹₩]|(?:US|C|A|NZ|S|HK)\$|USD|EUR|GBP|NOK|SEK|DKK|JPY|CAD|AUD|CHF|SGD)?\s*k\s*\/\s*d(?:ay)?\s*\)/i;

function detectLdtScaleMultiplier(label: string): number {
  return LDT_SCALE_K_RE.test(label) ? 1_000 : 1;
}

function detectDailyRateScaleMultiplier(label: string): number {
  return DAILY_RATE_SCALE_K_RE.test(label) ? 1_000 : 1;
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
  return raw
    .replace(/\u2082/g, "2")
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
    const isBps = /\bbps\s*$/i.test(trimmed);
    const isMult = /\bx\s*$/i.test(trimmed) || /\d\s*x\s*$/i.test(trimmed);
    const isYrs = /\b(?:yrs?|years?)\s*$/i.test(trimmed);
    const isDays = /\b(?:days?)\s*$/i.test(trimmed);
    const hasCurr = /[$€£¥₹₩]|(?:US|C|A|NZ|S|HK)\$|\b(?:USD|EUR|GBP|JPY|CAD|AUD|CHF|SGD|INR|NOK|SEK)\b/.test(trimmed);
    const stripped = trimmed
      .replace(/\s*(?:\/day|\/d|\/ldt|ldt|dwt|vessels?|ships?|g\s*co2\/dwt[\s-]*nm|x|yrs?|years?|days?|bps)\s*$/i, "")
      .trim();
    const p = parseFinancialNumber(stripped);
    if (!p) return null;
    return {
      value: Number(p.valueMicro) / 1_000_000,
      isPercent: p.isPercent,
      isBps,
      isMultiple: isMult,
      isYears: isYrs,
      isDays: isDays,
      hasExplicitScale: p.scaleMultiplier > 1n,
      hasCurrencySymbol: hasCurr,
      isZeroDash: p.isZeroDash,
    };
  }
  return null;
}

export function formatShipMoney(val: number | undefined, currency = "USD"): string {
  if (val === undefined || !Number.isFinite(val)) return "—";
  const code = (currency || "USD").toUpperCase();
  const sym = FORMAT_CCY_PREFIX[code] ?? `${code} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1_000_000_000) return `${sign}${sym}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${sym}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${sym}${(abs / 1_000).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(0)}`;
}

interface FieldRule {
  key: FieldKey;
  score: number;
  re: RegExp;
  anti?: RegExp;
}

const FIELD_RULES: FieldRule[] = [
  // 1. Fleet Valuation, LTV, ACR & Scrap Floor
  {
    key: "vesselCount",
    score: 13,
    re: /\b(?:number\s+of\s+(?:mortgaged\s+|collateral\s+)?vessels?|vessel\s+count|fleet\s+size|mortgaged\s+vessels?)\b/i,
    anti: /%|\b(?:liquidity|per\s+vessel|age|value|debt|pct|percent)\b/i,
  },
  {
    key: "fleetMarketValue",
    score: 16,
    re: /\b(?:fleet\s+charter[\s-]*free\s+(?:market\s+)?value|charter[\s-]*free\s+(?:fleet\s+)?(?:market\s+)?value)\b/i,
    anti: /%|\b(?:charter[\s-]*attached|scrap|demolition|ltv|acr|cover|per\s+vessel|pct|percent)\b/i,
  },
  {
    key: "fleetMarketValue",
    score: 14,
    re: /\b(?:fleet\s+(?:fair\s+)?market\s+value|aggregate\s+vessel\s+(?:market\s+)?value|collateral\s+fleet\s+value)\b/i,
    anti: /%|\b(?:charter[\s-]*attached|scrap|demolition|ltv|acr|cover|per\s+vessel|pct|percent)\b/i,
  },
  {
    key: "totalShipDebt",
    score: 14,
    re: /\b(?:total\s+(?:ship|vessel|fleet|maritime)\s+(?:mortgage\s+)?debt|ship\s+mortgage\s+(?:facility|debt|loan)|fleet\s+loan\s+balance|secured\s+vessel\s+debt)\b/i,
    anti: /%|\b(?:service|ltv|acr|cover|dscr|rate|daily|pct|percent)\b/i,
  },
  {
    key: "fleetLtvPct",
    score: 14,
    re: /\b(?:fleet\s+ltv|vessel\s+ltv|ship\s+loan[\s-]*to[\s-]*value|charter[\s-]*free\s+ltv)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:max|maximum|covenant|limit|cap)\b/i,
  },
  {
    key: "assetCoverRatioPct",
    score: 14,
    re: /\b(?:asset\s+cover\s+ratio|minimum\s+security\s+value\s+ratio|vmc\s+ratio|security\s+cover\s+ratio|\bacr\b)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant|floor|trigger)\b/i,
  },
  {
    key: "fleetTotalLdt",
    score: 14,
    re: /\b(?:total\s+(?:fleet\s+)?(?:light\s+displacement\s+tonnage|ldt)|fleet\s+ldt|aggregate\s+ldt)\b/i,
    anti: /%|\b(?:price|scrap\s+price|value|\/ldt|per\s+ldt)\b/i,
  },
  {
    key: "scrapPricePerLdt",
    score: 14,
    re: /\b(?:steel\s+scrap\s+price|scrap\s+price\s*(?:per\s+ldt|\/ldt)?|demolition\s+price(?:\s*\/ldt)?)\b/i,
    anti: /%|\b(?:value|total\s+scrap)\b/i,
  },
  {
    key: "fleetScrapValue",
    score: 14,
    re: /\b(?:fleet\s+(?:scrap|demolition)\s+value|total\s+(?:scrap|demolition)\s+value|residual\s+scrap\s+value)\b/i,
    anti: /%|\b(?:price|\/ldt|per\s+ldt|pct|percent)\b/i,
  },
  {
    key: "fleetAvgAgeYears",
    score: 13,
    re: /\b(?:fleet\s+(?:weighted\s+)?average\s+age|average\s+vessel\s+age|avg\s+fleet\s+age)\b/i,
    anti: /%|\b(?:max|maximum|limit|cap)\b/i,
  },

  // 2. TCE, Daily Breakeven, DSCR & Liquidity
  {
    key: "grossVoyageRevenue",
    score: 14,
    re: /\b(?:gross\s+voyage\s+revenue|voyage\s+revenues?|gross\s+freight\s+revenue)\b/i,
    anti: /%|\b(?:expenses?|costs?|per\s+day|\/day|pct|percent)\b/i,
  },
  {
    key: "voyageExpenses",
    score: 14,
    re: /\b(?:voyage\s+(?:expenses?|costs?)|bunkers?\s*(?:&|and)\s*port\s+(?:expenses?|costs?))\b/i,
    anti: /%|\b(?:revenue|per\s+day|\/day|pct|percent)\b/i,
  },
  {
    key: "operatingDays",
    score: 13,
    re: /\b(?:fleet\s+)?(?:operating\s+days|revenue\s+days|net\s+voyage\s+days)\b/i,
    anti: /%|\b(?:fixed|contracted|charter\s+coverage|off[\s-]*hire|pct|percent)\b/i,
  },
  {
    key: "tceDailyRate",
    score: 14,
    re: /\b(?:time\s+charter\s+equivalent(?:\s+rate)?|fleet\s+tce(?:\s+rate)?|average\s+tce(?:\s+rate)?|tce\s+rate|\btce\b\s*\()/i,
    anti: /%|\b(?:revenue|margin|breakeven|pct|percent)\b/i,
  },
  {
    key: "dailyOpex",
    score: 13,
    re: /\b(?:daily\s+(?:vessel\s+)?opex|vessel\s+opex\s*(?:per\s+day|\/day)|operating\s+expenses?\s*(?:per\s+day|\/day))\b/i,
    anti: /%|\b(?:total|annual|breakeven|pct|percent)\b/i,
  },
  {
    key: "dailyGna",
    score: 13,
    re: /\b(?:daily\s+(?:g&a|sg&a|management\s+fee)|g&a\s*(?:per\s+day|\/day))\b/i,
    anti: /%|\b(?:total|annual|pct|percent)\b/i,
  },
  {
    key: "dailyDebtService",
    score: 13,
    re: /\b(?:daily\s+debt\s+service|debt\s+service\s*(?:per\s+day|\/day)|daily\s+interest\s*(?:&|and|\+)\s*amort(?:ization)?)\b/i,
    anti: /%|\b(?:annual|total|dscr|pct|percent)\b/i,
  },
  {
    key: "dailyDrydockReserve",
    score: 13,
    re: /\b(?:daily\s+(?:dry[\s-]*dock(?:ing)?|special\s+survey)\s+(?:reserve|capex)|dry[\s-]*dock\s*(?:reserve\s*)?(?:per\s+day|\/day))\b/i,
    anti: /%|\b(?:total|annual|pct|percent)\b/i,
  },
  {
    key: "dailyCashBreakeven",
    score: 14,
    re: /\b(?:daily\s+cash\s+break[\s-]*even|cash\s+break[\s-]*even\s*(?:rate|\/day|per\s+day)?|fleet\s+cash\s+break[\s-]*even)\b/i,
    anti: /%|\b(?:margin|headroom|pct|percent)\b/i,
  },
  {
    key: "charterCoveragePct",
    score: 13,
    re: /\b(?:contracted\s+charter\s+coverage|time\s+charter\s+coverage|fixed\s+charter\s+coverage|charter\s+coverage)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant)\b/i,
  },
  {
    key: "fleetEbitda",
    score: 13,
    re: /\b(?:fleet\s+(?:adjusted\s+)?ebitda|maritime\s+ebitda|vessel\s+ebitda|adjusted\s+ebitda|consolidated\s+ebitda)\b/i,
    anti: /%|\b(?:margin|dscr|multiple|pct|percent)\b/i,
  },
  {
    key: "annualDebtService",
    score: 13,
    re: /\b(?:annual\s+(?:fleet\s+|ship\s+)?debt\s+service|total\s+annual\s+debt\s+service|scheduled\s+annual\s+debt\s+service)\b/i,
    anti: /%|\b(?:daily|per\s+day|\/day|dscr|coverage|ratio)\b/i,
  },
  {
    key: "fleetDscrX",
    score: 14,
    re: /\b(?:fleet\s+dscr|maritime\s+dscr|ship\s+loan\s+dscr|debt\s+service\s+coverage(?:\s+ratio)?)(?:\s*\(x\)|\s*x)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant|trigger)\b/i,
  },
  {
    key: "unrestrictedLiquidity",
    score: 13,
    re: /\b(?:unrestricted\s+(?:cash|liquidity)|minimum\s+free\s+liquidity\s+actual|free\s+(?:cash\s+and\s+)?liquidity|available\s+fleet\s+liquidity)\b/i,
    anti: /%|\b(?:per\s+vessel|\/vessel|min|minimum\s+covenant|required|pct|percent)\b/i,
  },
  {
    key: "liquidityPerVessel",
    score: 13,
    re: /\b(?:free\s+liquidity\s*(?:per\s+vessel|\/\s*vessel)|liquidity\s*(?:per\s+vessel|\/\s*vessel)|cash\s*(?:per\s+vessel|\/\s*vessel))\b|\bfree\s+liquidity\s*\([^)]*\/\s*vessel\)/i,
    anti: /%|\b(?:min|minimum|covenant|floor)\b/i,
  },

  // 3. Poseidon Principles AER & Fleet Utilization
  {
    key: "actualAer",
    score: 14,
    re: /\b(?:actual\s+(?:fleet\s+)?aer|fleet\s+aer|annual\s+efficiency\s+ratio(?:\s+actual)?)\b/i,
    anti: /%|\b(?:trajectory|target|imo\s+trajectory|delta|alignment|pct|percent)\b/i,
  },
  {
    key: "imoTrajectoryAer",
    score: 14,
    re: /\b(?:imo\s+(?:trajectory|target|benchmark)\s+aer|poseidon\s+(?:trajectory|target)\s+aer|trajectory\s+aer)\b/i,
    anti: /%|\b(?:delta|alignment|pct|percent)\b/i,
  },
  {
    key: "poseidonDeltaPct",
    score: 14,
    re: /\b(?:poseidon\s+(?:principles\s+)?(?:alignment\s+)?delta|aer\s+alignment\s+delta|poseidon\s+alignment\s+score)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:max|maximum|limit|cap)\b/i,
  },
  {
    key: "fleetUtilizationPct",
    score: 13,
    re: /\b(?:fleet\s+utilization(?:\s+rate)?|vessel\s+utilization(?:\s+rate)?|operating\s+utilization)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant)\b/i,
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

const VESSEL_SUBTOTAL_SKIP_RE =
  /(?:\bsub[\s-]*totals?\b|^(?:tankers?|dry[\s-]*bulk|vlccs?|ulccs?|suezmax(?:es)?|aframax(?:es)?|capesize|panamax(?:es)?|supramax(?:es)?|handymax(?:es)?|handysize|lng|containers?|segment|class|sub[\s-]*fleet|division)\b.*\btotals?\b|^total\s+(?:tankers?|dry[\s-]*bulk|vlccs?|ulccs?|suezmax(?:es)?|aframax(?:es)?|capesize|panamax(?:es)?|supramax(?:es)?|handymax(?:es)?|handysize|bulk\s+carriers?|product\s+tankers?|chemical\s+tankers?|car\s+carriers?|feeders?|ro[\s-]*ro|lng(?:\s+carriers?)?|containers?)\b)/i;
const VESSEL_TOTAL_STOP_RE = /^(?:grand\s+total|consolidated\s+total|totals?|total\s+(?:fleet|vessels?|ships?|collateral|mortgaged\s+fleet|portfolio)|all\s+vessels?)(?:\s*[:\-–—]|\s*\(.*\))?$/i;

interface VesselFooting {
  sheet: string;
  tableIdx: number;
  start: number;
  end: number;
  mv?: ExtractedField;
  debt?: ExtractedField;
  ldt?: ExtractedField;
}

function parseSheetFieldsAndVessels(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  vessels: ShipVesselRow[],
  footings: VesselFooting[],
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

  const parseVesselHeaderBlocks = (rowIdx: number) => {
    type Cand = {
      startCol: number;
      endCol: number;
      vessel?: number;
      vType?: number;
      age?: number;
      ldt?: number;
      mv?: number;
      mvPrio: number;
      debt?: number;
      ltv?: number;
      acr?: number;
      tce?: number;
      expiry?: number;
    };
    const blocks: Cand[] = [];
    let cur: Cand = { startCol: 1, endCol: 1, mvPrio: 0 };
    const flush = () => {
      if (cur.vessel !== undefined && (cur.mv !== undefined || cur.debt !== undefined)) {
        blocks.push(cur);
      }
    };
    for (let c = 1; c <= maxCol; c++) {
      const txt = getCellText(sheet.cells.get(`${colIndexToLetter(c)}${rowIdx}`));
      if (!txt) {
        if (cur.vessel !== undefined || cur.mv !== undefined) {
          flush();
          cur = { startCol: c + 1, endCol: c + 1, mvPrio: 0 };
        }
        continue;
      }
      const h = normalizeLabel(txt);
      if (!h) continue;
      const isVesselHdr = /\b(?:vessel(?:\s+name)?|ship(?:\s+name)?|hull|imo\s*#?)\b/i.test(h) && !/\b(?:type|class|age|value|debt|ltv|acr|tce)\b/i.test(h);
      if (isVesselHdr && cur.vessel !== undefined) {
        flush();
        cur = { startCol: c, endCol: c, mvPrio: 0 };
      }
      if (cur.vessel === undefined && cur.mv === undefined) cur.startCol = c;
      cur.endCol = c;
      const mvPrio = !/%|\bpct\b/i.test(h) && !/\bcharter[\s-]*attached\b/i.test(h)
        ? /\bcharter[\s-]*free\b/i.test(h)
          ? 2
          : /\b(?:market\s+value|fmv|valuation)\b/i.test(h)
            ? 1
            : 0
        : 0;
      if (cur.vessel === undefined && isVesselHdr) cur.vessel = c;
      else if (cur.vType === undefined && /\b(?:vessel\s+type|ship\s+type|type|class|segment)\b/i.test(h)) cur.vType = c;
      else if (cur.age === undefined && /\b(?:age|yrs?|years?)\b/i.test(h) && !/\b(?:voyage|coverage)\b/i.test(h)) cur.age = c;
      else if (cur.ldt === undefined && /\b(?:ldt|light\s+displacement)\b/i.test(h) && !/\b(?:price|\/ldt)\b/i.test(h)) cur.ldt = c;
      else if (mvPrio > cur.mvPrio) { cur.mv = c; cur.mvPrio = mvPrio; }
      else if (cur.debt === undefined && /\b(?:allocated\s+debt|vessel\s+debt|mortgage\s+debt|loan\s+balance|debt)\b/i.test(h) && !/%|\bpct\b|\bservice\b/i.test(h)) cur.debt = c;
      else if (cur.ltv === undefined && /\bltv\b/i.test(h)) cur.ltv = c;
      else if (cur.acr === undefined && /\b(?:acr|asset\s+cover|vmc)\b/i.test(h)) cur.acr = c;
      else if (cur.tce === undefined && /\btce\b/i.test(h)) cur.tce = c;
      else if (cur.expiry === undefined && /\b(?:charter\s+expiry|expiry|employment|charter)\b/i.test(h) && !/\b(?:tce|coverage|rate)\b/i.test(h)) cur.expiry = c;
    }
    flush();
    return blocks;
  };

  let firstSchedRow = Infinity;
  for (let r = 1; r <= maxRow; r++) {
    if (parseVesselHeaderBlocks(r).length > 0) {
      firstSchedRow = r;
      break;
    }
  }

  let moneyBannerScale = 1;
  for (const cell of sheet.cells.values()) {
    if (cell.row <= 6 && cell.row < firstSchedRow) {
      if (rowHasNumericCol2Plus.has(cell.row)) continue;
      const cnt = rowNonEmptyCounts.get(cell.row) ?? 0;
      if (cnt >= 3 && cell.row > 1) continue;
      const txt = getCellText(cell);
      if (txt && !NON_MONEY_QUANTITY_RE.test(txt)) {
        const ms = Math.max(Number(detectScaleBanner(txt)) || 1, detectMoneyScaleMultiplier(txt, 1));
        if (ms > moneyBannerScale) moneyBannerScale = ms;
      }
    }
  }

  let rScan = 1;
  while (rScan <= maxRow) {
    const blocks = parseVesselHeaderBlocks(rScan);
    if (blocks.length > 0) {
      let maxEndRow = rScan;
      for (const cand of blocks) {
        if (cand.vessel === undefined) continue;
        markRangeOccupied(rScan, cand.startCol, cand.endCol);
        const start = vessels.length;
        const curTableIdx = tableCounter.next;
        const hdrMoneyScale = (col?: number) => {
          if (col === undefined) return moneyBannerScale;
          return detectMoneyScaleMultiplier(getCellText(sheet.cells.get(`${colIndexToLetter(col)}${rScan}`)), moneyBannerScale);
        };
        const mvScale = hdrMoneyScale(cand.mv);
        const debtScale = hdrMoneyScale(cand.debt);
        const ldtScale = cand.ldt !== undefined ? detectLdtScaleMultiplier(getCellText(sheet.cells.get(`${colIndexToLetter(cand.ldt)}${rScan}`))) : 1;
        const tceScale = cand.tce !== undefined ? detectDailyRateScaleMultiplier(getCellText(sheet.cells.get(`${colIndexToLetter(cand.tce)}${rScan}`))) : 1;
        const ltvHdrPct = cand.ltv !== undefined && /%|\bpct\b|\bpercent/i.test(getCellText(sheet.cells.get(`${colIndexToLetter(cand.ltv)}${rScan}`)));
        const acrHdrPct = cand.acr !== undefined && /%|\bpct\b|\bpercent/i.test(getCellText(sheet.cells.get(`${colIndexToLetter(cand.acr)}${rScan}`)));

        let totMv: ExtractedField | undefined;
        let totDebt: ExtractedField | undefined;
        let totLdt: ExtractedField | undefined;
        let rr = rScan + 1;
        for (; rr <= maxRow; rr++) {
          const overlapHdr = parseVesselHeaderBlocks(rr).some((b) => !(b.endCol < cand.startCol || b.startCol > cand.endCol));
          if (overlapHdr) { rr--; break; }
          const rawVessel = getCellText(sheet.cells.get(`${colIndexToLetter(cand.vessel)}${rr}`));
          if (!rawVessel) {
            let anyIn = false;
            for (let cc = cand.startCol; cc <= cand.endCol; cc++) {
              if (getCellText(sheet.cells.get(`${colIndexToLetter(cc)}${rr}`))) { anyIn = true; break; }
            }
            if (!anyIn) break;
            continue;
          }
          markRangeOccupied(rr, cand.startCol, cand.endCol);
          const hasNextRow =
            rr < maxRow &&
            Boolean(getCellText(sheet.cells.get(`${colIndexToLetter(cand.vessel)}${rr + 1}`))) &&
            !parseVesselHeaderBlocks(rr + 1).some((b) => !(b.endCol < cand.startCol || b.startCol > cand.endCol));
          if (VESSEL_SUBTOTAL_SKIP_RE.test(rawVessel) && (!VESSEL_TOTAL_STOP_RE.test(rawVessel) || hasNextRow)) continue;

          const readMoney = (col: number | undefined, colScale: number): { val: number; ref: ShipDebtCellRef } | undefined => {
            if (col === undefined) return undefined;
            const addr = `${colIndexToLetter(col)}${rr}`;
            const cell = sheet.cells.get(addr);
            const p = getParsedCellVal(cell);
            if (!p || p.isPercent || p.isBps || isPercentFormat(cell?.numFmt) || p.isMultiple) return undefined;
            const sc = p.hasExplicitScale ? 1 : colScale;
            return { val: p.value * sc, ref: { sheet: sheet.name, address: addr, label: rawVessel, sourceKind: "xlsx" } };
          };
          const readNum = (col: number | undefined, colScale = 1): { val: number; ref: ShipDebtCellRef } | undefined => {
            if (col === undefined) return undefined;
            const addr = `${colIndexToLetter(col)}${rr}`;
            const cell = sheet.cells.get(addr);
            const p = getParsedCellVal(cell);
            if (!p || p.isPercent || p.isBps || isPercentFormat(cell?.numFmt) || p.isMultiple) return undefined;
            const sc = p.hasExplicitScale ? 1 : colScale;
            return { val: p.value * sc, ref: { sheet: sheet.name, address: addr, label: rawVessel, sourceKind: "xlsx" } };
          };
          const readPct = (col: number | undefined, hdrHasPct: boolean, isAcr = false): { val: number; ref: ShipDebtCellRef } | undefined => {
            if (col === undefined) return undefined;
            const addr = `${colIndexToLetter(col)}${rr}`;
            const cell = sheet.cells.get(addr);
            const p = getParsedCellVal(cell);
            if (!p || p.isZeroDash || p.isMultiple) return undefined;
            if (!p.isPercent && !p.isBps && !isPercentFormat(cell?.numFmt) && (p.hasCurrencySymbol || p.hasExplicitScale || Boolean(detectCurrencyFromNumFmt(cell?.numFmt)))) return undefined;
            let val: number;
            if (p.isBps) val = p.value / 100;
            else if (p.isPercent) val = p.value;
            else if (isPercentFormat(cell?.numFmt)) val = p.value * 100;
            else if (!hdrHasPct && p.value !== 0 && Math.abs(p.value) <= (isAcr ? 2.5 : 1.0)) val = p.value * 100;
            else val = p.value;
            return { val, ref: { sheet: sheet.name, address: addr, label: rawVessel, sourceKind: "xlsx" } };
          };

          if (VESSEL_TOTAL_STOP_RE.test(rawVessel)) {
            const mV = readMoney(cand.mv, mvScale);
            const dV = readMoney(cand.debt, debtScale);
            const lV = readNum(cand.ldt, ldtScale);
            if (mV) totMv = { value: mV.val, ref: mV.ref, score: 10 };
            if (dV) totDebt = { value: dV.val, ref: dV.ref, score: 10 };
            if (lV) totLdt = { value: lV.val, ref: lV.ref, score: 10 };
            break;
          }

          const mV = readMoney(cand.mv, mvScale);
          const dV = readMoney(cand.debt, debtScale);
          const lV = readNum(cand.ldt, ldtScale);
          const aV = readNum(cand.age);
          const tV = readNum(cand.tce, tceScale);
          const ltvV = readPct(cand.ltv, ltvHdrPct, false);
          const acrV = readPct(cand.acr, acrHdrPct, true);
          const vTypeTxt = cand.vType !== undefined ? normalizeLabel(getCellText(sheet.cells.get(`${colIndexToLetter(cand.vType)}${rr}`))) : undefined;
          const expTxt = cand.expiry !== undefined ? normalizeLabel(getCellText(sheet.cells.get(`${colIndexToLetter(cand.expiry)}${rr}`))) : undefined;

          if (mV || dV) {
            vessels.push({
              vesselName: normalizeLabel(rawVessel),
              row: rr,
              tableIdx: curTableIdx,
              vesselType: vTypeTxt || undefined,
              ageYears: aV?.val,
              ldt: lV?.val,
              marketValue: mV?.val,
              allocatedDebt: dV?.val,
              vesselLtvPct: ltvV?.val,
              vesselAcrPct: acrV?.val,
              tceDailyRate: tV?.val,
              charterExpiry: expTxt || undefined,
              refs: {
                marketValue: mV?.ref,
                allocatedDebt: dV?.ref,
                vesselLtvPct: ltvV?.ref,
                vesselAcrPct: acrV?.ref,
              },
            });
          }
        }
        if (vessels.length > start) {
          tableCounter.next++;
          if (totMv || totDebt || totLdt) {
            footings.push({ sheet: sheet.name, tableIdx: curTableIdx, start, end: vessels.length, mv: totMv, debt: totDebt, ldt: totLdt });
          }
        }
        if (rr > maxEndRow) maxEndRow = rr;
      }
      rScan = maxEndRow + 1;
      continue;
    }
    rScan++;
  }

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
      if (/\b(?:stress|downside|prior|budget|forecast)\b/i.test(h)) {
        projectedCols.add(c);
        continue;
      }
      let score = 0;
      const yrM = h.match(/\b(20\d{2})\b/);
      if (yrM) score += Number(yrM[1]) * 10;
      if (/\b(?:actual|current|reported|as\s+of|latest|ltm|fy|q[1-4])\b/i.test(h)) score += 500;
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
      const isMult = MULT_FIELDS.has(matched.key);
      const isUnscaled = UNSCALED_UNIT_FIELDS.has(matched.key) || LDT_FIELDS.has(matched.key);
      const isMoney = !isPct && !isMult && !isUnscaled;

      if ((isMoney || isUnscaled) && (isPercentFormat(nf) || p.isPercent || p.isBps || p.isMultiple)) continue;
      if (isMult && (isPercentFormat(nf) || p.isPercent || p.isBps || p.hasCurrencySymbol || p.hasExplicitScale)) continue;
      if (isPct && (p.isMultiple || p.isYears || p.isDays)) continue;
      if (isPct && !p.isPercent && !p.isBps && !isPercentFormat(nf) && (p.hasExplicitScale || p.hasCurrencySymbol || Boolean(detectCurrencyFromNumFmt(nf)))) continue;

      let finalVal: number;
      if (p.isZeroDash) {
        finalVal = 0;
      } else if (isPct) {
        const lblHasExplicitPct = /%|\bpct\b|\bpercent/i.test(labelTxt) || matched.key === "poseidonDeltaPct";
        if (p.isBps) finalVal = p.value / 100;
        else if (p.isPercent) finalVal = p.value;
        else if (isPercentFormat(nf)) finalVal = p.value * 100;
        else if (!lblHasExplicitPct && p.value !== 0 && Math.abs(p.value) <= (matched.key === "assetCoverRatioPct" ? 2.5 : 1.0)) finalVal = p.value * 100;
        else finalVal = p.value;
      } else if (isMult) {
        finalVal = p.value;
      } else if (LDT_FIELDS.has(matched.key)) {
        const sc = p.hasExplicitScale ? 1 : detectLdtScaleMultiplier(labelTxt);
        finalVal = p.value * sc;
      } else if (isUnscaled) {
        const isDailyRate =
          matched.key === "tceDailyRate" ||
          matched.key === "dailyOpex" ||
          matched.key === "dailyGna" ||
          matched.key === "dailyDebtService" ||
          matched.key === "dailyDrydockReserve" ||
          matched.key === "dailyCashBreakeven";
        const sc = isDailyRate && !p.hasExplicitScale ? detectDailyRateScaleMultiplier(labelTxt) : 1;
        finalVal = p.value * sc;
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

function parsePdfShippingFleet(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  vessels: ShipVesselRow[],
  footings: VesselFooting[],
  tableCounter: { next: number },
): void {
  const classifyVesselHdr = (h: string): "age" | "ldt" | "mv" | "debt" | "ltv" | "acr" | "tce" | null => {
    const n = normalizeLabel(h);
    if (!n) return null;
    if (/\bltv\b/i.test(n)) return "ltv";
    if (/\b(?:acr|asset\s+cover|vmc)\b/i.test(n)) return "acr";
    if (/\btce\b/i.test(n)) return "tce";
    if (/\b(?:ldt|light\s+displacement)\b/i.test(n) && !/\b(?:price|\/ldt)\b/i.test(n)) return "ldt";
    if (/\b(?:age|yrs?|years?)\b/i.test(n) && !/\b(?:voyage|coverage)\b/i.test(n)) return "age";
    if (/\b(?:market\s+value|charter[\s-]*free|fmv|valuation)\b/i.test(n) && !/%|\bpct\b/i.test(n) && !/\bcharter[\s-]*attached\b/i.test(n)) return "mv";
    if (/\b(?:allocated\s+debt|vessel\s+debt|mortgage\s+debt|loan\s+balance|debt)\b/i.test(n) && !/%|\bpct\b|\bservice\b/i.test(n)) return "debt";
    return null;
  };
  const mvHdrPrio = (h: string): number => {
    const n = normalizeLabel(h);
    if (/\bcharter[\s-]*attached\b/i.test(n)) return 0;
    if (/\bcharter[\s-]*free\b/i.test(n)) return 2;
    return /\b(?:market\s+value|fmv|valuation)\b/i.test(n) ? 1 : 0;
  };

  for (const tbl of pdf.tables) {
    const bannerScale = tbl.bannerScale > 1n ? Number(tbl.bannerScale) : 1;
    const hdrs = tbl.headers.map((h) => normalizeLabel(h));
    const hasVesselHdr = hdrs.length > 0 && /\b(?:vessel|ship|hull|imo)\b/i.test(hdrs[0]!);
    const numericRoles: Array<{ role: "age" | "ldt" | "mv" | "debt" | "ltv" | "acr" | "tce" | null; hdrHasPct: boolean }> = [];
    for (let i = 1; i < hdrs.length; i++) {
      const r = classifyVesselHdr(hdrs[i]!);
      numericRoles.push({ role: r, hdrHasPct: /%|\bpct\b|\bpercent/i.test(hdrs[i]!) });
    }
    if (hasVesselHdr && numericRoles.some((x) => x.role === "mv" || x.role === "debt")) {
      const start = vessels.length;
      const curTableIdx = tableCounter.next;
      let totMv: ExtractedField | undefined, totDebt: ExtractedField | undefined, totLdt: ExtractedField | undefined;
      for (let ri = 0; ri < tbl.rows.length; ri++) {
        const row = tbl.rows[ri]!;
        const lbl = normalizeLabel(row.label);
        const hasNextRow = ri + 1 < tbl.rows.length && Boolean(normalizeLabel(tbl.rows[ri + 1]!.label));
        if (!lbl || (VESSEL_SUBTOTAL_SKIP_RE.test(lbl) && (!VESSEL_TOTAL_STOP_RE.test(lbl) || hasNextRow))) continue;
        type PdfC = PdfExtractionResult["tables"][number]["rows"][number]["cells"][number];
        let aC: PdfC | undefined, lC: PdfC | undefined, mC: PdfC | undefined, dC: PdfC | undefined, ltvC: PdfC | undefined, acrC: PdfC | undefined, tceC: PdfC | undefined;
        let mPrio = 0;
        let ltvPctFlag = false, acrPctFlag = false;
        for (let ci = 0; ci < row.cells.length; ci++) {
          const cell = row.cells[ci]!;
          const hdrTxt = (cell.colHeader ?? "").trim();
          const role = hdrTxt ? classifyVesselHdr(hdrTxt) : (numericRoles[ci]?.role ?? null);
          if (role === "age" && !aC) aC = cell;
          else if (role === "ldt" && !lC) lC = cell;
          else if (role === "mv") {
            const p = mvHdrPrio(cell.colHeader ?? "");
            if (!mC || p > mPrio) { mC = cell; mPrio = p; }
          } else if (role === "debt" && !dC) dC = cell;
          else if (role === "ltv" && !ltvC) { ltvC = cell; ltvPctFlag = /%|\bpct\b/i.test(cell.colHeader ?? ""); }
          else if (role === "acr" && !acrC) { acrC = cell; acrPctFlag = /%|\bpct\b/i.test(cell.colHeader ?? ""); }
          else if (role === "tce" && !tceC) tceC = cell;
        }
        const pdfAddr = `${tbl.id}:R${row.rowIndex}`;
        const hasNonMoneySuf = (raw: string) => /\b(?:bps|yrs?|years?|days?)\s*$/i.test(raw) || /\d\s*x\s*$/i.test(raw);
        const readM = (c?: PdfC) => (c && !c.parsed.isPercent && !hasNonMoneySuf(c.rawText.trim()) ? pdfCellScaledMoney(c, bannerScale, c.colHeader ?? lbl) : undefined);
        const readN = (c?: PdfC, scaleFn?: (h: string) => number) => {
          if (!c || c.parsed.isPercent || /\bbps\s*$/i.test(c.rawText.trim())) return undefined;
          const sc = c.parsed.scaleMultiplier > 1n || !scaleFn ? 1 : scaleFn(c.colHeader ?? "");
          return pdfCellUnscaled(c) * sc;
        };
        const readP = (c: PdfC | undefined, hf: boolean, isAcr = false) => {
          if (!c || c.parsed.isZeroDash) return undefined;
          const raw = c.rawText.trim();
          const isBps = /\bbps\s*$/i.test(raw);
          if (!c.parsed.isPercent && !isBps && (Boolean(detectCurrencyFromText(raw)) || c.parsed.scaleMultiplier > 1n || /\d\s*x\s*$/i.test(raw) || /\b(?:yrs?|years?|days?)\s*$/i.test(raw))) return undefined;
          const u = pdfCellUnscaled(c);
          if (isBps) return u / 100;
          if (c.parsed.isPercent) return u;
          return !hf && u !== 0 && Math.abs(u) <= (isAcr ? 2.5 : 1) ? u * 100 : u;
        };
        if (VESSEL_TOTAL_STOP_RE.test(lbl)) {
          const mv = readM(mC), dv = readM(dC), lv = readN(lC, detectLdtScaleMultiplier);
          if (mv !== undefined) totMv = { value: mv, ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          if (dv !== undefined) totDebt = { value: dv, ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          if (lv !== undefined) totLdt = { value: lv, ref: { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" }, score: 10 };
          break;
        }
        const mv = readM(mC), dv = readM(dC), lv = readN(lC, detectLdtScaleMultiplier), av = readN(aC), tv = readN(tceC, detectDailyRateScaleMultiplier), ltv = readP(ltvC, ltvPctFlag, false), acr = readP(acrC, acrPctFlag, true);
        if (mv !== undefined || dv !== undefined) {
          vessels.push({
            vesselName: lbl,
            row: row.rowIndex + 1,
            tableIdx: curTableIdx,
            ageYears: av,
            ldt: lv,
            marketValue: mv,
            allocatedDebt: dv,
            vesselLtvPct: ltv,
            vesselAcrPct: acr,
            tceDailyRate: tv,
            refs: {
              marketValue: mv !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
              allocatedDebt: dv !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
              vesselLtvPct: ltv !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
              vesselAcrPct: acr !== undefined ? { sheet: `PDF p.${tbl.page}`, address: pdfAddr, label: lbl, sourceKind: "pdf" } : undefined,
            },
          });
        }
      }
      if (vessels.length > start) {
        tableCounter.next++;
        if (totMv || totDebt || totLdt) {
          footings.push({ sheet: `PDF p.${tbl.page}`, tableIdx: curTableIdx, start, end: vessels.length, mv: totMv, debt: totDebt, ldt: totLdt });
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
      if (/\b(?:stress|downside|prior|budget)\b/i.test(h)) sc -= 5000;
      const yrM = h.match(/\b(20\d{2})\b/);
      if (yrM) sc += Number(yrM[1]) * 10;
      if (/\b(?:actual|current|reported|latest|ltm)\b/i.test(h)) sc += 500;
      if (sc > bestPdfScore) { bestPdfScore = sc; bestPdfCol = i - 1; }
    }

    for (const row of tbl.rows) {
      const matched = matchFieldKey(row.label);
      if (!matched || row.cells.length === 0) continue;
      const cell = (bestPdfCol >= 0 ? row.cells[bestPdfCol] : undefined) ?? row.cells[row.cells.length - 1]!;
      if (!cell) continue;
      const raw = cell.rawText.trim();
      const isBps = /\bbps\s*$/i.test(raw);
      const isMultSuf = /\d\s*x\s*$/i.test(raw) || /\bx\s*$/i.test(raw);
      const isNonPctUnit = /\b(?:yrs?|years?|days?)\s*$/i.test(raw);
      const isPct = PCT_FIELDS.has(matched.key);
      const isMult = MULT_FIELDS.has(matched.key);
      const isUnscaled = UNSCALED_UNIT_FIELDS.has(matched.key) || LDT_FIELDS.has(matched.key);
      if (!isPct && (cell.parsed.isPercent || isBps)) continue;
      if (!isMult && isMultSuf) continue;
      if (isPct && isNonPctUnit) continue;
      if (isPct && !cell.parsed.isPercent && !isBps && (Boolean(detectCurrencyFromText(raw)) || cell.parsed.scaleMultiplier > 1n)) continue;
      if (isMult && (Boolean(detectCurrencyFromText(raw)) || cell.parsed.scaleMultiplier > 1n)) continue;
      let val: number;
      if (cell.parsed.isZeroDash) {
        val = 0;
      } else if (isPct) {
        const u = pdfCellUnscaled(cell);
        val = isBps ? u / 100 : cell.parsed.isPercent ? u : !/%|\bpct\b/i.test(row.label) && matched.key !== "poseidonDeltaPct" && u !== 0 && Math.abs(u) <= (matched.key === "assetCoverRatioPct" ? 2.5 : 1) ? u * 100 : u;
      } else if (isMult) {
        val = pdfCellUnscaled(cell);
      } else if (LDT_FIELDS.has(matched.key)) {
        val = pdfCellUnscaled(cell) * (cell.parsed.scaleMultiplier > 1n ? 1 : detectLdtScaleMultiplier(row.label));
      } else if (isUnscaled) {
        const isDailyRate =
          matched.key === "tceDailyRate" ||
          matched.key === "dailyOpex" ||
          matched.key === "dailyGna" ||
          matched.key === "dailyDebtService" ||
          matched.key === "dailyDrydockReserve" ||
          matched.key === "dailyCashBreakeven";
        val = pdfCellUnscaled(cell) * (isDailyRate && cell.parsed.scaleMultiplier <= 1n ? detectDailyRateScaleMultiplier(row.label) : 1);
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
    const rawNc = nc.rawText.trim();
    const isBps = /\bbps\s*$/i.test(rawNc);
    const isMultSuf = /\d\s*x\s*$/i.test(rawNc) || /\bx\s*$/i.test(rawNc);
    const isNonPctUnit = /\b(?:yrs?|years?|days?)\s*$/i.test(rawNc);
    const isPct = PCT_FIELDS.has(matched.key);
    const isMult = MULT_FIELDS.has(matched.key);
    if (!isPct && (nc.parsed.isPercent || isBps)) continue;
    if (!isMult && isMultSuf) continue;
    if (isPct && isNonPctUnit) continue;
    if ((isPct || isMult) && !nc.parsed.isPercent && !isBps && (Boolean(detectCurrencyFromText(rawNc)) || nc.parsed.scaleMultiplier > 1n)) continue;
    let base = Number(nc.parsed.valueMicro) / 1_000_000;
    if (isPct && isBps) base = base / 100;
    else if (isPct && !nc.parsed.isPercent && !/%|\bpct\b/i.test(nc.label) && matched.key !== "poseidonDeltaPct" && base !== 0 && Math.abs(base) <= (matched.key === "assetCoverRatioPct" ? 2.5 : 1)) {
      base = base * 100;
    }
    fields.set(matched.key, {
      value: base,
      ref: { sheet: `PDF p.${nc.page}`, address: `Claim:${nc.id}`, label: normalizeLabel(nc.label), sourceKind: "pdf" },
      score: matched.score - 2,
    });
  }
}

export function runShippingFleetDebtAudit(input: ShipDebtAuditInput): ShipDebtAuditReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "shipping_fleet_debt";
  const sourceKind: ShipDebtAuditReport["sourceKind"] =
    input.xlsxModel && input.pdfModel ? "combined" : input.xlsxModel ? "xlsx" : "pdf";

  const opt = input.options ?? {};
  const fin = (v: number | undefined, def: number, lo: number, hi: number): number =>
    v !== undefined && Number.isFinite(v) ? Math.max(lo, Math.min(hi, v)) : def;
  const maxLtvPct = fin(opt.maxLtvPct, 65.0, 20.0, 80.0);
  const minAcrPct = fin(opt.minAcrPct, 135.0, 115.0, 250.0);
  const minDscrX = fin(opt.minDscrX, 1.25, 1.0, 5.0);
  const minLiqPerVesselM = fin(opt.minLiqPerVesselM, 1.0, 0.5, 10.0);
  const maxFleetAgeYears = fin(opt.maxFleetAgeYears, 12.0, 5.0, 20.0);
  const maxPoseidonDeltaPct = fin(opt.maxPoseidonDeltaPct, 0.0, -10.0, 15.0);
  const hasExplicitMat = opt.materiality !== undefined && Number.isFinite(opt.materiality) && opt.materiality >= 0;
  const moneyTol = hasExplicitMat ? opt.materiality! : 1_000;

  let currency = opt.currency ? opt.currency.toUpperCase() : "";
  const fields = new Map<FieldKey, ExtractedField>();
  const vessels: ShipVesselRow[] = [];
  const footings: VesselFooting[] = [];
  const checks: ShipDebtAuditCheck[] = [];
  const warnings: string[] = [];
  const tableCounter = { next: 0 };

  let explicitSheetsCount = 0;
  let primarySheet = "Fleet_Debt_Summary";
  let hasNonShipActive = false;

  if (input.xlsxModel) {
    const sheets = input.xlsxModel.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    interface ParsedSheet {
      sheet: XlsxSheetModel;
      isExplicit: boolean;
      sFields: Map<FieldKey, ExtractedField>;
      sRows: ShipVesselRow[];
      sFootings: VesselFooting[];
      sRank: number;
    }
    const parsedSheets: ParsedSheet[] = [];
    for (const sheet of sheets) {
      const isExp = EXPLICIT_SHIP_SHEET_RE.test(sheet.name);
      if (isExp) explicitSheetsCount++;
      const sFields = new Map<FieldKey, ExtractedField>();
      const sRows: ShipVesselRow[] = [];
      const sFootings: VesselFooting[] = [];
      parseSheetFieldsAndVessels(sheet, sFields, sRows, sFootings, tableCounter);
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
      const off = vessels.length;
      if (ps.sRows.length > 0) contributed = true;
      vessels.push(...ps.sRows);
      for (const f of ps.sFootings) footings.push({ ...f, start: f.start + off, end: f.end + off });
      if (contributed) activeSheetNames.add(ps.sheet.name);
    }

    const sheetsToScan = activeSheetNames.size > 0 ? sheets.filter((s) => activeSheetNames.has(s.name)) : sheets;
    let errIdx = 0;
    for (const s of sheetsToScan) {
      if (NON_SHIP_EXCLUSION_RE.test(s.name) && !EXPLICIT_SHIP_SHEET_RE.test(s.name)) hasNonShipActive = true;
      for (const [addr, cell] of s.cells.entries()) {
        if (cell.row <= 3) {
          const t = getCellText(cell);
          if (NON_SHIP_EXCLUSION_RE.test(t) && !EXPLICIT_SHIP_SHEET_RE.test(t)) hasNonShipActive = true;
        }
        const err = cellHasError(cell);
        if (err) {
          errIdx++;
          if (errIdx <= 20) {
            checks.push({
              id: `SHIP-ERR-${errIdx}`,
              kind: "SHIP_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency: currency || "USD",
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. Ship mortgage VMC/ACR & Poseidon compliance certificates cannot be signed with broken formulas.`,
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
    parsePdfShippingFleet(input.pdfModel, fields, vessels, footings, tableCounter);
  }
  if (!currency) currency = "USD";

  let distinctiveCount = 0;
  for (const k of DISTINCTIVE_SHIP_ANCHORS) if (fields.has(k)) distinctiveCount++;
  let coreCount = 0;
  for (const k of CORE_SHIP_ANCHORS) if (fields.has(k)) coreCount++;

  const hasExplicitPdfShip = Boolean(
    input.pdfModel?.tables.some((t) => EXPLICIT_SHIP_SHEET_RE.test(`${t.title ?? ""} ${t.headers.join(" ")}`)),
  );
  const effectiveExplicit = explicitSheetsCount + (hasExplicitPdfShip ? 1 : 0);
  const hasHardAnchor =
    fields.has("fleetMarketValue") ||
    fields.has("totalShipDebt") ||
    fields.has("tceDailyRate") ||
    fields.has("dailyCashBreakeven") ||
    fields.has("fleetTotalLdt") ||
    fields.has("actualAer");

  // RT154-04: Bare "ACR (%)" alone without any maritime anchor or explicit maritime sheet/table cannot trigger shipping audit!
  const acrOnlyDistinctive =
    distinctiveCount === 1 && fields.has("assetCoverRatioPct") && effectiveExplicit === 0 && vessels.length === 0;

  if (
    (hasNonShipActive && !hasHardAnchor) ||
    acrOnlyDistinctive ||
    (distinctiveCount === 0 && !(effectiveExplicit > 0 && vessels.length > 0)) ||
    (coreCount < 2 && vessels.length === 0)
  ) {
    warnings.push(
      "Insufficient Maritime Shipping / Fleet Financing anchors detected (need >= 1 distinctive anchor among Fleet Market Value, Ship Mortgage Debt, Asset Cover Ratio, TCE Rate, Daily Cash Breakeven, LDT / Scrap Value, or Poseidon AER + >= 1 supporting metric or Vessel Collateral Schedule).",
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
      metrics: { currency, scheduleVesselCount: 0, shipDebtScore: 0, shipDebtGrade: "F" },
      checks: keptChecks,
      vessels: [],
      warnings,
    };
  }

  const getVal = (k: FieldKey): number | undefined => fields.get(k)?.value;
  const getRef = (k: FieldKey): ShipDebtCellRef | undefined => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): ShipDebtCellRef[] => keys.map((k) => getRef(k)).filter(Boolean) as ShipDebtCellRef[];
  const addCheck = (c: Omit<ShipDebtAuditCheck, "severity">) => {
    checks.push({
      ...c,
      severity: c.status === "PASS" ? "GREEN" : c.status === "WARNING" ? "AMBER" : "RED",
    });
  };

  const vesselCount = getVal("vesselCount");
  const fleetMv = getVal("fleetMarketValue");
  const shipDebt = getVal("totalShipDebt");
  const fleetLtv = getVal("fleetLtvPct");
  const acrPct = getVal("assetCoverRatioPct");
  const fleetLdt = getVal("fleetTotalLdt");
  const scrapPrice = getVal("scrapPricePerLdt");
  const scrapVal = getVal("fleetScrapValue");
  const avgAge = getVal("fleetAvgAgeYears");
  const grossVoyRev = getVal("grossVoyageRevenue");
  const voyExp = getVal("voyageExpenses");
  const opDays = getVal("operatingDays");
  const tceRate = getVal("tceDailyRate");
  const dailyOpex = getVal("dailyOpex");
  const dailyGna = getVal("dailyGna");
  const dailyDs = getVal("dailyDebtService");
  const dailyDrydock = getVal("dailyDrydockReserve");
  const cashBe = getVal("dailyCashBreakeven");
  const charterCov = getVal("charterCoveragePct");
  const fleetEbitda = getVal("fleetEbitda");
  const annDs = getVal("annualDebtService");
  const fleetDscr = getVal("fleetDscrX");
  const unresLiq = getVal("unrestrictedLiquidity");
  const liqPerVessel = getVal("liquidityPerVessel");
  const actualAer = getVal("actualAer");
  const imoAer = getVal("imoTrajectoryAer");
  const poseidonDelta = getVal("poseidonDeltaPct");
  const fleetUtil = getVal("fleetUtilizationPct");

  // Input integrity guards
  const checkNonNeg = (k: FieldKey, id: string, title: string, unit: ShipDebtAuditCheck["unit"], strictPos = false) => {
    const v = getVal(k);
    if (v === undefined) return;
    if (strictPos ? v <= 0 : v < 0) {
      addCheck({
        id,
        kind: "SHIP_LTV_ACR",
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
  checkNonNeg("vesselCount", "SHIP-VCOUNT-NONPOS", "Vessel Count Must Be Positive", "LDT", true);
  checkNonNeg("fleetMarketValue", "SHIP-MV-NONPOS", "Fleet Market Value Must Be Positive", "MONEY", true);
  checkNonNeg("totalShipDebt", "SHIP-DEBT-NEG", "Total Ship Mortgage Debt Non-Negative", "MONEY");
  checkNonNeg("fleetLtvPct", "SHIP-LTV-NEG", "Fleet LTV % Non-Negative", "PCT");
  checkNonNeg("fleetTotalLdt", "SHIP-LDT-NONPOS", "Fleet Light Displacement Tonnage (LDT) Must Be Positive", "LDT", true);
  checkNonNeg("scrapPricePerLdt", "SHIP-SCRAP-PRICE-NONPOS", "Scrap Price $/LDT Must Be Positive", "RATE_DAY", true);
  checkNonNeg("fleetScrapValue", "SHIP-SCRAP-VAL-NEG", "Fleet Scrap Value Non-Negative", "MONEY");
  checkNonNeg("fleetAvgAgeYears", "SHIP-AGE-NEG", "Fleet Average Age Non-Negative", "YRS");
  checkNonNeg("grossVoyageRevenue", "SHIP-VOYREV-NEG", "Gross Voyage Revenue Non-Negative", "MONEY");
  checkNonNeg("voyageExpenses", "SHIP-VOYEXP-NEG", "Voyage Expenses Non-Negative", "MONEY");
  checkNonNeg("operatingDays", "SHIP-OPDAYS-NONPOS", "Operating Days Must Be Positive", "LDT", true);
  checkNonNeg("dailyOpex", "SHIP-OPEX-NEG", "Daily Vessel OPEX Non-Negative", "RATE_DAY");
  checkNonNeg("dailyGna", "SHIP-GNA-NEG", "Daily G&A Non-Negative", "RATE_DAY");
  checkNonNeg("dailyDebtService", "SHIP-DAILYDS-NEG", "Daily Debt Service Non-Negative", "RATE_DAY");
  checkNonNeg("dailyDrydockReserve", "SHIP-DRYDOCK-NEG", "Daily Drydock Reserve Non-Negative", "RATE_DAY");
  checkNonNeg("dailyCashBreakeven", "SHIP-BE-NONPOS", "Daily Cash Breakeven Must Be Positive", "RATE_DAY", true);
  checkNonNeg("annualDebtService", "SHIP-ANNDS-NONPOS", "Annual Debt Service Must Be Positive", "MONEY", true);
  checkNonNeg("unrestrictedLiquidity", "SHIP-LIQ-NEG", "Unrestricted Liquidity Non-Negative", "MONEY");
  checkNonNeg("actualAer", "SHIP-AER-NONPOS", "Actual Fleet AER Must Be Positive", "AER", true);
  checkNonNeg("imoTrajectoryAer", "SHIP-IMOAER-NONPOS", "IMO Trajectory AER Must Be Positive", "AER", true);

  const checkPctRange = (k: FieldKey, id: string, title: string) => {
    const v = getVal(k);
    if (v === undefined) return;
    if (v < 0 || v > 100) {
      addCheck({
        id,
        kind: "SHIP_POSEIDON_ESG",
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
  checkPctRange("charterCoveragePct", "SHIP-CHARTER-COV-RANGE", "Charter Coverage % Within [0%, 100%]");
  checkPctRange("fleetUtilizationPct", "SHIP-UTIL-RANGE", "Fleet Utilization % Within [0%, 100%]");

  // ── 1. FLEET VALUATION, LTV, ASSET COVER RATIO (VMC) & SCRAP FLOOR ──
  let computedLtv: number | undefined;
  if (shipDebt !== undefined && fleetMv !== undefined && fleetMv > 0) {
    computedLtv = (shipDebt / fleetMv) * 100;
    if (fleetLtv !== undefined) {
      const diff = fleetLtv - computedLtv;
      addCheck({
        id: "SHIP-LTV-PROOF",
        kind: "SHIP_LTV_ACR",
        sheetName: getRef("fleetLtvPct")?.sheet ?? primarySheet,
        category: "Fleet LTV & Asset Cover (VMC)",
        title: "Fleet Charter-Free LTV Proof (Ship Debt / Fleet Market Value)",
        expectedValue: computedLtv,
        actualValue: fleetLtv,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `Computed Fleet LTV = ${computedLtv.toFixed(2)}% vs Reported ${fleetLtv.toFixed(2)}%.`,
        refs: collectRefs("totalShipDebt", "fleetMarketValue", "fleetLtvPct"),
      });
    }
  }
  const effLtv = computedLtv !== undefined && fleetLtv !== undefined ? Math.max(computedLtv, fleetLtv) : (fleetLtv ?? computedLtv);
  if (effLtv !== undefined) {
    const status: ShipDebtCheckStatus = effLtv > 80.0 ? "FAIL" : effLtv > maxLtvPct ? "WARNING" : "PASS";
    addCheck({
      id: "SHIP-LTV-GATE",
      kind: "SHIP_LTV_ACR",
      sheetName: getRef("fleetLtvPct")?.sheet ?? getRef("totalShipDebt")?.sheet ?? primarySheet,
      category: "Fleet LTV & Asset Cover (VMC)",
      title: `Maximum Fleet LTV Gate (<= ${maxLtvPct.toFixed(1)}% PASS, non-overridable FAIL > 80.0%)`,
      expectedValue: maxLtvPct,
      actualValue: effLtv,
      variance: effLtv - maxLtvPct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Fleet LTV (${effLtv.toFixed(2)}%) clears <= ${maxLtvPct.toFixed(1)}% maritime banking cap.`
          : status === "WARNING"
            ? `WATCH: Fleet LTV (${effLtv.toFixed(2)}%) exceeds ${maxLtvPct.toFixed(1)}% syndicate target.`
            : `EXCESS FLEET LEVERAGE: Fleet LTV (${effLtv.toFixed(2)}%) breaches 80.0% ship mortgage ceiling!`,
      refs: collectRefs("fleetLtvPct", "totalShipDebt", "fleetMarketValue"),
    });
  }

  let computedAcr: number | undefined;
  if (fleetMv !== undefined && shipDebt !== undefined && shipDebt > 0) {
    computedAcr = (fleetMv / shipDebt) * 100;
    if (acrPct !== undefined) {
      const diff = acrPct - computedAcr;
      addCheck({
        id: "SHIP-ACR-PROOF",
        kind: "SHIP_LTV_ACR",
        sheetName: getRef("assetCoverRatioPct")?.sheet ?? primarySheet,
        category: "Fleet LTV & Asset Cover (VMC)",
        title: "Asset Cover Ratio / VMC Proof (Fleet Market Value / Ship Debt)",
        expectedValue: computedAcr,
        actualValue: acrPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
        detail: `Computed ACR = ${computedAcr.toFixed(2)}% vs Reported ${acrPct.toFixed(2)}%.`,
        refs: collectRefs("fleetMarketValue", "totalShipDebt", "assetCoverRatioPct"),
      });
    }
  }
  const effAcr = computedAcr !== undefined && acrPct !== undefined ? Math.min(computedAcr, acrPct) : (acrPct ?? computedAcr);
  if (effAcr !== undefined) {
    const status: ShipDebtCheckStatus = effAcr < 115.0 ? "FAIL" : effAcr < minAcrPct ? "WARNING" : "PASS";
    addCheck({
      id: "SHIP-ACR-GATE",
      kind: "SHIP_LTV_ACR",
      sheetName: getRef("assetCoverRatioPct")?.sheet ?? getRef("fleetMarketValue")?.sheet ?? primarySheet,
      category: "Fleet LTV & Asset Cover (VMC)",
      title: `Minimum Security Value (VMC / ACR) Covenant Gate (>= ${minAcrPct.toFixed(1)}% PASS, non-overridable FAIL < 115.0%)`,
      expectedValue: minAcrPct,
      actualValue: effAcr,
      variance: effAcr - minAcrPct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Fleet Asset Cover Ratio (${effAcr.toFixed(2)}%) clears >= ${minAcrPct.toFixed(1)}% VMC collateral covenant.`
          : status === "WARNING"
            ? `WATCH: Fleet ACR (${effAcr.toFixed(2)}%) is below ${minAcrPct.toFixed(1)}% target cushion.`
            : `VMC COLLATERAL BREACH: Fleet ACR (${effAcr.toFixed(2)}%) fell below 115.0% floor — mandatory prepayment or additional vessel mortgage required!`,
      refs: collectRefs("assetCoverRatioPct", "fleetMarketValue", "totalShipDebt"),
    });
  }

  let computedScrapVal: number | undefined;
  if (fleetLdt !== undefined && fleetLdt > 0 && scrapPrice !== undefined && scrapPrice > 0) {
    computedScrapVal = fleetLdt * scrapPrice;
    if (scrapVal !== undefined) {
      const diff = scrapVal - computedScrapVal;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(computedScrapVal) * 0.005);
      addCheck({
        id: "SHIP-SCRAP-VALUE-PROOF",
        kind: "SHIP_LTV_ACR",
        sheetName: getRef("fleetScrapValue")?.sheet ?? primarySheet,
        category: "Fleet LTV & Asset Cover (VMC)",
        title: "Fleet Demolition / Scrap Value Proof (Total LDT × Scrap Price $/LDT)",
        expectedValue: computedScrapVal,
        actualValue: scrapVal,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `${fleetLdt.toFixed(0)} LDT × ${currency} ${scrapPrice.toFixed(0)}/LDT = ${formatShipMoney(computedScrapVal, currency)} vs Reported ${formatShipMoney(scrapVal, currency)}.`,
        refs: collectRefs("fleetTotalLdt", "scrapPricePerLdt", "fleetScrapValue"),
      });
    }
  }

  if (avgAge !== undefined && avgAge >= 0) {
    const status: ShipDebtCheckStatus = avgAge > 20.0 ? "FAIL" : avgAge > maxFleetAgeYears ? "WARNING" : "PASS";
    addCheck({
      id: "SHIP-FLEET-AGE-GATE",
      kind: "SHIP_LTV_ACR",
      sheetName: getRef("fleetAvgAgeYears")?.sheet ?? primarySheet,
      category: "Fleet LTV & Asset Cover (VMC)",
      title: `Fleet Average Age Gate (<= ${maxFleetAgeYears.toFixed(1)} yrs PASS, non-overridable FAIL > 20.0 yrs)`,
      expectedValue: maxFleetAgeYears,
      actualValue: avgAge,
      variance: avgAge - maxFleetAgeYears,
      unit: "YRS",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Fleet average age (${avgAge.toFixed(1)} yrs) clears <= ${maxFleetAgeYears.toFixed(1)} yrs modern-tonnage bar.`
          : status === "WARNING"
            ? `WATCH: Fleet average age (${avgAge.toFixed(1)} yrs) exceeds ${maxFleetAgeYears.toFixed(1)} yrs — elevated special-survey drydock CapEx.`
            : `OBSOLESCENCE CLIFF: Fleet average age (${avgAge.toFixed(1)} yrs) exceeds 20.0-year commercial chartering limit!`,
      refs: collectRefs("fleetAvgAgeYears"),
    });
  }

  // ── 2. TCE RATE, DAILY CASH BREAKEVEN, DSCR & FREE LIQUIDITY ──
  let computedTce: number | undefined;
  if (grossVoyRev !== undefined && voyExp !== undefined && opDays !== undefined && opDays > 0) {
    computedTce = (grossVoyRev - voyExp) / opDays;
    if (tceRate !== undefined) {
      const diff = tceRate - computedTce;
      const tol = Math.max(50, Math.abs(computedTce) * 0.01);
      addCheck({
        id: "SHIP-TCE-PROOF",
        kind: "SHIP_TCE_DSCR",
        sheetName: getRef("tceDailyRate")?.sheet ?? primarySheet,
        category: "TCE, Breakeven & Debt Service",
        title: "Time Charter Equivalent (TCE) Proof ((Gross Voyage Rev − Voyage Exp) / Operating Days)",
        expectedValue: computedTce,
        actualValue: tceRate,
        variance: diff,
        unit: "RATE_DAY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `(${formatShipMoney(grossVoyRev, currency)} − ${formatShipMoney(voyExp, currency)}) / ${opDays.toFixed(0)} days = ${currency} ${computedTce.toFixed(0)}/day vs Reported ${currency} ${tceRate.toFixed(0)}/day.`,
        refs: collectRefs("grossVoyageRevenue", "voyageExpenses", "operatingDays", "tceDailyRate"),
      });
    }
  }
  const effTce = computedTce !== undefined && tceRate !== undefined ? Math.min(computedTce, tceRate) : (tceRate ?? computedTce);

  let computedBe: number | undefined;
  if (dailyOpex !== undefined && dailyDs !== undefined) {
    computedBe = dailyOpex + (dailyGna ?? 0) + dailyDs + (dailyDrydock ?? 0);
    if (cashBe !== undefined) {
      const diff = cashBe - computedBe;
      const tol = Math.max(50, Math.abs(computedBe) * 0.01);
      addCheck({
        id: "SHIP-BREAKEVEN-BRIDGE",
        kind: "SHIP_TCE_DSCR",
        sheetName: getRef("dailyCashBreakeven")?.sheet ?? primarySheet,
        category: "TCE, Breakeven & Debt Service",
        title: "Daily Cash Breakeven Bridge (OPEX + G&A + Debt Service + Drydock Reserve)",
        expectedValue: computedBe,
        actualValue: cashBe,
        variance: diff,
        unit: "RATE_DAY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `OPEX (${dailyOpex.toFixed(0)}) + G&A (${(dailyGna ?? 0).toFixed(0)}) + Debt Service (${dailyDs.toFixed(0)}) + Drydock (${(dailyDrydock ?? 0).toFixed(0)}) = ${currency} ${computedBe.toFixed(0)}/day vs Reported ${currency} ${cashBe.toFixed(0)}/day.`,
        refs: collectRefs("dailyOpex", "dailyGna", "dailyDebtService", "dailyDrydockReserve", "dailyCashBreakeven"),
      });
    }
  }
  const effBe = computedBe !== undefined && cashBe !== undefined ? Math.max(computedBe, cashBe) : (cashBe ?? computedBe);

  if (effTce !== undefined && effBe !== undefined && effBe > 0) {
    const headroom = effTce - effBe;
    const status: ShipDebtCheckStatus = headroom < 0 ? "FAIL" : headroom < effBe * 0.1 ? "WARNING" : "PASS";
    addCheck({
      id: "SHIP-TCE-BREAKEVEN-GATE",
      kind: "SHIP_TCE_DSCR",
      sheetName: getRef("tceDailyRate")?.sheet ?? getRef("dailyCashBreakeven")?.sheet ?? primarySheet,
      category: "TCE, Breakeven & Debt Service",
      title: "TCE vs Daily Cash Breakeven Cash-Flow Gate (TCE >= 110% Breakeven PASS, FAIL < Breakeven)",
      expectedValue: effBe,
      actualValue: effTce,
      variance: headroom,
      unit: "RATE_DAY",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Fleet TCE (${currency} ${effTce.toFixed(0)}/day) beats Cash Breakeven (${currency} ${effBe.toFixed(0)}/day) by +${currency} ${headroom.toFixed(0)}/day.`
          : status === "WARNING"
            ? `WATCH: Thin TCE margin (+${currency} ${headroom.toFixed(0)}/day above ${currency} ${effBe.toFixed(0)}/day breakeven).`
            : `CASH BURN DEFICIT: Fleet TCE (${currency} ${effTce.toFixed(0)}/day) is BELOW Cash Breakeven (${currency} ${effBe.toFixed(0)}/day) by ${currency} ${Math.abs(headroom).toFixed(0)}/day!`,
      refs: collectRefs("tceDailyRate", "dailyCashBreakeven"),
    });
  }

  if (charterCov !== undefined && charterCov >= 0 && charterCov <= 100) {
    const status: ShipDebtCheckStatus = charterCov < 15.0 ? "FAIL" : charterCov < 50.0 ? "WARNING" : "PASS";
    addCheck({
      id: "SHIP-CHARTER-COV-GATE",
      kind: "SHIP_TCE_DSCR",
      sheetName: getRef("charterCoveragePct")?.sheet ?? primarySheet,
      category: "TCE, Breakeven & Debt Service",
      title: "Next-12M Time-Charter Coverage Gate (>= 50.0% PASS, FAIL < 15.0% Spot Exposure)",
      expectedValue: 50.0,
      actualValue: charterCov,
      variance: charterCov - 50.0,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: ${charterCov.toFixed(1)}% of next-12M revenue days are fixed on period time charters.`
          : status === "WARNING"
            ? `WATCH: Charter coverage (${charterCov.toFixed(1)}%) leaves majority of fleet exposed to spot freight volatility.`
            : `SPOT VOLATILITY RISK: Only ${charterCov.toFixed(1)}% of fleet days are contracted (< 15% floor)!`,
      refs: collectRefs("charterCoveragePct"),
    });
  }

  let computedDscr: number | undefined;
  if (fleetEbitda !== undefined && annDs !== undefined && annDs > 0) {
    computedDscr = fleetEbitda / annDs;
    if (fleetDscr !== undefined) {
      const diff = fleetDscr - computedDscr;
      addCheck({
        id: "SHIP-DSCR-PROOF",
        kind: "SHIP_TCE_DSCR",
        sheetName: getRef("fleetDscrX")?.sheet ?? primarySheet,
        category: "TCE, Breakeven & Debt Service",
        title: "Fleet DSCR Proof (Fleet EBITDA / Annual Debt Service)",
        expectedValue: computedDscr,
        actualValue: fleetDscr,
        variance: diff,
        unit: "X",
        currency,
        status: Math.abs(diff) <= 0.03 ? "PASS" : "FAIL",
        detail: `Computed Fleet DSCR = ${computedDscr.toFixed(2)}x vs Reported ${fleetDscr.toFixed(2)}x.`,
        refs: collectRefs("fleetEbitda", "annualDebtService", "fleetDscrX"),
      });
    }
  }
  const effDscr = computedDscr !== undefined && fleetDscr !== undefined ? Math.min(computedDscr, fleetDscr) : (fleetDscr ?? computedDscr);
  if (effDscr !== undefined) {
    const status: ShipDebtCheckStatus = effDscr < 1.0 ? "FAIL" : effDscr < minDscrX ? "WARNING" : "PASS";
    addCheck({
      id: "SHIP-DSCR-GATE",
      kind: "SHIP_TCE_DSCR",
      sheetName: getRef("fleetDscrX")?.sheet ?? primarySheet,
      category: "TCE, Breakeven & Debt Service",
      title: `Fleet DSCR Gate (>= ${minDscrX.toFixed(2)}x PASS, non-overridable FAIL < 1.00x)`,
      expectedValue: minDscrX,
      actualValue: effDscr,
      variance: effDscr - minDscrX,
      unit: "X",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Fleet DSCR (${effDscr.toFixed(2)}x) clears >= ${minDscrX.toFixed(2)}x bank covenant.`
          : status === "WARNING"
            ? `WATCH: Fleet DSCR (${effDscr.toFixed(2)}x) trails ${minDscrX.toFixed(2)}x covenant.`
            : `DEBT SERVICE BREACH: Fleet DSCR (${effDscr.toFixed(2)}x) fell below 1.00x cash break-even!`,
      refs: collectRefs("fleetDscrX", "fleetEbitda", "annualDebtService"),
    });
  }

  const effVesselCount = vesselCount ?? (vessels.length > 0 ? vessels.length : undefined);
  let computedLiqPerVessel: number | undefined;
  if (unresLiq !== undefined && effVesselCount !== undefined && effVesselCount > 0) {
    computedLiqPerVessel = unresLiq / effVesselCount;
    if (liqPerVessel !== undefined) {
      const diff = liqPerVessel - computedLiqPerVessel;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(computedLiqPerVessel) * 0.01);
      addCheck({
        id: "SHIP-LIQ-PER-VESSEL-PROOF",
        kind: "SHIP_TCE_DSCR",
        sheetName: getRef("liquidityPerVessel")?.sheet ?? primarySheet,
        category: "TCE, Breakeven & Debt Service",
        title: "Minimum Free Liquidity per Vessel Proof (Unrestricted Liquidity / Vessel Count)",
        expectedValue: computedLiqPerVessel,
        actualValue: liqPerVessel,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `${formatShipMoney(unresLiq, currency)} / ${effVesselCount} vessels = ${formatShipMoney(computedLiqPerVessel, currency)}/vessel vs Reported ${formatShipMoney(liqPerVessel, currency)}/vessel.`,
        refs: collectRefs("unrestrictedLiquidity", "vesselCount", "liquidityPerVessel"),
      });
    }
  }
  const effLiqPerVessel =
    computedLiqPerVessel !== undefined && liqPerVessel !== undefined
      ? Math.min(computedLiqPerVessel, liqPerVessel)
      : (liqPerVessel ?? computedLiqPerVessel);
  if (effLiqPerVessel !== undefined) {
    const floorAmt = 500_000;
    const targetAmt = minLiqPerVesselM * 1_000_000;
    const status: ShipDebtCheckStatus = effLiqPerVessel < floorAmt ? "FAIL" : effLiqPerVessel < targetAmt ? "WARNING" : "PASS";
    addCheck({
      id: "SHIP-MIN-LIQ-GATE",
      kind: "SHIP_TCE_DSCR",
      sheetName: getRef("unrestrictedLiquidity")?.sheet ?? primarySheet,
      category: "TCE, Breakeven & Debt Service",
      title: `Minimum Free Liquidity per Vessel Gate (>= ${formatShipMoney(targetAmt, currency)} PASS, non-overridable FAIL < ${formatShipMoney(floorAmt, currency)})`,
      expectedValue: targetAmt,
      actualValue: effLiqPerVessel,
      variance: effLiqPerVessel - targetAmt,
      unit: "MONEY",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Free liquidity (${formatShipMoney(effLiqPerVessel, currency)}/vessel) clears maritime minimum cash covenant.`
          : status === "WARNING"
            ? `WATCH: Free liquidity (${formatShipMoney(effLiqPerVessel, currency)}/vessel) is below ${formatShipMoney(targetAmt, currency)}/vessel policy.`
            : `LIQUIDITY COVENANT BREACH: Free cash (${formatShipMoney(effLiqPerVessel, currency)}/vessel) fell below ${formatShipMoney(floorAmt, currency)}/vessel floor!`,
      refs: collectRefs("unrestrictedLiquidity", "liquidityPerVessel", "vesselCount"),
    });
  }

  // ── 3. POSEIDON PRINCIPLES AER & FLEET UTILIZATION ──
  let computedPoseidonDelta: number | undefined;
  if (actualAer !== undefined && actualAer > 0 && imoAer !== undefined && imoAer > 0) {
    computedPoseidonDelta = ((actualAer - imoAer) / imoAer) * 100;
    if (poseidonDelta !== undefined) {
      const diff = poseidonDelta - computedPoseidonDelta;
      addCheck({
        id: "SHIP-POSEIDON-PROOF",
        kind: "SHIP_POSEIDON_ESG",
        sheetName: getRef("poseidonDeltaPct")?.sheet ?? primarySheet,
        category: "Poseidon Principles & IMO ESG",
        title: "Poseidon Principles Alignment Delta Proof ((Actual AER − IMO Trajectory) / IMO Trajectory)",
        expectedValue: computedPoseidonDelta,
        actualValue: poseidonDelta,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `(${actualAer.toFixed(2)} − ${imoAer.toFixed(2)}) / ${imoAer.toFixed(2)} = ${computedPoseidonDelta.toFixed(2)}% vs Reported ${poseidonDelta.toFixed(2)}%.`,
        refs: collectRefs("actualAer", "imoTrajectoryAer", "poseidonDeltaPct"),
      });
    }
  }
  const effPoseidonDelta =
    computedPoseidonDelta !== undefined && poseidonDelta !== undefined
      ? Math.max(computedPoseidonDelta, poseidonDelta)
      : (poseidonDelta ?? computedPoseidonDelta);
  if (effPoseidonDelta !== undefined) {
    const status: ShipDebtCheckStatus = effPoseidonDelta > 15.0 ? "FAIL" : effPoseidonDelta > maxPoseidonDeltaPct ? "WARNING" : "PASS";
    addCheck({
      id: "SHIP-POSEIDON-GATE",
      kind: "SHIP_POSEIDON_ESG",
      sheetName: getRef("poseidonDeltaPct")?.sheet ?? getRef("actualAer")?.sheet ?? primarySheet,
      category: "Poseidon Principles & IMO ESG",
      title: `Poseidon Principles Alignment Gate (<= ${maxPoseidonDeltaPct.toFixed(1)}% PASS, non-overridable FAIL > +15.0%)`,
      expectedValue: maxPoseidonDeltaPct,
      actualValue: effPoseidonDelta,
      variance: effPoseidonDelta - maxPoseidonDeltaPct,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `ALIGNED: Fleet AER beats IMO Net-Zero trajectory (${effPoseidonDelta.toFixed(2)}% delta).`
          : status === "WARNING"
            ? `WATCH: Fleet AER exceeds IMO trajectory by +${effPoseidonDelta.toFixed(2)}% — sustainability-linked loan margin step-up risk.`
            : `STRANDED-ASSET BREACH: Fleet AER exceeds IMO trajectory by +${effPoseidonDelta.toFixed(2)}% (> +15% Poseidon Principles ceiling)!`,
      refs: collectRefs("actualAer", "imoTrajectoryAer", "poseidonDeltaPct"),
    });
  }

  if (fleetUtil !== undefined && fleetUtil >= 0 && fleetUtil <= 100) {
    const status: ShipDebtCheckStatus = fleetUtil < 85.0 ? "FAIL" : fleetUtil < 95.0 ? "WARNING" : "PASS";
    addCheck({
      id: "SHIP-UTILIZATION-GATE",
      kind: "SHIP_POSEIDON_ESG",
      sheetName: getRef("fleetUtilizationPct")?.sheet ?? primarySheet,
      category: "Poseidon Principles & IMO ESG",
      title: "Fleet Operating Utilization Gate (>= 95.0% PASS, FAIL < 85.0% Chronic Off-Hire)",
      expectedValue: 95.0,
      actualValue: fleetUtil,
      variance: fleetUtil - 95.0,
      unit: "PCT",
      currency,
      status,
      detail:
        status === "PASS"
          ? `PASS: Fleet utilization (${fleetUtil.toFixed(1)}%) clears >= 95.0% commercial reliability standard.`
          : status === "WARNING"
            ? `WATCH: Elevated off-hire / drydock downtime (${fleetUtil.toFixed(1)}% utilization).`
            : `CHRONIC OFF-HIRE FAILURE: Fleet utilization (${fleetUtil.toFixed(1)}%) dropped below 85.0% floor!`,
      refs: collectRefs("fleetUtilizationPct"),
    });
  }

  // ── 4. VESSEL-BY-VESSEL COLLATERAL SCHEDULE ──
  let schedTotalMv: number | undefined;
  let schedTotalDebt: number | undefined;
  let schedTotalLdt: number | undefined;

  if (vessels.length > 0) {
    const primaryIdx = vessels[0]!.tableIdx;
    const distinctTables = new Set(vessels.map((v) => v.tableIdx));
    const multiTbl = distinctTables.size > 1;
    if (multiTbl) warnings.push(`Multiple Vessel Collateral tables (${distinctTables.size}) detected; headline reconciliation scoped to primary table.`);
    const tid = (t: number) => (multiTbl ? `-T${t}` : "");

    const seen = new Set<string>();
    let dupIdx = 0;
    for (const v of vessels) {
      const k = `${v.tableIdx}:${v.vesselName.toLowerCase()}`;
      if (seen.has(k)) {
        dupIdx++;
        addCheck({
          id: dupIdx === 1 ? `SHIP-VESSEL-DUP${tid(v.tableIdx)}` : `SHIP-VESSEL-DUP-${dupIdx}${tid(v.tableIdx)}`,
          kind: "SHIP_VESSEL_SCHEDULE",
          sheetName: v.refs.marketValue?.sheet ?? primarySheet,
          category: "Vessel Collateral Schedule",
          title: `Duplicate Vessel in Mortgage Schedule (${v.vesselName})`,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Vessel "${v.vesselName}" appears multiple times in the same mortgage collateral schedule.`,
          refs: [v.refs.marketValue, v.refs.allocatedDebt].filter(Boolean) as ShipDebtCellRef[],
        });
      }
      seen.add(k);

      if (v.marketValue !== undefined && v.marketValue <= 0) {
        addCheck({
          id: `SHIP-VESSEL-NONPOS-MV-${v.row}${tid(v.tableIdx)}`,
          kind: "SHIP_VESSEL_SCHEDULE",
          sheetName: v.refs.marketValue?.sheet ?? primarySheet,
          category: "Vessel Collateral Schedule",
          title: `Non-Positive Market Value — ${v.vesselName}`,
          expectedValue: 1,
          actualValue: v.marketValue,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Vessel "${v.vesselName}" reports non-positive charter-free value (${formatShipMoney(v.marketValue, currency)}).`,
          refs: v.refs.marketValue ? [v.refs.marketValue] : [],
        });
      }
      if (v.allocatedDebt !== undefined && v.allocatedDebt < 0) {
        addCheck({
          id: `SHIP-VESSEL-NEG-DEBT-${v.row}${tid(v.tableIdx)}`,
          kind: "SHIP_VESSEL_SCHEDULE",
          sheetName: v.refs.allocatedDebt?.sheet ?? primarySheet,
          category: "Vessel Collateral Schedule",
          title: `Negative Allocated Debt — ${v.vesselName}`,
          expectedValue: 0,
          actualValue: v.allocatedDebt,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Vessel "${v.vesselName}" reports negative allocated ship debt (${formatShipMoney(v.allocatedDebt, currency)}).`,
          refs: v.refs.allocatedDebt ? [v.refs.allocatedDebt] : [],
        });
      }
      if (v.ageYears !== undefined && v.ageYears < 0) {
        addCheck({
          id: `SHIP-VESSEL-NEG-AGE-${v.row}${tid(v.tableIdx)}`,
          kind: "SHIP_VESSEL_SCHEDULE",
          sheetName: v.refs.marketValue?.sheet ?? primarySheet,
          category: "Vessel Collateral Schedule",
          title: `Negative Vessel Age — ${v.vesselName}`,
          expectedValue: 0,
          actualValue: v.ageYears,
          unit: "YRS",
          currency,
          status: "FAIL",
          detail: `Vessel "${v.vesselName}" reports negative age (${v.ageYears} yrs).`,
          refs: v.refs.marketValue ? [v.refs.marketValue] : [],
        });
      }
      if (v.ldt !== undefined && v.ldt <= 0) {
        addCheck({
          id: `SHIP-VESSEL-NONPOS-LDT-${v.row}${tid(v.tableIdx)}`,
          kind: "SHIP_VESSEL_SCHEDULE",
          sheetName: v.refs.marketValue?.sheet ?? primarySheet,
          category: "Vessel Collateral Schedule",
          title: `Non-Positive Vessel LDT — ${v.vesselName}`,
          expectedValue: 1,
          actualValue: v.ldt,
          unit: "LDT",
          currency,
          status: "FAIL",
          detail: `Vessel "${v.vesselName}" reports non-positive LDT (${v.ldt}).`,
          refs: v.refs.marketValue ? [v.refs.marketValue] : [],
        });
      }
      if (v.marketValue !== undefined && v.marketValue > 0 && v.allocatedDebt !== undefined && v.vesselLtvPct !== undefined) {
        const expLtv = (v.allocatedDebt / v.marketValue) * 100;
        const diff = v.vesselLtvPct - expLtv;
        addCheck({
          id: `SHIP-VESSEL-LTV-${v.row}${tid(v.tableIdx)}`,
          kind: "SHIP_VESSEL_SCHEDULE",
          sheetName: v.refs.vesselLtvPct?.sheet ?? primarySheet,
          category: "Vessel Collateral Schedule",
          title: `Vessel LTV Proof — ${v.vesselName}`,
          expectedValue: expLtv,
          actualValue: v.vesselLtvPct,
          variance: diff,
          unit: "PCT",
          currency,
          status: Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
          detail: `Debt / Market Value = ${expLtv.toFixed(2)}% vs Reported ${v.vesselLtvPct.toFixed(2)}%.`,
          refs: [v.refs.allocatedDebt, v.refs.marketValue, v.refs.vesselLtvPct].filter(Boolean) as ShipDebtCellRef[],
        });
      }
      if (v.marketValue !== undefined && v.allocatedDebt !== undefined && v.allocatedDebt > 0 && v.vesselAcrPct !== undefined) {
        const expAcr = (v.marketValue / v.allocatedDebt) * 100;
        const diff = v.vesselAcrPct - expAcr;
        addCheck({
          id: `SHIP-VESSEL-ACR-${v.row}${tid(v.tableIdx)}`,
          kind: "SHIP_VESSEL_SCHEDULE",
          sheetName: v.refs.vesselAcrPct?.sheet ?? primarySheet,
          category: "Vessel Collateral Schedule",
          title: `Vessel Asset Cover Ratio (ACR) Proof — ${v.vesselName}`,
          expectedValue: expAcr,
          actualValue: v.vesselAcrPct,
          variance: diff,
          unit: "PCT",
          currency,
          status: Math.abs(diff) <= 0.75 ? "PASS" : "FAIL",
          detail: `Market Value / Debt = ${expAcr.toFixed(2)}% vs Reported ${v.vesselAcrPct.toFixed(2)}%.`,
          refs: [v.refs.marketValue, v.refs.allocatedDebt, v.refs.vesselAcrPct].filter(Boolean) as ShipDebtCellRef[],
        });
      }
    }

    const pRows = vessels.filter((v) => v.tableIdx === primaryIdx);
    if (pRows.some((r) => r.marketValue !== undefined)) schedTotalMv = pRows.reduce((a, r) => a + (r.marketValue ?? 0), 0);
    if (pRows.some((r) => r.allocatedDebt !== undefined)) schedTotalDebt = pRows.reduce((a, r) => a + (r.allocatedDebt ?? 0), 0);
    if (pRows.some((r) => r.ldt !== undefined)) schedTotalLdt = pRows.reduce((a, r) => a + (r.ldt ?? 0), 0);

    for (const ft of footings) {
      const slice = vessels.slice(ft.start, ft.end);
      if (ft.mv) {
        const s = slice.reduce((a, r) => a + (r.marketValue ?? 0), 0);
        const diff = ft.mv.value - s;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(s) * 0.005);
        addCheck({
          id: `SHIP-VESSEL-FOOT-MV${tid(ft.tableIdx)}`,
          kind: "SHIP_VESSEL_SCHEDULE",
          sheetName: ft.sheet,
          category: "Vessel Collateral Schedule",
          title: "Vessel Schedule Market Value Footing Proof",
          expectedValue: s,
          actualValue: ft.mv.value,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Sum of Vessel Market Values (${formatShipMoney(s, currency)}) vs Total Row (${formatShipMoney(ft.mv.value, currency)}).`,
          refs: [ft.mv.ref],
        });
      }
      if (ft.debt) {
        const s = slice.reduce((a, r) => a + (r.allocatedDebt ?? 0), 0);
        const diff = ft.debt.value - s;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(s) * 0.005);
        addCheck({
          id: `SHIP-VESSEL-FOOT-DEBT${tid(ft.tableIdx)}`,
          kind: "SHIP_VESSEL_SCHEDULE",
          sheetName: ft.sheet,
          category: "Vessel Collateral Schedule",
          title: "Vessel Schedule Allocated Debt Footing Proof",
          expectedValue: s,
          actualValue: ft.debt.value,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Sum of Vessel Debt (${formatShipMoney(s, currency)}) vs Total Row (${formatShipMoney(ft.debt.value, currency)}).`,
          refs: [ft.debt.ref],
        });
      }
      if (ft.ldt) {
        const s = slice.reduce((a, r) => a + (r.ldt ?? 0), 0);
        const diff = ft.ldt.value - s;
        addCheck({
          id: `SHIP-VESSEL-FOOT-LDT${tid(ft.tableIdx)}`,
          kind: "SHIP_VESSEL_SCHEDULE",
          sheetName: ft.sheet,
          category: "Vessel Collateral Schedule",
          title: "Vessel Schedule LDT Footing Proof",
          expectedValue: s,
          actualValue: ft.ldt.value,
          variance: diff,
          unit: "LDT",
          currency,
          status: Math.abs(diff) <= Math.max(10, Math.abs(s) * 0.005) ? "PASS" : "FAIL",
          detail: `Sum of Vessel LDT (${s.toFixed(0)}) vs Total Row (${ft.ldt.value.toFixed(0)}).`,
          refs: [ft.ldt.ref],
        });
      }
    }

    if (schedTotalMv !== undefined && fleetMv !== undefined) {
      const diff = schedTotalMv - fleetMv;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(fleetMv) * 0.005);
      addCheck({
        id: "SHIP-VESSEL-HEADLINE-MV",
        kind: "SHIP_VESSEL_SCHEDULE",
        sheetName: pRows[0]?.refs.marketValue?.sheet ?? primarySheet,
        category: "Vessel Collateral Schedule",
        title: "Vessel Schedule Market Value Reconciles to Headline Fleet Valuation",
        expectedValue: fleetMv,
        actualValue: schedTotalMv,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Schedule Market Value (${formatShipMoney(schedTotalMv, currency)}) vs Headline Fleet Value (${formatShipMoney(fleetMv, currency)}).`,
        refs: collectRefs("fleetMarketValue"),
      });
    }
    if (schedTotalDebt !== undefined && shipDebt !== undefined) {
      const diff = schedTotalDebt - shipDebt;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(shipDebt) * 0.005);
      addCheck({
        id: "SHIP-VESSEL-HEADLINE-DEBT",
        kind: "SHIP_VESSEL_SCHEDULE",
        sheetName: pRows[0]?.refs.allocatedDebt?.sheet ?? primarySheet,
        category: "Vessel Collateral Schedule",
        title: "Vessel Schedule Allocated Debt Reconciles to Headline Ship Debt",
        expectedValue: shipDebt,
        actualValue: schedTotalDebt,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Schedule Debt (${formatShipMoney(schedTotalDebt, currency)}) vs Headline Ship Debt (${formatShipMoney(shipDebt, currency)}).`,
        refs: collectRefs("totalShipDebt"),
      });
    }
    if (schedTotalLdt !== undefined && fleetLdt !== undefined) {
      const diff = schedTotalLdt - fleetLdt;
      addCheck({
        id: "SHIP-VESSEL-HEADLINE-LDT",
        kind: "SHIP_VESSEL_SCHEDULE",
        sheetName: pRows[0]?.refs.marketValue?.sheet ?? primarySheet,
        category: "Vessel Collateral Schedule",
        title: "Vessel Schedule LDT Reconciles to Headline Fleet LDT",
        expectedValue: fleetLdt,
        actualValue: schedTotalLdt,
        variance: diff,
        unit: "LDT",
        currency,
        status: Math.abs(diff) <= Math.max(10, Math.abs(fleetLdt) * 0.005) ? "PASS" : "FAIL",
        detail: `Schedule LDT (${schedTotalLdt.toFixed(0)}) vs Headline Fleet LDT (${fleetLdt.toFixed(0)}).`,
        refs: collectRefs("fleetTotalLdt"),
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
      (c.kind === "SHIP_EVAL_ERROR" ||
        c.id.endsWith("-GATE") ||
        c.id.endsWith("-PROOF") ||
        c.id.endsWith("-BRIDGE") ||
        c.id.endsWith("-NEG") ||
        c.id.endsWith("-NONPOS") ||
        c.id.endsWith("-RANGE") ||
        c.id.startsWith("SHIP-VESSEL-")),
  );

  let shipDebtScore = totalChecks === 0 ? 0 : Math.round(((passCount + warningCount * 0.6) / totalChecks) * 100);
  if (hasCritical && shipDebtScore > 55) shipDebtScore = 55;
  shipDebtScore = Math.max(0, Math.min(100, shipDebtScore));

  const shipDebtGrade: ShipDebtMetrics["shipDebtGrade"] =
    shipDebtScore >= 95 ? "A+" : shipDebtScore >= 85 ? "A" : shipDebtScore >= 75 ? "B" : shipDebtScore >= 65 ? "C" : shipDebtScore >= 50 ? "D" : "F";
  const overallStatus: ShipDebtAuditReport["overallStatus"] =
    totalChecks === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  if (totalChecks === 0) warnings.push("Maritime Shipping anchors were detected, but insufficient paired metrics were present to run deterministic proofs.");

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
      vesselCount: effVesselCount,
      fleetMarketValue: fleetMv,
      totalShipDebt: shipDebt,
      fleetLtvPct: fleetLtv ?? computedLtv,
      assetCoverRatioPct: acrPct ?? computedAcr,
      fleetTotalLdt: fleetLdt,
      scrapPricePerLdt: scrapPrice,
      fleetScrapValue: scrapVal ?? computedScrapVal,
      fleetAvgAgeYears: avgAge,
      grossVoyageRevenue: grossVoyRev,
      voyageExpenses: voyExp,
      operatingDays: opDays,
      tceDailyRate: tceRate ?? computedTce,
      dailyOpex,
      dailyGna,
      dailyDebtService: dailyDs,
      dailyDrydockReserve: dailyDrydock,
      dailyCashBreakeven: cashBe ?? computedBe,
      charterCoveragePct: charterCov,
      fleetEbitda,
      annualDebtService: annDs,
      fleetDscrX: fleetDscr ?? computedDscr,
      unrestrictedLiquidity: unresLiq,
      liquidityPerVessel: liqPerVessel ?? computedLiqPerVessel,
      actualAer,
      imoTrajectoryAer: imoAer,
      poseidonDeltaPct: poseidonDelta ?? computedPoseidonDelta,
      fleetUtilizationPct: fleetUtil,
      scheduleVesselCount: overallStatus === "INCOMPLETE" ? 0 : vessels.length,
      scheduleTotalMarketValue: schedTotalMv,
      scheduleTotalDebt: schedTotalDebt,
      scheduleTotalLdt: schedTotalLdt,
      shipDebtScore,
      shipDebtGrade,
    },
    checks,
    vessels: overallStatus === "INCOMPLETE" ? [] : vessels,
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

export function renderShippingFleetDebtMarkdown(
  report: ShipDebtAuditReport,
  engagement?: { clientName?: string; engagementPeriod?: string; periodLabel?: string; preparedBy?: string; reviewer?: string },
): string {
  const m = report.metrics;
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fx = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");
  const fr = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${m.currency} ${v.toFixed(0)}/day` : "—");
  const periodStr = engagement?.engagementPeriod ?? engagement?.periodLabel;
  const lines: string[] = [
    `# Crossfoot Institutional Maritime Shipping, Fleet Mortgage & Poseidon Principles Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${report.version} (Enterprise Super-Engine #42 · 1,770 Canonical Functions!)`,
    `- **Source:** ${escMdCodeSpan(report.sourceName)} (${report.sourceKind.toUpperCase()})`,
  ];
  if (engagement?.clientName) lines.push(`- **Shipowner / Borrower:** ${escMdInline(engagement.clientName)}`);
  if (periodStr) lines.push(`- **Reporting Period:** ${escMdInline(periodStr)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMdInline(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMdInline(engagement.reviewer)}`);
  lines.push(
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.shipDebtScore}/100 (${m.shipDebtGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive Fleet Collateral, TCE & Poseidon Principles Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| Fleet Market Value / Ship Mortgage Debt / Fleet LTV / ACR (VMC) | ${formatShipMoney(m.fleetMarketValue, m.currency)} / ${formatShipMoney(m.totalShipDebt, m.currency)} / ${fp(m.fleetLtvPct)} / ${fp(m.assetCoverRatioPct)} |`,
    `| Fleet TCE Rate / Daily Cash Breakeven / Charter Coverage / Fleet DSCR | ${fr(m.tceDailyRate)} / ${fr(m.dailyCashBreakeven)} / ${fp(m.charterCoveragePct)} / ${fx(m.fleetDscrX)} |`,
    `| Unrestricted Liquidity / Liquidity per Vessel / Fleet Scrap Value / Avg Age | ${formatShipMoney(m.unrestrictedLiquidity, m.currency)} / ${formatShipMoney(m.liquidityPerVessel, m.currency)} / ${formatShipMoney(m.fleetScrapValue, m.currency)} / ${m.fleetAvgAgeYears !== undefined ? `${m.fleetAvgAgeYears.toFixed(1)} yrs` : "—"} |`,
    `| Actual AER / IMO Trajectory AER / Poseidon Delta / Fleet Utilization | ${m.actualAer !== undefined ? m.actualAer.toFixed(2) : "—"} / ${m.imoTrajectoryAer !== undefined ? m.imoTrajectoryAer.toFixed(2) : "—"} / ${fp(m.poseidonDeltaPct)} / ${fp(m.fleetUtilizationPct)} |`,
    "",
  );
  if (report.vessels.length > 0) {
    lines.push(
      "## Mortgaged Vessel Collateral Schedule",
      "",
      "| Vessel | Type | Age (yrs) | LDT | Market Value | Allocated Debt | LTV | ACR (VMC) | TCE/day |",
      "|---|---|---:|---:|---:|---:|---:|---:|---:|",
    );
    for (const v of report.vessels) {
      lines.push(
        `| ${escMdInline(v.vesselName)} | ${escMdInline(v.vesselType ?? "—")} | ${v.ageYears !== undefined ? v.ageYears.toFixed(1) : "—"} | ${v.ldt !== undefined ? v.ldt.toFixed(0) : "—"} | ${formatShipMoney(v.marketValue, m.currency)} | ${formatShipMoney(v.allocatedDebt, m.currency)} | ${fp(v.vesselLtvPct)} | ${fp(v.vesselAcrPct)} | ${fr(v.tceDailyRate)} |`,
      );
    }
    lines.push("");
  }
  lines.push(
    "## Deterministic Maritime Fleet Financing Proofs",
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
