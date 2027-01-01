/**
 * Crossfoot Institutional AI Data-Center & NeoCloud GPU-Backed SPV Debt Financing Engine
 * (LANDMARK v16.7.0 — Enterprise Super-Engine #45 · HISTORIC 1,800 CANONICAL FUNCTIONS!!)
 *
 * Deterministic, zero-LLM audit of H100 / B200 / GB200 GPU-Backed SPV Credit Facilities & NeoCloud Models:
 *   1. GPU Hardware Collateral, Advance Rate LTV & Residual Value (`GPU_COLLATERAL_LTV`):
 *      - Total GPU Hardware Cost Proof (Total GPU Count × Cost per GPU == Total Hardware Cost)
 *      - GPU SPV Advance Rate / LTV Proof & Gate (GPU SPV Debt / Total Hardware Cost <= 75.0% PASS, WATCH 75..85%, non-overridable FAIL > 85.0%)
 *      - Terminal Residual Value Proof (Total Hardware Cost × Residual Value % == Terminal Residual Value)
 *      - GPU Useful Life Realism Gate (<= 5.0 yrs PASS, WATCH 5.0..6.0 yrs, non-overridable FAIL > 6.0 yrs)
 *      - Residual Value Conservatism Gate (<= 25.0% PASS, WATCH 25..35%, non-overridable FAIL > 35.0%)
 *   2. Compute Revenue, Take-or-Pay Utilization, Power-MW & PUE Economics (`GPU_COMPUTE_ECONOMICS`):
 *      - Annual Compute Revenue Proof (Total GPU Count × 8,760 × Utilization % × Effective $/GPU-Hr == Annual Compute Revenue)
 *      - Cluster Utilization Gate (>= 85.0% PASS, WATCH 70..85%, non-overridable FAIL < 70.0%)
 *      - Take-or-Pay Contract Coverage Gate (>= 80.0% PASS, WATCH 60..80%, non-overridable FAIL < 60.0%)
 *      - Data-Center PUE Gate (Physics >= 1.00, <= 1.35 PASS, WATCH 1.35..1.55, non-overridable FAIL > 1.55)
 *      - Annual Power Cost Proof (IT Power MW × PUE × 8,760 × Power Rate $/MWh == Annual Power Cost)
 *      - Cluster EBITDA Bridge (Annual Compute Revenue − Annual Power Cost − Annual Colocation/Ops Expense == Annual Cluster EBITDA)
 *   3. SPV Credit Coverage, Maturity vs Take-or-Pay Contract Term & Offtaker Concentration (`GPU_SPV_CREDIT`):
 *      - GPU SPV DSCR Proof & Gate (Annual Cluster EBITDA / Annual SPV Debt Service >= 1.35x PASS, WATCH 1.10..1.35x, non-overridable FAIL < 1.10x)
 *      - Debt Maturity vs Take-or-Pay Contract Term Gate (Debt Tenor <= Contract Term PASS, WATCH <= +1.0 yr, non-overridable FAIL > +1.0 yr)
 *      - Single Offtaker / Hyperscaler Concentration Gate (<= 50.0% PASS, WATCH 50..75%, non-overridable FAIL > 75.0%)
 *   4. Multi-Cluster GPU Fleet Collateral Schedule (`GPU_CLUSTER_SCHEDULE`):
 *      - Per-cluster negative/range guards, duplicate cluster guard, per-cluster LTV & compute revenue proofs, footings & headline reconciliations
 *   5. Fail-Closed Formula Integrity Gate (`GPU_EVAL_ERROR`) on active contributing sheets.
 */

import { CROSSFOOT_VERSION, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export type GpuSpvCheckKind =
  | "GPU_COLLATERAL_LTV"
  | "GPU_COMPUTE_ECONOMICS"
  | "GPU_SPV_CREDIT"
  | "GPU_CLUSTER_SCHEDULE"
  | "GPU_EVAL_ERROR";

export type GpuSpvCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface GpuSpvCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind: "xlsx" | "pdf";
}

export interface GpuSpvAuditCheck {
  id: string;
  kind: GpuSpvCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "X" | "YRS" | "COUNT" | "MW" | "RATE_HR" | "RATE_MWH";
  currency: string;
  status: GpuSpvCheckStatus;
  severity: "GREEN" | "AMBER" | "RED";
  detail: string;
  refs: GpuSpvCellRef[];
}

export interface GpuClusterRow {
  clusterName: string;
  row: number;
  tableIdx: number;
  gpuModel?: string;
  gpuCount?: number;
  itPowerMw?: number;
  hardwareCost?: number;
  allocatedDebt?: number;
  clusterLtvPct?: number;
  ratePerGpuHr?: number;
  utilizationPct?: number;
  annualRevenue?: number;
  refs: {
    hardwareCost?: GpuSpvCellRef;
    allocatedDebt?: GpuSpvCellRef;
    annualRevenue?: GpuSpvCellRef;
  };
}

export interface GpuSpvMetrics {
  currency: string;
  totalGpuCount?: number;
  costPerGpu?: number;
  totalHardwareCost?: number;
  gpuSpvDebt?: number;
  gpuLtvPct?: number;
  usefulLifeYears?: number;
  residualValuePct?: number;
  terminalResidualValue?: number;
  effectiveRatePerGpuHr?: number;
  clusterUtilizationPct?: number;
  takeOrPayCoveragePct?: number;
  annualComputeRevenue?: number;
  totalItPowerMw?: number;
  pueRatio?: number;
  powerRatePerMwh?: number;
  annualPowerCost?: number;
  annualColoOpsCost?: number;
  annualClusterEbitda?: number;
  annualSpvDebtService?: number;
  gpuSpvDscrX?: number;
  debtTenorYears?: number;
  contractTermYears?: number;
  singleOfftakerPct?: number;
  clusterCount: number;
  scheduleTotalGpuCount?: number;
  scheduleTotalPowerMw?: number;
  scheduleTotalHardwareCost?: number;
  scheduleTotalDebt?: number;
  scheduleTotalRevenue?: number;
  gpuSpvScore: number;
  gpuSpvGrade: "A+" | "A" | "B" | "C" | "D" | "F";
}

export interface GpuSpvAuditOptions {
  currency?: string;
  materiality?: number;
  maxGpuLtvPct?: number; // default 75.0% (non-overridable FAIL > 85.0%)
  maxUsefulLifeYears?: number; // default 5.0 yrs (non-overridable FAIL > 6.0 yrs)
  maxResidualPct?: number; // default 25.0% (non-overridable FAIL > 35.0%)
  minUtilizationPct?: number; // default 85.0% (non-overridable FAIL < 70.0%)
  minTakeOrPayPct?: number; // default 80.0% (non-overridable FAIL < 60.0%)
  maxPue?: number; // default 1.35 (non-overridable FAIL > 1.55 or < 1.00)
  minDscrX?: number; // default 1.35x (non-overridable FAIL < 1.10x)
  maxOfftakerPct?: number; // default 50.0% (non-overridable FAIL > 75.0%)
}

export interface GpuSpvAuditReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf" | "combined";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: GpuSpvMetrics;
  checks: GpuSpvAuditCheck[];
  clusters: GpuClusterRow[];
  warnings: string[];
}

export interface GpuSpvAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  sourceName?: string;
  options?: GpuSpvAuditOptions;
}

type FieldKey =
  | "totalGpuCount"
  | "costPerGpu"
  | "totalHardwareCost"
  | "gpuSpvDebt"
  | "gpuLtvPct"
  | "usefulLifeYears"
  | "residualValuePct"
  | "terminalResidualValue"
  | "effectiveRatePerGpuHr"
  | "clusterUtilizationPct"
  | "takeOrPayCoveragePct"
  | "annualComputeRevenue"
  | "totalItPowerMw"
  | "pueRatio"
  | "powerRatePerMwh"
  | "annualPowerCost"
  | "annualColoOpsCost"
  | "annualClusterEbitda"
  | "annualSpvDebtService"
  | "gpuSpvDscrX"
  | "debtTenorYears"
  | "contractTermYears"
  | "singleOfftakerPct";

interface ExtractedField {
  value: number;
  ref: GpuSpvCellRef;
  score: number;
}

const PCT_FIELDS = new Set<FieldKey>([
  "gpuLtvPct",
  "residualValuePct",
  "clusterUtilizationPct",
  "takeOrPayCoveragePct",
  "singleOfftakerPct",
]);

const MULT_FIELDS = new Set<FieldKey>(["pueRatio", "gpuSpvDscrX"]);
const DURATION_FIELDS = new Set<FieldKey>(["usefulLifeYears", "debtTenorYears", "contractTermYears"]);
const UNIT_RATE_FIELDS = new Set<FieldKey>(["costPerGpu", "effectiveRatePerGpuHr", "powerRatePerMwh"]);
const QTY_FIELDS = new Set<FieldKey>(["totalGpuCount", "totalItPowerMw"]);

const DISTINCTIVE_GPU_ANCHORS = new Set<FieldKey>([
  "totalGpuCount",
  "costPerGpu",
  "totalHardwareCost",
  "gpuSpvDebt",
  "gpuLtvPct",
  "effectiveRatePerGpuHr",
  "annualComputeRevenue",
  "takeOrPayCoveragePct",
  "gpuSpvDscrX",
  "pueRatio",
  "totalItPowerMw",
  "usefulLifeYears",
]);

const GPU_SPV_SPECIFIC_ANCHORS = new Set<FieldKey>([
  "totalGpuCount",
  "costPerGpu",
  "totalHardwareCost",
  "gpuSpvDebt",
  "gpuLtvPct",
  "effectiveRatePerGpuHr",
  "annualComputeRevenue",
  "gpuSpvDscrX",
]);

const CORE_GPU_ANCHORS = new Set<FieldKey>([
  ...DISTINCTIVE_GPU_ANCHORS,
  "residualValuePct",
  "terminalResidualValue",
  "clusterUtilizationPct",
  "powerRatePerMwh",
  "annualPowerCost",
  "annualColoOpsCost",
  "annualClusterEbitda",
  "annualSpvDebtService",
  "debtTenorYears",
  "contractTermYears",
  "singleOfftakerPct",
]);

const EXPLICIT_GPU_SHEET_RE =
  /(?:^|[_\s\-/])(?:gpu[\s_-]*(?:spv|debt|cloud|cluster|fleet|loan|financing|collateral|summary)|neocloud|ai[\s_-]*compute|h100|b200|gb200|compute[\s_-]*spv)(?:$|[_\s\-/])/i;

const NON_GPU_EXCLUSION_RE =
  /(?:^|[\s_\-/(\[])(?:saas|arr|tax[\s_-]*equity|partnership[\s_-]*flip|hlbv|pharma|biotech|rnpv|patent[\s_-]*cliff|shipping|maritime|vessel|cre[\s_-]*debt|construction[\s_-]*loan|eu[\s_-]*ets|cbam|sbti|eetc|aircraft[\s_-]*abs|railcar|ppp[\s_-]*concession|sub[\s_-]*line|trade[\s_-]*finance|factoring|basel|cet1|solvency|asc[\s_-]*715|clo[\s_-]*waterfall|income[\s_-]*statement|p&l|lbo)(?:$|[\s_\-/)\]])/i;

const CURRENCY_SYM_MAP: Record<string, string> = {
  $: "USD", "US$": "USD", USD: "USD", "€": "EUR", EUR: "EUR", "£": "GBP", GBP: "GBP", "¥": "JPY", JPY: "JPY",
  CHF: "CHF", "C$": "CAD", CAD: "CAD", "A$": "AUD", AUD: "AUD", "NZ$": "NZD", NZD: "NZD", "S$": "SGD", SGD: "SGD",
  "HK$": "HKD", HKD: "HKD", "₹": "INR", INR: "INR", "₩": "KRW", KRW: "KRW", CNY: "CNY", SEK: "SEK", NOK: "NOK",
  DKK: "DKK", ZAR: "ZAR", "R$": "BRL", BRL: "BRL", "MX$": "MXN", MXN: "MXN", "NT$": "TWD", TWD: "TWD", PLN: "PLN",
  AED: "AED", SAR: "SAR",
};

const FORMAT_CCY_PREFIX: Record<string, string> = {
  USD: "$", EUR: "€", GBP: "£", JPY: "¥", CAD: "C$", AUD: "A$", NZD: "NZ$", SGD: "S$", HKD: "HK$",
  INR: "₹", KRW: "₩", BRL: "R$", MXN: "MX$", TWD: "NT$",
};

const PER_UNIT_MONEY_RE = /\/\s*(?:gpu|gpu[\s-]*hr|gpu[\s-]*hour|hr|hour|mwh|kwh|kw|rack|node|server)\b|\bper\s+(?:gpu|gpu[\s-]*hr|gpu[\s-]*hour|hour|mwh|kw|rack|node)\b/i;
const NON_MONEY_QUANTITY_RE = /\b(?:gpus?|h100s?|b200s?|gb200s?|mwh|gwh|kwh|mw|gw|kw|racks?|nodes?|years?|yrs?|months?|mos?)\b/i;

function colIndexToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const rem = (c - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out || "A";
}

function normalizeLabel(raw: string): string {
  return raw
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function getCellText(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "string") return v.trim();
  if (typeof v === "number" && Number.isFinite(v)) return String(v);
  if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
  return "";
}

function cellHasError(cell: XlsxCellModel): string | null {
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "string" && /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|GETTING_DATA)$/i.test(v.trim())) {
    return v.trim().toUpperCase();
  }
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#EVAL_ERROR!";
  return null;
}

function isPercentFormat(numFmt?: string): boolean {
  if (!numFmt) return false;
  const cleaned = numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return cleaned.includes("%");
}

function detectCurrencyFromNumFmt(numFmt?: string): string | undefined {
  if (!numFmt) return undefined;
  const bracket = numFmt.match(/\[\$([^\-\]]+)/);
  if (bracket && bracket[1]) {
    const sym = bracket[1].trim();
    if (CURRENCY_SYM_MAP[sym]) return CURRENCY_SYM_MAP[sym];
    const up = sym.toUpperCase();
    if (CURRENCY_SYM_MAP[up]) return CURRENCY_SYM_MAP[up];
  }
  if (/£/.test(numFmt)) return "GBP";
  if (/€/.test(numFmt)) return "EUR";
  if (/¥/.test(numFmt)) return "JPY";
  if (/₹/.test(numFmt)) return "INR";
  if (/₩/.test(numFmt)) return "KRW";
  if (/(?:^|[^A-Za-z])\$(?:[^A-Za-z]|$)/.test(numFmt)) return "USD";
  return undefined;
}

function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  const iso = text.match(/\b(USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|SGD|HKD|INR|KRW|CNY|SEK|NOK|DKK|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\b/);
  if (iso && iso[1]) return iso[1];
  if (/\bUS\$/.test(text)) return "USD";
  if (/\bC\$/.test(text)) return "CAD";
  if (/\bA\$/.test(text)) return "AUD";
  if (/\bNZ\$/.test(text)) return "NZD";
  if (/\bS\$/.test(text)) return "SGD";
  if (/\bHK\$/.test(text)) return "HKD";
  if (/\bR\$/.test(text)) return "BRL";
  if (/\bMX\$/.test(text)) return "MXN";
  if (/\bNT\$/.test(text)) return "TWD";
  if (/€/.test(text)) return "EUR";
  if (/£/.test(text)) return "GBP";
  if (/¥/.test(text)) return "JPY";
  if (/₹/.test(text)) return "INR";
  if (/₩/.test(text)) return "KRW";
  if (/\$/.test(text)) return "USD";
  return undefined;
}

function detectMoneyScaleMultiplier(text: string, fallback = 1): number {
  if (!text) return fallback;
  if (PER_UNIT_MONEY_RE.test(text)) return 1;
  if (/\(\s*(?:(?:US\$|C\$|A\$|NZ\$|S\$|HK\$|R\$|MX\$|NT\$|[$€£¥₹₩]|USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|SGD|HKD|INR|KRW|CNY|SEK|NOK|DKK|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\s*)?(?:in\s+)?(?:billions?|bn|b)\s*\)/i.test(text)) return 1_000_000_000;
  if (/\b(?:in\s+)?billions?\b/i.test(text) || /[$€£¥₹₩]\s*bn?\b/i.test(text)) return 1_000_000_000;
  if (/\(\s*(?:(?:US\$|C\$|A\$|NZ\$|S\$|HK\$|R\$|MX\$|NT\$|[$€£¥₹₩]|USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|SGD|HKD|INR|KRW|CNY|SEK|NOK|DKK|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\s*)?(?:in\s+)?(?:millions?|mm|mn|m)\s*\)/i.test(text)) return 1_000_000;
  if (/\b(?:in\s+)?millions?\b/i.test(text) || /[$€£¥₹₩]\s*(?:mm|mn|m)\b/i.test(text)) return 1_000_000;
  if (/\(\s*(?:(?:US\$|C\$|A\$|NZ\$|S\$|HK\$|R\$|MX\$|NT\$|[$€£¥₹₩]|USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|SGD|HKD|INR|KRW|CNY|SEK|NOK|DKK|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\s*)?(?:in\s+)?(?:thousands?|000s|k)\s*\)/i.test(text)) return 1_000;
  if (/\b(?:in\s+)?thousands?\b/i.test(text) || /[$€£¥₹₩]\s*(?:000s|k)\b/i.test(text)) return 1_000;
  return fallback;
}

interface ParsedCellVal {
  value: number;
  isPercent: boolean;
  isBps: boolean;
  isMultiple: boolean;
  isYears: boolean;
  isMonths: boolean;
  hasExplicitScale: boolean;
  hasCurrencySymbol: boolean;
  isZeroDash: boolean;
}

function getParsedCellVal(cell: XlsxCellModel | undefined): ParsedCellVal | null {
  if (!cell) return null;
  if (cellHasError(cell)) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number") {
    if (!Number.isFinite(v)) return null;
    return {
      value: v,
      isPercent: Boolean(cell.isPercentFmt),
      isBps: Boolean(cell.isBpsFmt),
      isMultiple: false,
      isYears: false,
      isMonths: false,
      hasExplicitScale: Boolean(cell.inlineSuffixScaled),
      hasCurrencySymbol: false,
      isZeroDash: Boolean(cell.isZeroDash),
    };
  }
  if (typeof v === "string") {
    const t = v.trim();
    if (!t) return null;
    if (/^[-–—]$/.test(t)) {
      return {
        value: 0,
        isPercent: false,
        isBps: false,
        isMultiple: false,
        isYears: false,
        isMonths: false,
        hasExplicitScale: false,
        hasCurrencySymbol: false,
        isZeroDash: true,
      };
    }
    const isBps = /\bbps\s*$/i.test(t);
    const isMultiple = /\d\s*x\s*$/i.test(t);
    const isYears = /\b(?:yrs?|years?)\s*$/i.test(t);
    const isMonths = /\b(?:mos?|months?)\s*$/i.test(t);
    const hasCurrencySymbol = Boolean(detectCurrencyFromText(t));
    const cleaned = t
      .replace(/\s*(?:bps|x|yrs?|years?|mos?|months?|gpus?|mw|mwh|\/gpu[\s-]*hr|\/gpu[\s-]*hour|\/hr|\/mwh|\/gpu)\s*$/i, "")
      .replace(/^(?:USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|SGD|HKD|INR|KRW|CNY|SEK|NOK|DKK|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\s+/i, "")
      .trim();
    const p = parseFinancialNumber(cleaned);
    if (!p) return null;
    const num = Number(p.valueMicro) / 1_000_000;
    if (!Number.isFinite(num)) return null;
    return {
      value: num,
      isPercent: p.isPercent,
      isBps,
      isMultiple,
      isYears,
      isMonths,
      hasExplicitScale: p.scaleMultiplier > 1n,
      hasCurrencySymbol,
      isZeroDash: p.isZeroDash,
    };
  }
  return null;
}

export function formatGpuMoney(val: number | undefined, currency = "USD"): string {
  if (val === undefined || !Number.isFinite(val)) return "—";
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  const pfx = FORMAT_CCY_PREFIX[currency] ?? `${currency} `;
  if (abs >= 1_000_000_000) return `${sign}${pfx}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${pfx}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${pfx}${(abs / 1_000).toFixed(1)}K`;
  return `${sign}${pfx}${abs.toFixed(0)}`;
}

interface FieldRule {
  key: FieldKey;
  score: number;
  re: RegExp;
  anti?: RegExp;
}

const FIELD_RULES: FieldRule[] = [
  // 1. GPU Collateral, Hardware Cost, Advance Rate LTV & Residual Value
  {
    key: "totalGpuCount",
    score: 16,
    re: /\b(?:total\s+(?:deployed\s+|mortgaged\s+|financed\s+|h100|h200|b200|gb200)?\s*gpus?\s*(?:count|units?|chips?)?|number\s+of\s+(?:financed\s+)?gpus?)\b/i,
    anti: /%|\b(?:cost|price|rate|hr|hour|debt|ltv|residual|pct|percent|spv|cluster\s+revenue|ebitda)\b/i,
  },
  {
    key: "costPerGpu",
    score: 17,
    re: /\b(?:all[\s-]*in\s+|server\s+)?(?:cost|capex|price)\s*(?:per\s+gpu|\/\s*gpu)\b|\bunit\s+gpu\s+(?:cost|capex)\b/i,
    anti: /%|\b(?:hr|hour|total\s+hardware|pct|percent)\b/i,
  },
  {
    key: "totalHardwareCost",
    score: 15,
    re: /\b(?:total\s+gpu\s+(?:hardware\s+|cluster\s+)?(?:cost|capex|collateral\s+value)|gpu\s+hardware\s+(?:cost|collateral\s+basis))\b/i,
    anti: /%|\b(?:per\s+gpu|\/gpu|debt|ltv|residual|pct|percent)\b/i,
  },
  {
    key: "gpuSpvDebt",
    score: 16,
    re: /\b(?:gpu[\s-]*backed\s+spv\s+debt|gpu\s+spv\s+(?:senior\s+)?(?:debt|loan|facility)|total\s+gpu\s+(?:spv\s+)?debt|spv\s+term\s+loan)\b/i,
    anti: /%|\b(?:service|dscr|ltv|tenor|maturity|rate|spread|pct|percent)\b/i,
  },
  {
    key: "gpuLtvPct",
    score: 16,
    re: /\b(?:gpu\s+(?:spv\s+)?(?:advance\s+rate|ltv)|hardware\s+ltv|collateral\s+advance\s+rate)(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:max|maximum|cap|ceiling|covenant)\b/i,
  },
  {
    key: "usefulLifeYears",
    score: 15,
    re: /\b(?:gpu\s+(?:depreciation\s+|accounting\s+)?useful\s+life|assumed\s+gpu\s+life|depreciable\s+gpu\s+life)\b/i,
    anti: /%|\b(?:max|maximum|cap|ceiling|pct|percent)\b/i,
  },
  {
    key: "residualValuePct",
    score: 16,
    re: /\b(?:terminal\s+|assumed\s+|gpu\s+)?residual\s+value\s*(?:\(\s*(?:%|pct|percent(?:age)?)(?:\s+of\s+[^)]+)?\s*\)|%|pct\b|percentage\b|of\s+(?:(?:gpu|hardware|total)\s+)?cost\b)/i,
    anti: /\b(?:max|maximum|cap|ceiling|covenant)\b/i,
  },
  {
    key: "terminalResidualValue",
    score: 15,
    re: /\b(?:terminal|assumed|gpu)\s+residual\s+value\b/i,
    anti: /%|\b(?:pct|percent|ratio|max|cap)\b/i,
  },

  // 2. Compute Revenue, Take-or-Pay Utilization, Power-MW & PUE Economics
  {
    key: "effectiveRatePerGpuHr",
    score: 17,
    re: /\b(?:effective\s+|contracted\s+|blended\s+)?(?:compute\s+|gpu\s+)?(?:rate|price|rental)\s*(?:\(\s*[^)]*\/\s*gpu[\s-]*h(?:r|our)\s*\)|per\s+gpu[\s-]*h(?:r|our)\b|\/\s*gpu[\s-]*h(?:r|our)\b)|(?:\$|€|£|USD|EUR|GBP)\s*\/\s*gpu[\s-]*h(?:r|our)\b/i,
    anti: /%|\b(?:cost\s+per\s+gpu|pct|percent)\b/i,
  },
  {
    key: "clusterUtilizationPct",
    score: 15,
    re: /\b(?:gpu\s+|compute\s+|cluster\s+)?utilization(?:\s+rate)?(?:\s*\(%\)|\s*%)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|floor|covenant)\b/i,
  },
  {
    key: "takeOrPayCoveragePct",
    score: 16,
    re: /\b(?:take[\s-]*or[\s-]*pay\s+(?:contracted\s+)?(?:coverage|revenue\s+share|backing)|contracted\s+take[\s-]*or[\s-]*pay(?:\s+%)?)\b/i,
    anti: /\b(?:min|minimum|floor|covenant|term|tenor|years?)\b/i,
  },
  {
    key: "annualComputeRevenue",
    score: 15,
    re: /\b(?:annual(?:ized)?\s+(?:gpu\s+)?compute\s+revenue|total\s+gpu\s+cloud\s+revenue|annual\s+cluster\s+revenue)\b/i,
    anti: /%|\b(?:ebitda|margin|pct|percent|offtaker|concentration)\b/i,
  },
  {
    key: "totalItPowerMw",
    score: 15,
    re: /\b(?:total\s+(?:critical\s+)?it\s+(?:power|load)|cluster\s+it\s+power|critical\s+power\s+load)\b/i,
    anti: /%|\b(?:cost|rate|pue|mwh|pct|percent)\b/i,
  },
  {
    key: "pueRatio",
    score: 16,
    re: /\b(?:data[\s-]*center\s+|facility\s+|design\s+)?pue(?:\s+ratio)?\b|\bpower\s+usage\s+effectiveness\b/i,
    anti: /%|\b(?:max|maximum|cap|ceiling|covenant|pct|percent)\b/i,
  },
  {
    key: "powerRatePerMwh",
    score: 17,
    re: /\b(?:annual\s+)?(?:power|electricity|energy)\s+(?:rate|cost|price|tariff)\s*(?:\(\s*[^)]*\/\s*mwh\s*\)|per\s+mwh\b|\/\s*mwh\b)/i,
    anti: /%|\b(?:pct|percent)\b/i,
  },
  {
    key: "annualPowerCost",
    score: 15,
    re: /\b(?:annual\s+(?:facility\s+)?power\s+(?:cost|expense)|total\s+annual\s+electricity\s+cost)\b/i,
    anti: /%|\b(?:rate|per\s+mwh|\/mwh|pct|percent)\b/i,
  },
  {
    key: "annualColoOpsCost",
    score: 15,
    re: /\b(?:annual\s+(?:colocation|colo)\s*(?:&|and|\/)?\s*(?:ops|opex|operating)\s*(?:cost|expense)|colocation\s+and\s+operations\s+expense)\b/i,
    anti: /%|\b(?:pct|percent)\b/i,
  },
  {
    key: "annualClusterEbitda",
    score: 15,
    re: /\b(?:annual\s+(?:gpu\s+)?(?:cluster|spv|compute)\s+(?:adjusted\s+)?ebitda|spv\s+cfads)\b/i,
    anti: /%|\b(?:margin|dscr|pct|percent)\b/i,
  },

  // 3. SPV Credit Coverage, Debt Tenor vs Contract Term & Concentration
  {
    key: "annualSpvDebtService",
    score: 16,
    re: /\b(?:annual\s+(?:gpu\s+)?spv\s+debt\s+service|gpu\s+facility\s+debt\s+service|total\s+spv\s+debt\s+service)\b/i,
    anti: /%|\b(?:dscr|coverage|ratio|pct|percent)\b/i,
  },
  {
    key: "gpuSpvDscrX",
    score: 16,
    re: /\b(?:gpu\s+spv\s+dscr|spv\s+dscr|compute\s+facility\s+dscr)(?:\s*\(x\)|\s*x)?(?=$|[\s:,;/–-])/i,
    anti: /\b(?:min|minimum|covenant|floor)\b/i,
  },
  {
    key: "debtTenorYears",
    score: 15,
    re: /\b(?:spv\s+)?debt\s+(?:facility\s+)?(?:tenor|maturity|term)\b|\bloan\s+amortization\s+tenor\b/i,
    anti: /%|\b(?:contract|take[\s-]*or[\s-]*pay|offtake|useful|pct|percent)\b/i,
  },
  {
    key: "contractTermYears",
    score: 16,
    re: /\b(?:take[\s-]*or[\s-]*pay\s+|weighted\s+average\s+|hyperscaler\s+)?(?:compute\s+)?contract\s+(?:term|tenor|remaining\s+term)\b/i,
    anti: /%|\b(?:debt|loan|coverage|pct|percent)\b/i,
  },
  {
    key: "singleOfftakerPct",
    score: 16,
    re: /\b(?:largest|top|single|max)\s+(?:customer|offtaker|hyperscaler)\s+(?:revenue\s+)?(?:concentration|share)\b/i,
    anti: /\b(?:limit|cap|ceiling|covenant)\b/i,
  },
];

function matchFieldKey(rawLabel: string): { key: FieldKey; score: number } | null {
  const lbl = normalizeLabel(rawLabel);
  if (!lbl) return null;
  const isPerUnit = PER_UNIT_MONEY_RE.test(lbl);
  let best: { key: FieldKey; score: number } | null = null;
  for (const r of FIELD_RULES) {
    if (isPerUnit && !UNIT_RATE_FIELDS.has(r.key) && !PCT_FIELDS.has(r.key) && !MULT_FIELDS.has(r.key) && !DURATION_FIELDS.has(r.key)) continue;
    if (r.anti && r.anti.test(lbl)) continue;
    if (r.re.test(lbl)) {
      if (!best || r.score > best.score) best = { key: r.key, score: r.score };
    }
  }
  return best;
}

const CLUSTER_SUBTOTAL_SKIP_RE =
  /(?:\bsub[\s-]*totals?\b|^(?:h100|h200|b200|gb200|us[\s-]*east|us[\s-]*west|eu|apac)\b.*\btotals?\b|^total\s+(?:h100|h200|b200|gb200|training|inference)\b)/i;
const CLUSTER_TOTAL_STOP_RE =
  /^(?:grand\s+total|consolidated\s+total|portfolio\s+total|fleet\s+total|totals?|total\s*[:\-–—]\s*all\s+(?:clusters?|sites?|gpus?)|total\s+(?:gpu\s+)?(?:fleet|clusters?|sites?|portfolio|spv|collateral)|all\s+(?:clusters?|sites?))(?:\s*[:\-–—]|\s*\(.*\))?$/i;

interface ClusterFooting {
  sheet: string;
  tableIdx: number;
  start: number;
  end: number;
  gpuCount?: ExtractedField;
  powerMw?: ExtractedField;
  hwCost?: ExtractedField;
  debt?: ExtractedField;
  rev?: ExtractedField;
}

function parseSheetFieldsAndClusters(
  sheet: XlsxSheetModel,
  fields: Map<FieldKey, ExtractedField>,
  clusters: GpuClusterRow[],
  footings: ClusterFooting[],
  tableCounter: { next: number },
): void {
  let maxRow = 0;
  let maxCol = 0;
  const rowNonEmptyCounts = new Map<number, number>();
  const rowHasNumericCol2Plus = new Set<number>();
  const rowHasNonYearNumericCol2Plus = new Set<number>();
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    if (getCellText(cell)) rowNonEmptyCounts.set(cell.row, (rowNonEmptyCounts.get(cell.row) ?? 0) + 1);
    if (cell.col >= 2) {
      const pv = getParsedCellVal(cell);
      if (pv) {
        rowHasNumericCol2Plus.add(cell.row);
        const isStandaloneYear =
          !pv.hasCurrencySymbol &&
          !pv.hasExplicitScale &&
          !pv.isPercent &&
          !pv.isBps &&
          !pv.isMultiple &&
          Number.isInteger(pv.value) &&
          pv.value >= 1900 &&
          pv.value <= 2100;
        if (!isStandaloneYear) rowHasNonYearNumericCol2Plus.add(cell.row);
      }
    }
  }
  if (maxRow === 0 || maxCol === 0) return;

  const occupiedCells = new Set<string>();
  const markRangeOccupied = (rowIdx: number, startCol: number, endCol: number) => {
    for (let cc = startCol; cc <= endCol; cc++) occupiedCells.add(`${rowIdx},${cc}`);
  };

  const parseClusterHeaderBlocks = (rowIdx: number) => {
    type Cand = {
      startCol: number;
      endCol: number;
      cluster?: number;
      model?: number;
      gpuCount?: number;
      powerMw?: number;
      hwCost?: number;
      debt?: number;
      ltv?: number;
      rateHr?: number;
      util?: number;
      rev?: number;
    };
    const blocks: Cand[] = [];
    let cur: Cand = { startCol: 1, endCol: 1 };
    const flush = () => {
      const hasGpuCol = cur.gpuCount !== undefined || cur.model !== undefined || cur.rateHr !== undefined;
      if (cur.cluster !== undefined && hasGpuCol && (cur.hwCost !== undefined || cur.gpuCount !== undefined || cur.debt !== undefined)) {
        blocks.push(cur);
      }
    };
    for (let c = 1; c <= maxCol; c++) {
      const txt = getCellText(sheet.cells.get(`${colIndexToLetter(c)}${rowIdx}`));
      if (!txt) {
        if (cur.cluster !== undefined || cur.hwCost !== undefined || cur.gpuCount !== undefined) {
          flush();
          cur = { startCol: c + 1, endCol: c + 1 };
        }
        continue;
      }
      const h = normalizeLabel(txt);
      if (!h) continue;
      const isClusterHdr = /\b(?:cluster(?:\s+name)?|data[\s-]*center|site(?:\s+name)?|pod|spv\s+tranche|facility)\b/i.test(h) && !/\b(?:gpu\s+count|mw|cost|debt|ltv|rate|util|revenue)\b/i.test(h);
      if (isClusterHdr && cur.cluster !== undefined) {
        flush();
        cur = { startCol: c, endCol: c };
      }
      if (cur.cluster === undefined && cur.hwCost === undefined && cur.gpuCount === undefined) cur.startCol = c;
      cur.endCol = c;
      if (cur.cluster === undefined && isClusterHdr) cur.cluster = c;
      else if (cur.model === undefined && /\b(?:gpu\s+model|sku|silicon|architecture|chip)\b/i.test(h)) cur.model = c;
      else if (cur.gpuCount === undefined && /\b(?:gpu\s+count|gpus?|units?)\b/i.test(h) && !/\$|hr|hour|cost|debt|ltv|model|sku/i.test(h)) cur.gpuCount = c;
      else if (cur.powerMw === undefined && /\b(?:it\s+power|power|mw)\b/i.test(h) && !/mwh|cost|rate|pue/i.test(h)) cur.powerMw = c;
      else if (cur.hwCost === undefined && /\b(?:hardware\s+cost|gpu\s+cost|capex|collateral)\b/i.test(h) && !/%|\bpct\b|\/gpu/i.test(h)) cur.hwCost = c;
      else if (cur.debt === undefined && /\b(?:allocated\s+debt|spv\s+debt|debt)\b/i.test(h) && !/%|\bpct\b|service|dscr/i.test(h)) cur.debt = c;
      else if (cur.ltv === undefined && /\b(?:ltv|advance\s+rate)\b/i.test(h)) cur.ltv = c;
      else if (cur.rateHr === undefined && /(?:\$\s*\/\s*gpu[\s-]*hr|gpu[\s-]*hr|gpu[\s-]*hour|hourly\s+rate)/i.test(h)) cur.rateHr = c;
      else if (cur.util === undefined && /\butil(?:ization)?\b/i.test(h)) cur.util = c;
      else if (cur.rev === undefined && /\b(?:annual\s+rev(?:enue)?|compute\s+rev(?:enue)?|revenue)\b/i.test(h) && !/%|\bpct\b/i.test(h)) cur.rev = c;
    }
    flush();
    return blocks;
  };

  let firstSchedRow = Infinity;
  for (let r = 1; r <= maxRow; r++) {
    if (parseClusterHeaderBlocks(r).length > 0) {
      firstSchedRow = r;
      break;
    }
  }

  let moneyBannerScale = 1;
  for (const cell of sheet.cells.values()) {
    if (cell.row <= 6 && cell.row < firstSchedRow) {
      const cnt = rowNonEmptyCounts.get(cell.row) ?? 0;
      const allowRow1Year = cell.row === 1 && cnt <= 2 && !rowHasNonYearNumericCol2Plus.has(cell.row);
      if (rowHasNumericCol2Plus.has(cell.row) && !allowRow1Year) continue;
      if (cnt >= 3 && cell.row > 1) continue;
      const txt = getCellText(cell);
      if (txt) {
        const hasExplicitMoneyBanner =
          /\(\s*(?:(?:US\$|C\$|A\$|NZ\$|S\$|HK\$|R\$|MX\$|NT\$|[$€£¥₹₩]|USD|EUR|GBP|JPY|CHF|CAD|AUD|NZD|SGD|HKD|INR|KRW|CNY|SEK|NOK|DKK|ZAR|BRL|MXN|TWD|PLN|AED|SAR)\s*)?(?:in\s+)?(?:billions?|bn|b|millions?|mm|mn|m|thousands?|000s|k)\s*\)/i.test(txt) ||
          /\b(?:USD|EUR|GBP|CAD|AUD|[$€£¥])\s+in\s+(?:millions?|thousands?|billions?)\b/i.test(txt);
        if (hasExplicitMoneyBanner || !NON_MONEY_QUANTITY_RE.test(txt)) {
          const ms = Math.max(Number(detectScaleBanner(txt)) || 1, detectMoneyScaleMultiplier(txt, 1));
          if (ms > moneyBannerScale) moneyBannerScale = ms;
        }
      }
    }
  }

  let rScan = 1;
  while (rScan <= maxRow) {
    const blocks = parseClusterHeaderBlocks(rScan);
    if (blocks.length > 0) {
      let maxEndRow = rScan;
      for (const cand of blocks) {
        markRangeOccupied(rScan, cand.startCol, cand.endCol);
        const hdrScale = (col?: number): number => {
          if (col === undefined) return moneyBannerScale;
          const t = getCellText(sheet.cells.get(`${colIndexToLetter(col)}${rScan}`));
          return detectMoneyScaleMultiplier(t, moneyBannerScale);
        };
        const hdrHasPct = (col?: number): boolean => {
          if (col === undefined) return false;
          return /%|\bpct\b|\bpercent/i.test(getCellText(sheet.cells.get(`${colIndexToLetter(col)}${rScan}`)));
        };
        const sHw = hdrScale(cand.hwCost);
        const sDebt = hdrScale(cand.debt);
        const sRev = hdrScale(cand.rev);
        const ltvHdrPct = hdrHasPct(cand.ltv);
        const utilHdrPct = hdrHasPct(cand.util);

        const startIdx = clusters.length;
        const curTableIdx = tableCounter.next;
        let totGpus: ExtractedField | undefined;
        let totMw: ExtractedField | undefined;
        let totHw: ExtractedField | undefined;
        let totDebt: ExtractedField | undefined;
        let totRev: ExtractedField | undefined;

        let rr = rScan + 1;
        for (; rr <= maxRow; rr++) {
          const nameTxt = normalizeLabel(getCellText(sheet.cells.get(`${colIndexToLetter(cand.cluster!)}${rr}`)));
          if (!nameTxt) {
            let anyVal = false;
            for (let cc = cand.startCol; cc <= cand.endCol; cc++) {
              if (getCellText(sheet.cells.get(`${colIndexToLetter(cc)}${rr}`))) { anyVal = true; break; }
            }
            if (!anyVal) break;
            continue;
          }
          if (parseClusterHeaderBlocks(rr).length > 0) { rr--; break; }
          if (CLUSTER_SUBTOTAL_SKIP_RE.test(nameTxt)) { markRangeOccupied(rr, cand.startCol, cand.endCol); continue; }

          const readMoney = (col?: number, scale = 1): { v?: number; ref?: GpuSpvCellRef } => {
            if (col === undefined) return {};
            const addr = `${colIndexToLetter(col)}${rr}`;
            const cell = sheet.cells.get(addr);
            const p = getParsedCellVal(cell);
            if (!p || p.isPercent || p.isBps || p.isMultiple || isPercentFormat(cell?.numFmt) || cell?.isPercentFmt) return {};
            const v = p.isZeroDash ? 0 : p.value * (p.hasExplicitScale ? 1 : scale);
            return { v, ref: { sheet: sheet.name, address: addr, label: nameTxt, sourceKind: "xlsx" } };
          };
          const readPct = (col?: number, hdrPct = false): number | undefined => {
            if (col === undefined) return undefined;
            const cell = sheet.cells.get(`${colIndexToLetter(col)}${rr}`);
            const p = getParsedCellVal(cell);
            if (!p || p.isMultiple) return undefined;
            const nf = cell?.numFmt ?? "";
            const isPctFmt = isPercentFormat(nf) || Boolean(cell?.isPercentFmt);
            if (!p.isPercent && !p.isBps && !isPctFmt && (p.hasCurrencySymbol || p.hasExplicitScale || Boolean(detectCurrencyFromNumFmt(nf)))) return undefined;
            if (p.isZeroDash) return 0;
            if (p.isBps) return p.value / 100;
            if (isPctFmt) return p.value * 100;
            if (p.isPercent) return p.value;
            if (!hdrPct && p.value !== 0 && Math.abs(p.value) <= 1.0) return p.value * 100;
            return p.value;
          };
          const readUnitRate = (col?: number): number | undefined => {
            if (col === undefined) return undefined;
            const cell = sheet.cells.get(`${colIndexToLetter(col)}${rr}`);
            const p = getParsedCellVal(cell);
            if (!p || p.isPercent || p.isBps || p.isMultiple || p.hasExplicitScale || isPercentFormat(cell?.numFmt) || cell?.isPercentFmt) return undefined;
            return p.isZeroDash ? 0 : p.value;
          };
          const readPlainQty = (col?: number): { v?: number; ref?: GpuSpvCellRef } => {
            if (col === undefined) return {};
            const addr = `${colIndexToLetter(col)}${rr}`;
            const cell = sheet.cells.get(addr);
            const p = getParsedCellVal(cell);
            if (!p || p.isPercent || p.isBps || p.isMultiple || p.hasCurrencySymbol || Boolean(detectCurrencyFromNumFmt(cell?.numFmt)) || isPercentFormat(cell?.numFmt) || cell?.isPercentFmt) return {};
            return { v: p.isZeroDash ? 0 : p.value, ref: { sheet: sheet.name, address: addr, label: nameTxt, sourceKind: "xlsx" } };
          };

          if (CLUSTER_TOTAL_STOP_RE.test(nameTxt)) {
            markRangeOccupied(rr, cand.startCol, cand.endCol);
            const qG = readPlainQty(cand.gpuCount);
            const qM = readPlainQty(cand.powerMw);
            const cH = readMoney(cand.hwCost, sHw);
            const cD = readMoney(cand.debt, sDebt);
            const cR = readMoney(cand.rev, sRev);
            if (qG.v !== undefined && qG.ref) totGpus = { value: qG.v, ref: qG.ref, score: 15 };
            if (qM.v !== undefined && qM.ref) totMw = { value: qM.v, ref: qM.ref, score: 15 };
            if (cH.v !== undefined && cH.ref) totHw = { value: cH.v, ref: cH.ref, score: 15 };
            if (cD.v !== undefined && cD.ref) totDebt = { value: cD.v, ref: cD.ref, score: 15 };
            if (cR.v !== undefined && cR.ref) totRev = { value: cR.v, ref: cR.ref, score: 15 };
            break;
          }

          const qG = readPlainQty(cand.gpuCount);
          const qM = readPlainQty(cand.powerMw);
          const cH = readMoney(cand.hwCost, sHw);
          const cD = readMoney(cand.debt, sDebt);
          const cR = readMoney(cand.rev, sRev);
          const ltv = readPct(cand.ltv, ltvHdrPct);
          const util = readPct(cand.util, utilHdrPct);
          const rateHr = readUnitRate(cand.rateHr);
          if (qG.v === undefined && cH.v === undefined && cD.v === undefined && cR.v === undefined) continue;
          markRangeOccupied(rr, cand.startCol, cand.endCol);
          clusters.push({
            clusterName: nameTxt,
            row: rr,
            tableIdx: curTableIdx,
            gpuModel: cand.model !== undefined ? normalizeLabel(getCellText(sheet.cells.get(`${colIndexToLetter(cand.model)}${rr}`))) || undefined : undefined,
            gpuCount: qG.v,
            itPowerMw: qM.v,
            hardwareCost: cH.v,
            allocatedDebt: cD.v,
            clusterLtvPct: ltv,
            ratePerGpuHr: rateHr,
            utilizationPct: util,
            annualRevenue: cR.v,
            refs: {
              hardwareCost: cH.ref,
              allocatedDebt: cD.ref,
              annualRevenue: cR.ref,
            },
          });
        }
        if (clusters.length > startIdx) {
          tableCounter.next++;
          footings.push({
            sheet: sheet.name,
            tableIdx: curTableIdx,
            start: startIdx,
            end: clusters.length,
            gpuCount: totGpus,
            powerMw: totMw,
            hwCost: totHw,
            debt: totDebt,
            rev: totRev,
          });
        }
        if (rr > maxEndRow) maxEndRow = rr;
      }
      rScan = maxEndRow + 1;
      continue;
    }
    rScan++;
  }

  let bestValueCol = 2;
  let bestColScore = -1;
  for (let c = 2; c <= Math.min(maxCol, 12); c++) {
    let hdrTxt = "";
    for (let hr = 1; hr <= Math.min(4, maxRow); hr++) {
      const t = getCellText(sheet.cells.get(`${colIndexToLetter(c)}${hr}`));
      if (t) { hdrTxt = t; break; }
    }
    let sc = 0;
    if (/\b(?:current|actual|base|closing|pro[\s-]*forma|deal|model|value|fy\s*20\d\d|q[1-4]\s*20\d\d|202\d)\b/i.test(hdrTxt)) sc += 30;
    if (/\b(?:prior|budget|variance|delta|change|notes?|comment|covenant|limit|threshold|min|max)\b/i.test(hdrTxt)) sc -= 40;
    if (sc > bestColScore) { bestColScore = sc; bestValueCol = c; }
  }

  for (let r = 1; r <= maxRow; r++) {
    let labelCol = 0;
    let labelTxt = "";
    for (let lc = 1; lc <= Math.min(3, maxCol); lc++) {
      if (occupiedCells.has(`${r},${lc}`)) continue;
      const t = getCellText(sheet.cells.get(`${colIndexToLetter(lc)}${r}`));
      if (t && /[A-Za-z]/.test(t) && !getParsedCellVal(sheet.cells.get(`${colIndexToLetter(lc)}${r}`))) {
        labelCol = lc;
        labelTxt = t;
        break;
      }
    }
    if (!labelTxt) continue;
    const matched = matchFieldKey(labelTxt);
    if (!matched) continue;

    const colOrder: number[] = [];
    if (bestValueCol > labelCol) colOrder.push(bestValueCol);
    for (let c = labelCol + 1; c <= Math.min(maxCol, labelCol + 6); c++) {
      if (!colOrder.includes(c)) colOrder.push(c);
    }

    for (const c of colOrder) {
      if (occupiedCells.has(`${r},${c}`)) continue;
      const addr = `${colIndexToLetter(c)}${r}`;
      const cell = sheet.cells.get(addr);
      const p = getParsedCellVal(cell);
      if (!p) continue;
      const nf = cell?.numFmt ?? "";
      const isPctFmt = isPercentFormat(nf) || Boolean(cell?.isPercentFmt);
      const isPct = PCT_FIELDS.has(matched.key);
      const isMult = MULT_FIELDS.has(matched.key);
      const isDur = DURATION_FIELDS.has(matched.key);
      const isUnit = UNIT_RATE_FIELDS.has(matched.key);
      const isQty = QTY_FIELDS.has(matched.key);
      const isMoney = !isPct && !isMult && !isDur && !isUnit && !isQty;

      if ((isMoney || isDur || isUnit || isQty) && (isPctFmt || p.isPercent || p.isBps || p.isMultiple)) continue;
      if ((isDur || isQty) && (p.hasCurrencySymbol || Boolean(detectCurrencyFromNumFmt(nf)))) continue;
      if (isDur && p.hasExplicitScale) continue;
      if (isMult && (isPctFmt || p.isPercent || p.isBps || p.hasCurrencySymbol || p.hasExplicitScale || Boolean(detectCurrencyFromNumFmt(nf)))) continue;
      if (isPct && (p.isMultiple || p.isYears || p.isMonths)) continue;
      if (isPct && !p.isPercent && !p.isBps && !isPctFmt && (p.hasExplicitScale || p.hasCurrencySymbol || Boolean(detectCurrencyFromNumFmt(nf)))) continue;

      let finalVal: number;
      if (p.isZeroDash) {
        finalVal = 0;
      } else if (isPct) {
        const lblHasExplicitPct = /%|\bpct\b|\bpercent/i.test(labelTxt);
        if (p.isBps) finalVal = p.value / 100;
        else if (isPctFmt) finalVal = p.value * 100;
        else if (p.isPercent) finalVal = p.value;
        else if (!lblHasExplicitPct && p.value !== 0 && Math.abs(p.value) <= 1.0) finalVal = p.value * 100;
        else finalVal = p.value;
      } else if (isDur) {
        const lblInMonths = /\(\s*(?:mos?|months?)\s*\)|\bin\s+months\b/i.test(labelTxt);
        if (p.isMonths || (!p.isYears && lblInMonths)) finalVal = p.value / 12;
        else finalVal = p.value;
      } else if (isMult || isUnit || isQty) {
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

function parsePdfGpuSpv(
  pdf: PdfExtractionResult,
  fields: Map<FieldKey, ExtractedField>,
  clusters: GpuClusterRow[],
  footings: ClusterFooting[],
  tableCounter: { next: number },
): void {
  type Role = "gpuCount" | "powerMw" | "hwCost" | "debt" | "ltv" | "rateHr" | "util" | "rev";
  const classifyHdr = (h: string): Role | null => {
    const n = normalizeLabel(h);
    if (!n) return null;
    if (/\b(?:gpu\s+count|gpus?|units?)\b/i.test(n) && !/\$|hr|hour|cost|debt|ltv|model|sku/i.test(n)) return "gpuCount";
    if (/\b(?:it\s+power|power|mw)\b/i.test(n) && !/mwh|cost|rate|pue/i.test(n)) return "powerMw";
    if (/\b(?:hardware\s+cost|gpu\s+cost|capex|collateral)\b/i.test(n) && !/%|\bpct\b|\/gpu/i.test(n)) return "hwCost";
    if (/\b(?:allocated\s+debt|spv\s+debt|debt)\b/i.test(n) && !/%|\bpct\b|service|dscr/i.test(n)) return "debt";
    if (/\b(?:ltv|advance\s+rate)\b/i.test(n)) return "ltv";
    if (/(?:\$\s*\/\s*gpu[\s-]*hr|gpu[\s-]*hr|gpu[\s-]*hour|hourly\s+rate)/i.test(n)) return "rateHr";
    if (/\butil(?:ization)?\b/i.test(n)) return "util";
    if (/\b(?:annual\s+rev(?:enue)?|compute\s+rev(?:enue)?|revenue)\b/i.test(n) && !/%|\bpct\b/i.test(n)) return "rev";
    return null;
  };

  for (const tbl of pdf.tables) {
    const bannerScale = tbl.bannerScale > 1n ? Number(tbl.bannerScale) : 1;
    const hdrs = tbl.headers.map((h) => normalizeLabel(h));
    const hasClusterHdr = hdrs.length > 0 && /\b(?:cluster|data[\s-]*center|site|pod|spv|facility)\b/i.test(hdrs[0]!);
    const numericRoles: Array<{ role: Role | null; hdrHasPct: boolean }> = [];
    for (let i = 1; i < hdrs.length; i++) {
      numericRoles.push({ role: classifyHdr(hdrs[i]!), hdrHasPct: /%|\bpct\b|\bpercent/i.test(hdrs[i]!) });
    }
    const hasGpuPdfCol = numericRoles.some((x) => x.role === "gpuCount" || x.role === "rateHr") || hdrs.some((h) => /\b(?:gpu|h100|h200|b200|gb200|neocloud)\b/i.test(h));
    if (hasClusterHdr && hasGpuPdfCol && numericRoles.some((x) => x.role === "hwCost" || x.role === "gpuCount" || x.role === "debt")) {
      const start = clusters.length;
      const curTableIdx = tableCounter.next;
      let totGpus: ExtractedField | undefined, totMw: ExtractedField | undefined, totHw: ExtractedField | undefined, totDebt: ExtractedField | undefined, totRev: ExtractedField | undefined;
      for (let ri = 0; ri < tbl.rows.length; ri++) {
        const row = tbl.rows[ri]!;
        const lbl = normalizeLabel(row.label);
        if (!lbl || CLUSTER_SUBTOTAL_SKIP_RE.test(lbl)) continue;
        const isTot = CLUSTER_TOTAL_STOP_RE.test(lbl);
        let gpuCount: number | undefined, powerMw: number | undefined, hwCost: number | undefined, debt: number | undefined, ltv: number | undefined, rateHr: number | undefined, util: number | undefined, rev: number | undefined;
        let gpuRef: GpuSpvCellRef | undefined, mwRef: GpuSpvCellRef | undefined, hwRef: GpuSpvCellRef | undefined, debtRef: GpuSpvCellRef | undefined, revRef: GpuSpvCellRef | undefined;
        for (let ci = 0; ci < row.cells.length; ci++) {
          const cell = row.cells[ci]!;
          const hdrTxt = normalizeLabel(cell.colHeader || "");
          const role = hdrTxt ? classifyHdr(hdrTxt) : (numericRoles[ci]?.role ?? null);
          const hdrPct = hdrTxt ? /%|\bpct\b|\bpercent/i.test(hdrTxt) : (numericRoles[ci]?.hdrHasPct ?? false);
          if (!role) continue;
          const ref: GpuSpvCellRef = { sheet: `PDF p.${tbl.page}`, address: `${tbl.id}:R${row.rowIndex}C${ci + 1}`, label: lbl, sourceKind: "pdf" };
          const rawC = cell.rawText.trim();
          const isBpsC = /\bbps\s*$/i.test(rawC);
          if (role === "ltv" || role === "util") {
            const u = pdfCellUnscaled(cell);
            const pv = isBpsC ? u / 100 : cell.parsed.isPercent ? u : !hdrPct && u !== 0 && Math.abs(u) <= 1 ? u * 100 : u;
            if (role === "ltv") ltv = pv; else util = pv;
          } else if (role === "rateHr") {
            if (cell.parsed.isPercent || isBpsC || cell.parsed.scaleMultiplier > 1n) continue;
            rateHr = pdfCellUnscaled(cell);
          } else if (role === "gpuCount" || role === "powerMw") {
            if (cell.parsed.isPercent || isBpsC || Boolean(detectCurrencyFromText(rawC))) continue;
            const u = pdfCellUnscaled(cell);
            if (role === "gpuCount") { gpuCount = u; gpuRef = ref; } else { powerMw = u; mwRef = ref; }
          } else {
            if (cell.parsed.isPercent || isBpsC) continue;
            const mv = pdfCellScaledMoney(cell, bannerScale, cell.colHeader || lbl);
            if (role === "hwCost") { hwCost = mv; hwRef = ref; }
            else if (role === "debt") { debt = mv; debtRef = ref; }
            else if (role === "rev") { rev = mv; revRef = ref; }
          }
        }
        if (isTot) {
          if (gpuCount !== undefined && gpuRef) totGpus = { value: gpuCount, ref: gpuRef, score: 14 };
          if (powerMw !== undefined && mwRef) totMw = { value: powerMw, ref: mwRef, score: 14 };
          if (hwCost !== undefined && hwRef) totHw = { value: hwCost, ref: hwRef, score: 14 };
          if (debt !== undefined && debtRef) totDebt = { value: debt, ref: debtRef, score: 14 };
          if (rev !== undefined && revRef) totRev = { value: rev, ref: revRef, score: 14 };
          break;
        }
        if (gpuCount === undefined && hwCost === undefined && debt === undefined && rev === undefined) continue;
        clusters.push({
          clusterName: lbl,
          row: row.rowIndex,
          tableIdx: curTableIdx,
          gpuCount,
          itPowerMw: powerMw,
          hardwareCost: hwCost,
          allocatedDebt: debt,
          clusterLtvPct: ltv,
          ratePerGpuHr: rateHr,
          utilizationPct: util,
          annualRevenue: rev,
          refs: { hardwareCost: hwRef, allocatedDebt: debtRef, annualRevenue: revRef },
        });
      }
      if (clusters.length > start) {
        tableCounter.next++;
        footings.push({ sheet: `PDF p.${tbl.page}`, tableIdx: curTableIdx, start, end: clusters.length, gpuCount: totGpus, powerMw: totMw, hwCost: totHw, debt: totDebt, rev: totRev });
      }
      continue;
    }

    let bestPdfCol = -1;
    let bestPdfScore = -Infinity;
    for (let hi = 1; hi < hdrs.length; hi++) {
      const h = hdrs[hi]!;
      let sc = hi;
      if (/\b(?:current|actual|base|closing|deal|value|model|202\d|q[1-4])\b/i.test(h)) sc += 30;
      if (/\b(?:prior|budget|variance|covenant|limit|threshold|min|max)\b/i.test(h)) sc -= 40;
      if (sc > bestPdfScore) { bestPdfScore = sc; bestPdfCol = hi - 1; }
    }

    for (const row of tbl.rows) {
      const matched = matchFieldKey(row.label);
      if (!matched || row.cells.length === 0) continue;
      const cell = (bestPdfCol >= 0 ? row.cells[bestPdfCol] : undefined) ?? row.cells[row.cells.length - 1]!;
      if (!cell) continue;
      const raw = cell.rawText.trim();
      const isBps = /\bbps\s*$/i.test(raw);
      const isMultSuf = /\d\s*x\s*$/i.test(raw) || /\bx\s*$/i.test(raw);
      const isYearsSuf = /\b(?:yrs?|years?)\s*$/i.test(raw);
      const isMonthsSuf = /\b(?:mos?|months?)\s*$/i.test(raw);
      const isDurSuf = isYearsSuf || isMonthsSuf;
      const isPct = PCT_FIELDS.has(matched.key);
      const isMult = MULT_FIELDS.has(matched.key);
      const isDur = DURATION_FIELDS.has(matched.key);
      const isUnit = UNIT_RATE_FIELDS.has(matched.key);
      const isQty = QTY_FIELDS.has(matched.key);
      if (!isPct && (cell.parsed.isPercent || isBps)) continue;
      if (!isMult && isMultSuf) continue;
      if (isPct && isDurSuf) continue;
      if (isPct && !cell.parsed.isPercent && !isBps && (Boolean(detectCurrencyFromText(raw)) || cell.parsed.scaleMultiplier > 1n)) continue;
      if ((isMult || isDur) && (Boolean(detectCurrencyFromText(raw)) || cell.parsed.scaleMultiplier > 1n)) continue;
      if (isQty && Boolean(detectCurrencyFromText(raw))) continue;
      let val: number;
      if (cell.parsed.isZeroDash) {
        val = 0;
      } else if (isPct) {
        const u = pdfCellUnscaled(cell);
        val = isBps ? u / 100 : cell.parsed.isPercent ? u : !/%|\bpct\b|\bpercent/i.test(row.label) && u !== 0 && Math.abs(u) <= 1 ? u * 100 : u;
      } else if (isDur) {
        const u = pdfCellUnscaled(cell);
        const lblInMonths = /\(\s*(?:mos?|months?)\s*\)|\bin\s+months\b/i.test(row.label);
        val = isMonthsSuf || (!isYearsSuf && lblInMonths) ? u / 12 : u;
      } else if (isMult || isUnit || isQty) {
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
    const rawNc = nc.rawText.trim();
    const isBps = /\bbps\s*$/i.test(rawNc);
    const isMultSuf = /\d\s*x\s*$/i.test(rawNc) || /\bx\s*$/i.test(rawNc);
    const isYearsSuf = /\b(?:yrs?|years?)\s*$/i.test(rawNc);
    const isMonthsSuf = /\b(?:mos?|months?)\s*$/i.test(rawNc);
    const isDurSuf = isYearsSuf || isMonthsSuf;
    const isPct = PCT_FIELDS.has(matched.key);
    const isMult = MULT_FIELDS.has(matched.key);
    const isDur = DURATION_FIELDS.has(matched.key);
    if (!isPct && (nc.parsed.isPercent || isBps)) continue;
    if (!isMult && isMultSuf) continue;
    if (isPct && isDurSuf) continue;
    if ((isPct || isMult || isDur) && !nc.parsed.isPercent && !isBps && (Boolean(detectCurrencyFromText(rawNc)) || nc.parsed.scaleMultiplier > 1n)) continue;
    let base = Number(nc.parsed.valueMicro) / 1_000_000;
    if (isPct && isBps) base = base / 100;
    else if (isPct && !nc.parsed.isPercent && !/%|\bpct\b|\bpercent/i.test(nc.label) && base !== 0 && Math.abs(base) <= 1) base = base * 100;
    else if (isDur) {
      const lblInMonths = /\(\s*(?:mos?|months?)\s*\)|\bin\s+months\b/i.test(nc.label);
      if (isMonthsSuf || (!isYearsSuf && lblInMonths)) base = base / 12;
    }
    fields.set(matched.key, {
      value: base,
      ref: { sheet: `PDF p.${nc.page}`, address: `Claim:${nc.id}`, label: normalizeLabel(nc.label), sourceKind: "pdf" },
      score: matched.score - 2,
    });
  }
}

export function runGpuCloudSpvDebtAudit(input: GpuSpvAuditInput): GpuSpvAuditReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "gpu_spv_debt";
  const sourceKind: GpuSpvAuditReport["sourceKind"] =
    input.xlsxModel && input.pdfModel ? "combined" : input.xlsxModel ? "xlsx" : "pdf";

  const opt = input.options ?? {};
  const fin = (v: number | undefined, def: number, lo: number, hi: number): number =>
    v !== undefined && Number.isFinite(v) ? Math.max(lo, Math.min(hi, v)) : def;
  const maxGpuLtvPct = fin(opt.maxGpuLtvPct, 75.0, 20.0, 85.0);
  const maxUsefulLifeYears = fin(opt.maxUsefulLifeYears, 5.0, 2.0, 6.0);
  const maxResidualPct = fin(opt.maxResidualPct, 25.0, 0.0, 35.0);
  const minUtilizationPct = fin(opt.minUtilizationPct, 85.0, 70.0, 99.0);
  const minTakeOrPayPct = fin(opt.minTakeOrPayPct, 80.0, 60.0, 100.0);
  const maxPue = fin(opt.maxPue, 1.35, 1.05, 1.55);
  const minDscrX = fin(opt.minDscrX, 1.35, 1.1, 5.0);
  const maxOfftakerPct = fin(opt.maxOfftakerPct, 50.0, 10.0, 75.0);
  const hasExplicitMat = opt.materiality !== undefined && Number.isFinite(opt.materiality) && opt.materiality >= 0;
  const moneyTol = hasExplicitMat ? opt.materiality! : 1_000;

  let currency = opt.currency ? opt.currency.toUpperCase() : "";
  const fields = new Map<FieldKey, ExtractedField>();
  const clusters: GpuClusterRow[] = [];
  const footings: ClusterFooting[] = [];
  const checks: GpuSpvAuditCheck[] = [];
  const warnings: string[] = [];
  const tableCounter = { next: 0 };

  let explicitSheetsCount = 0;
  let primarySheet = "GPU_SPV_Summary";
  let hasNonGpuActive = false;

  if (input.xlsxModel) {
    const sheets = input.xlsxModel.sheets.filter((s) => !/^_crossfoot_/i.test(s.name));
    interface ParsedSheet {
      sheet: XlsxSheetModel;
      isExplicit: boolean;
      sFields: Map<FieldKey, ExtractedField>;
      sRows: GpuClusterRow[];
      sFootings: ClusterFooting[];
      sRank: number;
    }
    const parsedSheets: ParsedSheet[] = [];
    for (const sheet of sheets) {
      const isExp = EXPLICIT_GPU_SHEET_RE.test(sheet.name);
      if (isExp) explicitSheetsCount++;
      const sFields = new Map<FieldKey, ExtractedField>();
      const sRows: GpuClusterRow[] = [];
      const sFootings: ClusterFooting[] = [];
      parseSheetFieldsAndClusters(sheet, sFields, sRows, sFootings, tableCounter);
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
      const off = clusters.length;
      if (ps.sRows.length > 0) contributed = true;
      clusters.push(...ps.sRows);
      for (const f of ps.sFootings) footings.push({ ...f, start: f.start + off, end: f.end + off });
      if (contributed) activeSheetNames.add(ps.sheet.name);
    }

    const sheetsToScan = activeSheetNames.size > 0 ? sheets.filter((s) => activeSheetNames.has(s.name)) : sheets;
    let errIdx = 0;
    for (const s of sheetsToScan) {
      if (NON_GPU_EXCLUSION_RE.test(s.name) && !EXPLICIT_GPU_SHEET_RE.test(s.name)) hasNonGpuActive = true;
      for (const [addr, cell] of s.cells.entries()) {
        if (cell.row <= 3) {
          const t = getCellText(cell);
          if (NON_GPU_EXCLUSION_RE.test(t) && !EXPLICIT_GPU_SHEET_RE.test(t)) hasNonGpuActive = true;
        }
        const err = cellHasError(cell);
        if (err) {
          errIdx++;
          if (errIdx <= 20) {
            checks.push({
              id: `GPU-ERR-${errIdx}`,
              kind: "GPU_EVAL_ERROR",
              sheetName: s.name,
              category: "Formula Integrity Gate",
              title: `Formula Evaluation Error at ${s.name}!${addr}`,
              unit: "MONEY",
              currency: currency || "USD",
              status: "FAIL",
              severity: "RED",
              detail: `Cell ${s.name}!${addr} evaluated to ${err}${cell.formula ? ` (formula: ${cell.formula})` : ""}. GPU-backed SPV credit certificates cannot close with broken formulas.`,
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
    parsePdfGpuSpv(input.pdfModel, fields, clusters, footings, tableCounter);
  }
  if (!currency) currency = "USD";

  let distinctiveCount = 0;
  for (const k of DISTINCTIVE_GPU_ANCHORS) if (fields.has(k)) distinctiveCount++;
  let coreCount = 0;
  for (const k of CORE_GPU_ANCHORS) if (fields.has(k)) coreCount++;

  const hasExplicitPdf = Boolean(
    input.pdfModel?.tables.some((t) => EXPLICIT_GPU_SHEET_RE.test(`${t.title ?? ""} ${t.headers.join(" ")}`)),
  );
  const effectiveExplicit = explicitSheetsCount + (hasExplicitPdf ? 1 : 0);
  const hasGpuClusterAnchor = clusters.some(
    (cl) => cl.gpuCount !== undefined || cl.gpuModel !== undefined || cl.ratePerGpuHr !== undefined,
  );
  const hasGpuSpvSpecific = [...GPU_SPV_SPECIFIC_ANCHORS].some((k) => fields.has(k)) || hasGpuClusterAnchor;

  if (
    (hasNonGpuActive && !hasGpuSpvSpecific) ||
    !hasGpuSpvSpecific ||
    (distinctiveCount === 0 && !hasGpuClusterAnchor) ||
    (coreCount < 2 && !hasGpuClusterAnchor)
  ) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, clusterCount: 0, gpuSpvScore: 0, gpuSpvGrade: "F" },
      checks: [],
      clusters: [],
      warnings: ["No Institutional AI Data-Center / NeoCloud GPU-Backed SPV Debt model detected (requires GPU Count/Hardware Cost, GPU SPV Debt/LTV, $/GPU-Hr Compute Revenue, PUE, Useful Life, or SPV DSCR metrics)."],
    };
  }

  const getVal = (k: FieldKey) => fields.get(k)?.value;
  const getRef = (k: FieldKey) => fields.get(k)?.ref;
  const collectRefs = (...keys: FieldKey[]): GpuSpvCellRef[] =>
    keys.map((k) => fields.get(k)?.ref).filter((r): r is GpuSpvCellRef => Boolean(r));
  const addCheck = (c: Omit<GpuSpvAuditCheck, "severity">) => {
    checks.push({ ...c, severity: c.status === "FAIL" ? "RED" : c.status === "WARNING" ? "AMBER" : "GREEN" });
  };

  // Input Integrity Guards
  const checkNonNeg = (k: FieldKey, id: string, title: string, unit: GpuSpvAuditCheck["unit"], strictPos = false) => {
    const v = getVal(k);
    if (v === undefined) return;
    if (strictPos ? v <= 0 : v < 0) {
      addCheck({
        id,
        kind: "GPU_COLLATERAL_LTV",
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
  checkNonNeg("totalGpuCount", "GPU-COUNT-NONPOS", "Total GPU Count Must Be Positive", "COUNT", true);
  checkNonNeg("costPerGpu", "GPU-UNITCOST-NONPOS", "Cost per GPU Must Be Positive", "MONEY", true);
  checkNonNeg("totalHardwareCost", "GPU-HWCOST-NONPOS", "Total GPU Hardware Cost Must Be Positive", "MONEY", true);
  checkNonNeg("gpuSpvDebt", "GPU-DEBT-NEG", "GPU SPV Debt Non-Negative", "MONEY");
  checkNonNeg("usefulLifeYears", "GPU-LIFE-NONPOS", "GPU Useful Life Must Be Positive", "YRS", true);
  checkNonNeg("terminalResidualValue", "GPU-RESID-NEG", "Terminal Residual Value Non-Negative", "MONEY");
  checkNonNeg("effectiveRatePerGpuHr", "GPU-RATEHR-NONPOS", "Effective $/GPU-Hr Must Be Positive", "RATE_HR", true);
  checkNonNeg("annualComputeRevenue", "GPU-REV-NEG", "Annual Compute Revenue Non-Negative", "MONEY");
  checkNonNeg("totalItPowerMw", "GPU-MW-NONPOS", "Total IT Power (MW) Must Be Positive", "MW", true);
  checkNonNeg("powerRatePerMwh", "GPU-PWRRATE-NEG", "Power Rate ($/MWh) Non-Negative", "RATE_MWH");
  checkNonNeg("annualPowerCost", "GPU-PWRCOST-NEG", "Annual Power Cost Non-Negative", "MONEY");
  checkNonNeg("annualColoOpsCost", "GPU-COLO-NEG", "Annual Colocation/Ops Cost Non-Negative", "MONEY");
  checkNonNeg("annualSpvDebtService", "GPU-DS-NONPOS", "Annual SPV Debt Service Must Be Positive", "MONEY", true);
  checkNonNeg("debtTenorYears", "GPU-TENOR-NONPOS", "Debt Tenor Must Be Positive", "YRS", true);
  checkNonNeg("contractTermYears", "GPU-CTERM-NONPOS", "Take-or-Pay Contract Term Must Be Positive", "YRS", true);

  const checkPctRange = (k: FieldKey, id: string, title: string, maxP = 100) => {
    const v = getVal(k);
    if (v === undefined) return;
    if (v < 0 || v > maxP) {
      addCheck({
        id,
        kind: "GPU_COLLATERAL_LTV",
        sheetName: getRef(k)?.sheet ?? primarySheet,
        category: "Input Integrity",
        title,
        expectedValue: maxP,
        actualValue: v,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `${title} reported ${v.toFixed(2)}% (must be within [0%, ${maxP}%]).`,
        refs: collectRefs(k),
      });
    }
  };
  checkPctRange("gpuLtvPct", "GPU-LTV-RANGE", "GPU LTV Range [0%, 150%]", 150);
  checkPctRange("residualValuePct", "GPU-RESIDPCT-RANGE", "Residual Value % Range [0%, 100%]");
  checkPctRange("clusterUtilizationPct", "GPU-UTIL-RANGE", "Cluster Utilization % Range [0%, 100%]");
  checkPctRange("takeOrPayCoveragePct", "GPU-TOP-RANGE", "Take-or-Pay Coverage % Range [0%, 100%]");
  checkPctRange("singleOfftakerPct", "GPU-OFFTAKER-RANGE", "Single Offtaker Share % Range [0%, 100%]");

  // ── Section 1: GPU Collateral, Advance Rate LTV & Residual Value ──
  const gpuCount = getVal("totalGpuCount");
  const costPerGpu = getVal("costPerGpu");
  const hwCost = getVal("totalHardwareCost");
  const spvDebt = getVal("gpuSpvDebt");
  const gpuLtv = getVal("gpuLtvPct");
  const lifeYrs = getVal("usefulLifeYears");
  const residPct = getVal("residualValuePct");
  const residVal = getVal("terminalResidualValue");

  let computedHwCost: number | undefined;
  if (gpuCount !== undefined && gpuCount > 0 && costPerGpu !== undefined && costPerGpu > 0) {
    computedHwCost = gpuCount * costPerGpu;
    if (hwCost !== undefined) {
      const diff = hwCost - computedHwCost;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, computedHwCost * 0.005);
      addCheck({
        id: "GPU-HARDWARE-COST-PROOF",
        kind: "GPU_COLLATERAL_LTV",
        sheetName: getRef("totalHardwareCost")?.sheet ?? primarySheet,
        category: "GPU Collateral & LTV",
        title: "Total GPU Hardware Cost Proof (GPU Count × Cost per GPU)",
        expectedValue: computedHwCost,
        actualValue: hwCost,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `${gpuCount.toLocaleString("en-US")} GPUs × ${formatGpuMoney(costPerGpu, currency)}/GPU = ${formatGpuMoney(computedHwCost, currency)} vs Reported ${formatGpuMoney(hwCost, currency)}.`,
        refs: collectRefs("totalGpuCount", "costPerGpu", "totalHardwareCost"),
      });
    }
  }
  const effHwCost = hwCost ?? computedHwCost;

  let computedLtv: number | undefined;
  if (spvDebt !== undefined && spvDebt >= 0 && effHwCost !== undefined && effHwCost > 0) {
    computedLtv = (spvDebt / effHwCost) * 100;
    if (gpuLtv !== undefined) {
      const diff = gpuLtv - computedLtv;
      addCheck({
        id: "GPU-ADVANCE-LTV-PROOF",
        kind: "GPU_COLLATERAL_LTV",
        sheetName: getRef("gpuLtvPct")?.sheet ?? primarySheet,
        category: "GPU Collateral & LTV",
        title: "GPU SPV Advance Rate / LTV Proof (SPV Debt / Total GPU Hardware Cost)",
        expectedValue: computedLtv,
        actualValue: gpuLtv,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 ? "PASS" : "FAIL",
        detail: `${formatGpuMoney(spvDebt, currency)} / ${formatGpuMoney(effHwCost, currency)} = ${computedLtv.toFixed(2)}% vs Reported ${gpuLtv.toFixed(2)}%.`,
        refs: collectRefs("gpuSpvDebt", "totalHardwareCost", "gpuLtvPct"),
      });
    }
  }
  const effLtv = computedLtv !== undefined && gpuLtv !== undefined ? Math.max(computedLtv, gpuLtv) : (computedLtv ?? gpuLtv);
  if (effLtv !== undefined && effLtv >= 0) {
    const st: GpuSpvCheckStatus = effLtv > 85.0 ? "FAIL" : effLtv > maxGpuLtvPct ? "WARNING" : "PASS";
    addCheck({
      id: "GPU-ADVANCE-LTV-GATE",
      kind: "GPU_COLLATERAL_LTV",
      sheetName: getRef("gpuLtvPct")?.sheet ?? getRef("gpuSpvDebt")?.sheet ?? primarySheet,
      category: "GPU Collateral & LTV",
      title: `GPU Collateral Advance Rate / LTV Gate (<= ${maxGpuLtvPct.toFixed(1)}% PASS, non-overridable FAIL > 85.0%)`,
      expectedValue: maxGpuLtvPct,
      actualValue: effLtv,
      variance: effLtv - maxGpuLtvPct,
      unit: "PCT",
      currency,
      status: st,
      detail: st === "FAIL"
        ? `CRITICAL: GPU SPV advance rate (${effLtv.toFixed(2)}%) exceeds 85.0% non-overridable silicon collateral ceiling.`
        : st === "WARNING"
          ? `WATCH: GPU SPV advance rate (${effLtv.toFixed(2)}%) exceeds ${maxGpuLtvPct.toFixed(1)}% lender guideline.`
          : `PASS: GPU SPV advance rate (${effLtv.toFixed(2)}%) clears <= ${maxGpuLtvPct.toFixed(1)}% collateral guideline.`,
      refs: collectRefs("gpuSpvDebt", "totalHardwareCost", "gpuLtvPct"),
    });
  }

  let computedResidPct: number | undefined;
  if (effHwCost !== undefined && effHwCost > 0 && residVal !== undefined && residVal >= 0) {
    computedResidPct = (residVal / effHwCost) * 100;
  }
  if (effHwCost !== undefined && effHwCost > 0 && residPct !== undefined && residPct >= 0 && residPct <= 100 && residVal !== undefined) {
    const expResid = effHwCost * (residPct / 100);
    const diff = residVal - expResid;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, effHwCost * 0.005);
    addCheck({
      id: "GPU-DEPR-RESIDUAL-PROOF",
      kind: "GPU_COLLATERAL_LTV",
      sheetName: getRef("terminalResidualValue")?.sheet ?? primarySheet,
      category: "GPU Collateral & LTV",
      title: "Terminal Residual Value Proof (Hardware Cost × Residual Value %)",
      expectedValue: expResid,
      actualValue: residVal,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `${formatGpuMoney(effHwCost, currency)} × ${residPct.toFixed(2)}% = ${formatGpuMoney(expResid, currency)} vs Reported ${formatGpuMoney(residVal, currency)}.`,
      refs: collectRefs("totalHardwareCost", "residualValuePct", "terminalResidualValue"),
    });
  }

  if (lifeYrs !== undefined && lifeYrs > 0) {
    const st: GpuSpvCheckStatus = lifeYrs > 6.0 ? "FAIL" : lifeYrs > maxUsefulLifeYears ? "WARNING" : "PASS";
    addCheck({
      id: "GPU-USEFUL-LIFE-GATE",
      kind: "GPU_COLLATERAL_LTV",
      sheetName: getRef("usefulLifeYears")?.sheet ?? primarySheet,
      category: "GPU Collateral & LTV",
      title: `GPU Useful Life Realism Gate (<= ${maxUsefulLifeYears.toFixed(1)} yrs PASS, non-overridable FAIL > 6.0 yrs)`,
      expectedValue: maxUsefulLifeYears,
      actualValue: lifeYrs,
      variance: lifeYrs - maxUsefulLifeYears,
      unit: "YRS",
      currency,
      status: st,
      detail: st === "FAIL"
        ? `CRITICAL: Assumed GPU useful life (${lifeYrs.toFixed(1)} yrs) exceeds 6.0 yrs obsolescence ceiling (aggressive silicon depreciation).`
        : st === "WARNING"
          ? `WATCH: Assumed GPU useful life (${lifeYrs.toFixed(1)} yrs) exceeds ${maxUsefulLifeYears.toFixed(1)} yrs conservative benchmark.`
          : `PASS: Assumed GPU useful life (${lifeYrs.toFixed(1)} yrs) clears <= ${maxUsefulLifeYears.toFixed(1)} yrs underwriting standard.`,
      refs: collectRefs("usefulLifeYears"),
    });
  }

  const effResidPct = computedResidPct !== undefined && residPct !== undefined ? Math.max(computedResidPct, residPct) : (residPct ?? computedResidPct);
  if (effResidPct !== undefined && effResidPct >= 0) {
    const st: GpuSpvCheckStatus = effResidPct > 35.0 ? "FAIL" : effResidPct > maxResidualPct ? "WARNING" : "PASS";
    addCheck({
      id: "GPU-RESIDUAL-FLOOR-GATE",
      kind: "GPU_COLLATERAL_LTV",
      sheetName: getRef("residualValuePct")?.sheet ?? getRef("terminalResidualValue")?.sheet ?? primarySheet,
      category: "GPU Collateral & LTV",
      title: `Terminal Residual Value Conservatism Gate (<= ${maxResidualPct.toFixed(1)}% PASS, non-overridable FAIL > 35.0%)`,
      expectedValue: maxResidualPct,
      actualValue: effResidPct,
      variance: effResidPct - maxResidualPct,
      unit: "PCT",
      currency,
      status: st,
      detail: st === "FAIL"
        ? `CRITICAL: Assumed GPU terminal residual (${effResidPct.toFixed(2)}%) exceeds 35.0% ceiling (obsolescence risk vs next-gen silicon).`
        : st === "WARNING"
          ? `WATCH: Assumed GPU terminal residual (${effResidPct.toFixed(2)}%) exceeds ${maxResidualPct.toFixed(1)}% lender policy.`
          : `PASS: Assumed GPU terminal residual (${effResidPct.toFixed(2)}%) clears <= ${maxResidualPct.toFixed(1)}% conservative cap.`,
      refs: collectRefs("residualValuePct", "terminalResidualValue", "totalHardwareCost"),
    });
  }

  // ── Section 2: Compute Revenue, Utilization, Take-or-Pay, Power-MW & PUE ──
  const rateHr = getVal("effectiveRatePerGpuHr");
  const utilPct = getVal("clusterUtilizationPct");
  const topPct = getVal("takeOrPayCoveragePct");
  const annRev = getVal("annualComputeRevenue");
  const itMw = getVal("totalItPowerMw");
  const pue = getVal("pueRatio");
  const pwrRate = getVal("powerRatePerMwh");
  const annPwrCost = getVal("annualPowerCost");
  const annColo = getVal("annualColoOpsCost");
  const annEbitda = getVal("annualClusterEbitda");
  const ccyPfx = FORMAT_CCY_PREFIX[currency] ?? `${currency} `;

  let computedRev: number | undefined;
  if (gpuCount !== undefined && gpuCount > 0 && rateHr !== undefined && rateHr > 0 && utilPct !== undefined && utilPct >= 0 && utilPct <= 100) {
    computedRev = gpuCount * 8760 * (utilPct / 100) * rateHr;
    if (annRev !== undefined) {
      const diff = annRev - computedRev;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, computedRev * 0.01);
      addCheck({
        id: "GPU-ANNUAL-REV-PROOF",
        kind: "GPU_COMPUTE_ECONOMICS",
        sheetName: getRef("annualComputeRevenue")?.sheet ?? primarySheet,
        category: "Compute Economics & Power",
        title: "Annual Compute Revenue Proof (GPUs × 8,760 hrs × Util % × $/GPU-Hr)",
        expectedValue: computedRev,
        actualValue: annRev,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `${gpuCount.toLocaleString("en-US")} × 8,760 × ${utilPct.toFixed(1)}% × ${ccyPfx}${rateHr.toFixed(2)}/hr = ${formatGpuMoney(computedRev, currency)} vs Reported ${formatGpuMoney(annRev, currency)}.`,
        refs: collectRefs("totalGpuCount", "clusterUtilizationPct", "effectiveRatePerGpuHr", "annualComputeRevenue"),
      });
    }
  }
  const effRev = annRev ?? computedRev;

  if (utilPct !== undefined && utilPct >= 0 && utilPct <= 100) {
    const st: GpuSpvCheckStatus = utilPct < 70.0 ? "FAIL" : utilPct < minUtilizationPct ? "WARNING" : "PASS";
    addCheck({
      id: "GPU-UTILIZATION-GATE",
      kind: "GPU_COMPUTE_ECONOMICS",
      sheetName: getRef("clusterUtilizationPct")?.sheet ?? primarySheet,
      category: "Compute Economics & Power",
      title: `Cluster Utilization Gate (>= ${minUtilizationPct.toFixed(1)}% PASS, non-overridable FAIL < 70.0%)`,
      expectedValue: minUtilizationPct,
      actualValue: utilPct,
      variance: utilPct - minUtilizationPct,
      unit: "PCT",
      currency,
      status: st,
      detail: st === "FAIL"
        ? `CRITICAL: GPU cluster utilization (${utilPct.toFixed(2)}%) below 70.0% non-overridable break-even floor.`
        : st === "WARNING"
          ? `WATCH: GPU cluster utilization (${utilPct.toFixed(2)}%) below ${minUtilizationPct.toFixed(1)}% underwriting target.`
          : `PASS: GPU cluster utilization (${utilPct.toFixed(2)}%) clears >= ${minUtilizationPct.toFixed(1)}% target.`,
      refs: collectRefs("clusterUtilizationPct"),
    });
  }

  if (topPct !== undefined && topPct >= 0 && topPct <= 100) {
    const st: GpuSpvCheckStatus = topPct < 60.0 ? "FAIL" : topPct < minTakeOrPayPct ? "WARNING" : "PASS";
    addCheck({
      id: "GPU-TOP-CONTRACT-GATE",
      kind: "GPU_COMPUTE_ECONOMICS",
      sheetName: getRef("takeOrPayCoveragePct")?.sheet ?? primarySheet,
      category: "Compute Economics & Power",
      title: `Take-or-Pay Contracted Coverage Gate (>= ${minTakeOrPayPct.toFixed(1)}% PASS, non-overridable FAIL < 60.0%)`,
      expectedValue: minTakeOrPayPct,
      actualValue: topPct,
      variance: topPct - minTakeOrPayPct,
      unit: "PCT",
      currency,
      status: st,
      detail: st === "FAIL"
        ? `CRITICAL: Take-or-pay contracted share (${topPct.toFixed(2)}%) below 60.0% floor (excess spot-market GPU price exposure).`
        : st === "WARNING"
          ? `WATCH: Take-or-pay contracted share (${topPct.toFixed(2)}%) below ${minTakeOrPayPct.toFixed(1)}% lender requirement.`
          : `PASS: Take-or-pay contracted share (${topPct.toFixed(2)}%) clears >= ${minTakeOrPayPct.toFixed(1)}% lender requirement.`,
      refs: collectRefs("takeOrPayCoveragePct"),
    });
  }

  if (pue !== undefined) {
    const st: GpuSpvCheckStatus = pue < 1.0 || pue > 1.55 ? "FAIL" : pue > maxPue ? "WARNING" : "PASS";
    addCheck({
      id: "GPU-PUE-GATE",
      kind: "GPU_COMPUTE_ECONOMICS",
      sheetName: getRef("pueRatio")?.sheet ?? primarySheet,
      category: "Compute Economics & Power",
      title: `Data-Center PUE Efficiency Gate (1.00 <= PUE <= ${maxPue.toFixed(2)} PASS, FAIL < 1.00 or > 1.55)`,
      expectedValue: maxPue,
      actualValue: pue,
      variance: pue - maxPue,
      unit: "X",
      currency,
      status: st,
      detail: pue < 1.0
        ? `CRITICAL PHYSICS VIOLATION: PUE (${pue.toFixed(2)}) cannot be < 1.00.`
        : st === "FAIL"
          ? `CRITICAL: Data-center PUE (${pue.toFixed(2)}) exceeds 1.55 thermal efficiency ceiling.`
          : st === "WARNING"
            ? `WATCH: Data-center PUE (${pue.toFixed(2)}) exceeds ${maxPue.toFixed(2)} liquid/modern AI cluster target.`
            : `PASS: Data-center PUE (${pue.toFixed(2)}) clears <= ${maxPue.toFixed(2)} efficiency target.`,
      refs: collectRefs("pueRatio"),
    });
  }

  let computedPwrCost: number | undefined;
  if (itMw !== undefined && itMw > 0 && pue !== undefined && pue > 0 && pwrRate !== undefined && pwrRate >= 0) {
    computedPwrCost = itMw * pue * 8760 * pwrRate;
    if (annPwrCost !== undefined) {
      const diff = annPwrCost - computedPwrCost;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, computedPwrCost * 0.01);
      addCheck({
        id: "GPU-POWER-COST-PROOF",
        kind: "GPU_COMPUTE_ECONOMICS",
        sheetName: getRef("annualPowerCost")?.sheet ?? primarySheet,
        category: "Compute Economics & Power",
        title: "Annual Power Cost Proof (IT Power MW × PUE × 8,760 × $/MWh)",
        expectedValue: computedPwrCost,
        actualValue: annPwrCost,
        variance: diff,
        unit: "MONEY",
        currency,
        status: pue >= 1.0 && Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `${itMw.toFixed(1)} MW × ${pue.toFixed(2)} PUE × 8,760 × ${ccyPfx}${pwrRate.toFixed(2)}/MWh = ${formatGpuMoney(computedPwrCost, currency)} vs Reported ${formatGpuMoney(annPwrCost, currency)}${pue < 1.0 ? " (invalid PUE < 1.00)" : ""}.`,
        refs: collectRefs("totalItPowerMw", "pueRatio", "powerRatePerMwh", "annualPowerCost"),
      });
    }
  }
  const effPwrCost = annPwrCost ?? computedPwrCost;

  if (effRev !== undefined && effPwrCost !== undefined && annColo !== undefined && annEbitda !== undefined) {
    const expEbitda = effRev - effPwrCost - annColo;
    const diff = annEbitda - expEbitda;
    const tol = hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(effRev) * 0.005);
    addCheck({
      id: "GPU-EBITDA-BRIDGE",
      kind: "GPU_COMPUTE_ECONOMICS",
      sheetName: getRef("annualClusterEbitda")?.sheet ?? primarySheet,
      category: "Compute Economics & Power",
      title: "Cluster EBITDA Bridge (Compute Revenue − Power Cost − Colocation/Ops)",
      expectedValue: expEbitda,
      actualValue: annEbitda,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
      detail: `${formatGpuMoney(effRev, currency)} − ${formatGpuMoney(effPwrCost, currency)} − ${formatGpuMoney(annColo, currency)} = ${formatGpuMoney(expEbitda, currency)} vs Reported ${formatGpuMoney(annEbitda, currency)}.`,
      refs: collectRefs("annualComputeRevenue", "annualPowerCost", "annualColoOpsCost", "annualClusterEbitda"),
    });
  }

  // ── Section 3: SPV Credit Coverage, Maturity vs Contract Term & Concentration ──
  const annDs = getVal("annualSpvDebtService");
  const spvDscr = getVal("gpuSpvDscrX");
  const debtTenor = getVal("debtTenorYears");
  const contractTerm = getVal("contractTermYears");
  const offtakerPct = getVal("singleOfftakerPct");

  let computedDscr: number | undefined;
  if (annEbitda !== undefined && annDs !== undefined && annDs > 0) {
    computedDscr = annEbitda / annDs;
    if (spvDscr !== undefined) {
      const diff = spvDscr - computedDscr;
      addCheck({
        id: "GPU-DSCR-PROOF",
        kind: "GPU_SPV_CREDIT",
        sheetName: getRef("gpuSpvDscrX")?.sheet ?? primarySheet,
        category: "GPU SPV Credit & Tenor",
        title: "GPU SPV DSCR Proof (Annual Cluster EBITDA / Annual SPV Debt Service)",
        expectedValue: computedDscr,
        actualValue: spvDscr,
        variance: diff,
        unit: "X",
        currency,
        status: Math.abs(diff) <= 0.03 ? "PASS" : "FAIL",
        detail: `${formatGpuMoney(annEbitda, currency)} / ${formatGpuMoney(annDs, currency)} = ${computedDscr.toFixed(2)}x vs Reported ${spvDscr.toFixed(2)}x.`,
        refs: collectRefs("annualClusterEbitda", "annualSpvDebtService", "gpuSpvDscrX"),
      });
    }
  }
  const effDscr = computedDscr !== undefined && spvDscr !== undefined ? Math.min(computedDscr, spvDscr) : (computedDscr ?? spvDscr);
  if (effDscr !== undefined) {
    const st: GpuSpvCheckStatus = effDscr < 1.1 ? "FAIL" : effDscr < minDscrX ? "WARNING" : "PASS";
    addCheck({
      id: "GPU-DSCR-GATE",
      kind: "GPU_SPV_CREDIT",
      sheetName: getRef("gpuSpvDscrX")?.sheet ?? getRef("annualClusterEbitda")?.sheet ?? primarySheet,
      category: "GPU SPV Credit & Tenor",
      title: `GPU SPV DSCR Covenant Gate (>= ${minDscrX.toFixed(2)}x PASS, non-overridable FAIL < 1.10x)`,
      expectedValue: minDscrX,
      actualValue: effDscr,
      variance: effDscr - minDscrX,
      unit: "X",
      currency,
      status: st,
      detail: st === "FAIL"
        ? `CRITICAL: GPU SPV DSCR (${effDscr.toFixed(2)}x) breaches 1.10x non-overridable default covenant.`
        : st === "WARNING"
          ? `WATCH: GPU SPV DSCR (${effDscr.toFixed(2)}x) below ${minDscrX.toFixed(2)}x credit committee hurdle.`
          : `PASS: GPU SPV DSCR (${effDscr.toFixed(2)}x) clears >= ${minDscrX.toFixed(2)}x covenant.`,
      refs: collectRefs("gpuSpvDscrX", "annualClusterEbitda", "annualSpvDebtService"),
    });
  }

  if (debtTenor !== undefined && debtTenor > 0 && contractTerm !== undefined && contractTerm > 0) {
    const gap = debtTenor - contractTerm;
    const st: GpuSpvCheckStatus = gap > 1.0 + 1e-6 ? "FAIL" : gap > 1e-6 ? "WARNING" : "PASS";
    addCheck({
      id: "GPU-MATURITY-MISMATCH-GATE",
      kind: "GPU_SPV_CREDIT",
      sheetName: getRef("debtTenorYears")?.sheet ?? primarySheet,
      category: "GPU SPV Credit & Tenor",
      title: "Debt Tenor vs Take-or-Pay Contract Term Gate (Full Amortization Inside Contract)",
      expectedValue: contractTerm,
      actualValue: debtTenor,
      variance: gap,
      unit: "YRS",
      currency,
      status: st,
      detail: st === "FAIL"
        ? `CRITICAL RE-CONTRACTING CLIFF: Debt tenor (${debtTenor.toFixed(1)} yrs) exceeds take-or-pay contract term (${contractTerm.toFixed(1)} yrs) by ${gap.toFixed(1)} yrs (> 1.0 yr ceiling).`
        : st === "WARNING"
          ? `WATCH: Debt tenor (${debtTenor.toFixed(1)} yrs) extends ${gap.toFixed(1)} yrs beyond contracted term (${contractTerm.toFixed(1)} yrs).`
          : `PASS: SPV debt (${debtTenor.toFixed(1)} yrs) fully amortizes inside contracted take-or-pay tenor (${contractTerm.toFixed(1)} yrs).`,
      refs: collectRefs("debtTenorYears", "contractTermYears"),
    });
  }

  if (offtakerPct !== undefined && offtakerPct >= 0 && offtakerPct <= 100) {
    const st: GpuSpvCheckStatus = offtakerPct > 75.0 ? "FAIL" : offtakerPct > maxOfftakerPct ? "WARNING" : "PASS";
    addCheck({
      id: "GPU-CONCENTRATION-GATE",
      kind: "GPU_SPV_CREDIT",
      sheetName: getRef("singleOfftakerPct")?.sheet ?? primarySheet,
      category: "GPU SPV Credit & Tenor",
      title: `Single Offtaker Concentration Gate (<= ${maxOfftakerPct.toFixed(1)}% PASS, non-overridable FAIL > 75.0%)`,
      expectedValue: maxOfftakerPct,
      actualValue: offtakerPct,
      variance: offtakerPct - maxOfftakerPct,
      unit: "PCT",
      currency,
      status: st,
      detail: st === "FAIL"
        ? `CRITICAL: Single offtaker revenue share (${offtakerPct.toFixed(2)}%) exceeds 75.0% counterparty concentration ceiling.`
        : st === "WARNING"
          ? `WATCH: Single offtaker share (${offtakerPct.toFixed(2)}%) exceeds ${maxOfftakerPct.toFixed(1)}% diversification target.`
          : `PASS: Single offtaker share (${offtakerPct.toFixed(2)}%) clears <= ${maxOfftakerPct.toFixed(1)}% limit.`,
      refs: collectRefs("singleOfftakerPct"),
    });
  }

  // ── Section 4: Multi-Cluster GPU Fleet Collateral Schedule ──
  let schedTotalGpus: number | undefined;
  let schedTotalMw: number | undefined;
  let schedTotalHw: number | undefined;
  let schedTotalDebt: number | undefined;
  let schedTotalRev: number | undefined;

  if (clusters.length > 0) {
    const multiTbl = footings.length > 1;
    const tid = (tIdx: number) => (multiTbl ? `-T${tIdx + 1}` : "");
    const seenByTbl = new Map<number, Set<string>>();
    let sumG = 0, sumMw = 0, sumHw = 0, sumDebt = 0, sumRev = 0;
    let hasG = false, hasMw = false, hasHw = false, hasDebt = false, hasRev = false;

    for (const cl of clusters) {
      if (cl.gpuCount !== undefined) { sumG += cl.gpuCount; hasG = true; }
      if (cl.itPowerMw !== undefined) { sumMw += cl.itPowerMw; hasMw = true; }
      if (cl.hardwareCost !== undefined) { sumHw += cl.hardwareCost; hasHw = true; }
      if (cl.allocatedDebt !== undefined) { sumDebt += cl.allocatedDebt; hasDebt = true; }
      if (cl.annualRevenue !== undefined) { sumRev += cl.annualRevenue; hasRev = true; }

      const seen = seenByTbl.get(cl.tableIdx) ?? new Set<string>();
      seenByTbl.set(cl.tableIdx, seen);
      const normKey = cl.clusterName.toLowerCase();
      if (seen.has(normKey)) {
        addCheck({
          id: `GPU-SCHED-DUP-${cl.row}${tid(cl.tableIdx)}`,
          kind: "GPU_CLUSTER_SCHEDULE",
          sheetName: cl.refs.hardwareCost?.sheet ?? primarySheet,
          category: "GPU Fleet Collateral Schedule",
          title: `Duplicate GPU Cluster Row — ${cl.clusterName}`,
          unit: "MONEY",
          currency,
          status: "WARNING",
          detail: `Cluster "${cl.clusterName}" appears more than once in the GPU Fleet Schedule.`,
          refs: [cl.refs.hardwareCost, cl.refs.allocatedDebt].filter(Boolean) as GpuSpvCellRef[],
        });
      } else {
        seen.add(normKey);
      }

      if (cl.gpuCount !== undefined && cl.gpuCount <= 0) {
        addCheck({
          id: `GPU-SCHED-NONPOS-COUNT-${cl.row}${tid(cl.tableIdx)}`,
          kind: "GPU_CLUSTER_SCHEDULE",
          sheetName: cl.refs.hardwareCost?.sheet ?? primarySheet,
          category: "GPU Fleet Collateral Schedule",
          title: `Non-Positive GPU Count — ${cl.clusterName}`,
          expectedValue: 1,
          actualValue: cl.gpuCount,
          unit: "COUNT",
          currency,
          status: "FAIL",
          detail: `Cluster "${cl.clusterName}" reports non-positive GPU count (${cl.gpuCount}).`,
          refs: cl.refs.hardwareCost ? [cl.refs.hardwareCost] : [],
        });
      }
      if (cl.hardwareCost !== undefined && cl.hardwareCost <= 0) {
        addCheck({
          id: `GPU-SCHED-NONPOS-HW-${cl.row}${tid(cl.tableIdx)}`,
          kind: "GPU_CLUSTER_SCHEDULE",
          sheetName: cl.refs.hardwareCost?.sheet ?? primarySheet,
          category: "GPU Fleet Collateral Schedule",
          title: `Non-Positive Hardware Cost — ${cl.clusterName}`,
          expectedValue: 1,
          actualValue: cl.hardwareCost,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Cluster "${cl.clusterName}" reports non-positive hardware cost (${formatGpuMoney(cl.hardwareCost, currency)}).`,
          refs: cl.refs.hardwareCost ? [cl.refs.hardwareCost] : [],
        });
      }
      if (cl.allocatedDebt !== undefined && cl.allocatedDebt < 0) {
        addCheck({
          id: `GPU-SCHED-NEG-DEBT-${cl.row}${tid(cl.tableIdx)}`,
          kind: "GPU_CLUSTER_SCHEDULE",
          sheetName: cl.refs.allocatedDebt?.sheet ?? primarySheet,
          category: "GPU Fleet Collateral Schedule",
          title: `Negative Allocated Debt — ${cl.clusterName}`,
          expectedValue: 0,
          actualValue: cl.allocatedDebt,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Cluster "${cl.clusterName}" reports negative allocated debt (${formatGpuMoney(cl.allocatedDebt, currency)}).`,
          refs: cl.refs.allocatedDebt ? [cl.refs.allocatedDebt] : [],
        });
      }
      if (cl.annualRevenue !== undefined && cl.annualRevenue < 0) {
        addCheck({
          id: `GPU-SCHED-NEG-REV-${cl.row}${tid(cl.tableIdx)}`,
          kind: "GPU_CLUSTER_SCHEDULE",
          sheetName: cl.refs.annualRevenue?.sheet ?? primarySheet,
          category: "GPU Fleet Collateral Schedule",
          title: `Negative Compute Revenue — ${cl.clusterName}`,
          expectedValue: 0,
          actualValue: cl.annualRevenue,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Cluster "${cl.clusterName}" reports negative compute revenue (${formatGpuMoney(cl.annualRevenue, currency)}).`,
          refs: cl.refs.annualRevenue ? [cl.refs.annualRevenue] : [],
        });
      }
      if (cl.itPowerMw !== undefined && cl.itPowerMw <= 0) {
        addCheck({
          id: `GPU-SCHED-NONPOS-MW-${cl.row}${tid(cl.tableIdx)}`,
          kind: "GPU_CLUSTER_SCHEDULE",
          sheetName: cl.refs.hardwareCost?.sheet ?? primarySheet,
          category: "GPU Fleet Collateral Schedule",
          title: `Non-Positive IT Power (MW) — ${cl.clusterName}`,
          expectedValue: 1,
          actualValue: cl.itPowerMw,
          unit: "MW",
          currency,
          status: "FAIL",
          detail: `Cluster "${cl.clusterName}" reports non-positive IT power (${cl.itPowerMw} MW).`,
          refs: cl.refs.hardwareCost ? [cl.refs.hardwareCost] : [],
        });
      }
      if (cl.ratePerGpuHr !== undefined && cl.ratePerGpuHr <= 0) {
        addCheck({
          id: `GPU-SCHED-NONPOS-RATE-${cl.row}${tid(cl.tableIdx)}`,
          kind: "GPU_CLUSTER_SCHEDULE",
          sheetName: cl.refs.annualRevenue?.sheet ?? primarySheet,
          category: "GPU Fleet Collateral Schedule",
          title: `Non-Positive $/GPU-Hr Rate — ${cl.clusterName}`,
          expectedValue: 0.01,
          actualValue: cl.ratePerGpuHr,
          unit: "RATE_HR",
          currency,
          status: "FAIL",
          detail: `Cluster "${cl.clusterName}" reports non-positive compute rate (${ccyPfx}${cl.ratePerGpuHr.toFixed(2)}/hr).`,
          refs: cl.refs.annualRevenue ? [cl.refs.annualRevenue] : [],
        });
      }
      if (cl.utilizationPct !== undefined && (cl.utilizationPct < 0 || cl.utilizationPct > 100)) {
        addCheck({
          id: `GPU-SCHED-UTIL-RANGE-${cl.row}${tid(cl.tableIdx)}`,
          kind: "GPU_CLUSTER_SCHEDULE",
          sheetName: cl.refs.annualRevenue?.sheet ?? primarySheet,
          category: "GPU Fleet Collateral Schedule",
          title: `Out-of-Range Utilization % — ${cl.clusterName}`,
          expectedValue: 100,
          actualValue: cl.utilizationPct,
          unit: "PCT",
          currency,
          status: "FAIL",
          detail: `Cluster "${cl.clusterName}" reports utilization of ${cl.utilizationPct.toFixed(2)}% (must be within [0%, 100%]).`,
          refs: cl.refs.annualRevenue ? [cl.refs.annualRevenue] : [],
        });
      }
      if (cl.clusterLtvPct !== undefined && (cl.clusterLtvPct < 0 || cl.clusterLtvPct > 150)) {
        addCheck({
          id: `GPU-SCHED-LTV-RANGE-${cl.row}${tid(cl.tableIdx)}`,
          kind: "GPU_CLUSTER_SCHEDULE",
          sheetName: cl.refs.allocatedDebt?.sheet ?? primarySheet,
          category: "GPU Fleet Collateral Schedule",
          title: `Out-of-Range Cluster LTV % — ${cl.clusterName}`,
          expectedValue: 150,
          actualValue: cl.clusterLtvPct,
          unit: "PCT",
          currency,
          status: "FAIL",
          detail: `Cluster "${cl.clusterName}" reports LTV of ${cl.clusterLtvPct.toFixed(2)}% (must be within [0%, 150%]).`,
          refs: cl.refs.allocatedDebt ? [cl.refs.allocatedDebt] : [],
        });
      }
      if (cl.hardwareCost !== undefined && cl.hardwareCost > 0 && cl.allocatedDebt !== undefined && cl.allocatedDebt >= 0 && cl.clusterLtvPct !== undefined) {
        const expLtv = (cl.allocatedDebt / cl.hardwareCost) * 100;
        const diff = cl.clusterLtvPct - expLtv;
        addCheck({
          id: `GPU-SCHED-LTV-${cl.row}${tid(cl.tableIdx)}`,
          kind: "GPU_CLUSTER_SCHEDULE",
          sheetName: cl.refs.allocatedDebt?.sheet ?? primarySheet,
          category: "GPU Fleet Collateral Schedule",
          title: `Cluster LTV Proof — ${cl.clusterName}`,
          expectedValue: expLtv,
          actualValue: cl.clusterLtvPct,
          variance: diff,
          unit: "PCT",
          currency,
          status: Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
          detail: `${formatGpuMoney(cl.allocatedDebt, currency)} / ${formatGpuMoney(cl.hardwareCost, currency)} = ${expLtv.toFixed(2)}% vs Reported ${cl.clusterLtvPct.toFixed(2)}%.`,
          refs: [cl.refs.allocatedDebt, cl.refs.hardwareCost].filter(Boolean) as GpuSpvCellRef[],
        });
      }
      if (cl.gpuCount !== undefined && cl.gpuCount > 0 && cl.ratePerGpuHr !== undefined && cl.ratePerGpuHr > 0 && cl.utilizationPct !== undefined && cl.utilizationPct >= 0 && cl.utilizationPct <= 100 && cl.annualRevenue !== undefined) {
        const expRev = cl.gpuCount * 8760 * (cl.utilizationPct / 100) * cl.ratePerGpuHr;
        const diff = cl.annualRevenue - expRev;
        const tol = hasExplicitMat ? moneyTol : Math.max(1000, expRev * 0.01);
        addCheck({
          id: `GPU-SCHED-REV-${cl.row}${tid(cl.tableIdx)}`,
          kind: "GPU_CLUSTER_SCHEDULE",
          sheetName: cl.refs.annualRevenue?.sheet ?? primarySheet,
          category: "GPU Fleet Collateral Schedule",
          title: `Cluster Revenue Proof — ${cl.clusterName}`,
          expectedValue: expRev,
          actualValue: cl.annualRevenue,
          variance: diff,
          unit: "MONEY",
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `${cl.gpuCount.toLocaleString("en-US")} × 8,760 × ${cl.utilizationPct.toFixed(1)}% × ${ccyPfx}${cl.ratePerGpuHr.toFixed(2)}/hr = ${formatGpuMoney(expRev, currency)} vs Reported ${formatGpuMoney(cl.annualRevenue, currency)}.`,
          refs: cl.refs.annualRevenue ? [cl.refs.annualRevenue] : [],
        });
      }
    }

    if (hasG) schedTotalGpus = sumG;
    if (hasMw) schedTotalMw = sumMw;
    if (hasHw) schedTotalHw = sumHw;
    if (hasDebt) schedTotalDebt = sumDebt;
    if (hasRev) schedTotalRev = sumRev;

    for (const ft of footings) {
      const sub = clusters.slice(ft.start, ft.end);
      const checkFoot = (label: string, code: string, unit: GpuSpvAuditCheck["unit"], ef: ExtractedField | undefined, getter: (cl: GpuClusterRow) => number | undefined) => {
        if (!ef) return;
        const vals = sub.map(getter).filter((v): v is number => v !== undefined);
        if (vals.length === 0) return;
        const sumVal = vals.reduce((a, b) => a + b, 0);
        const diff = ef.value - sumVal;
        const tol = unit === "MONEY" ? (hasExplicitMat ? moneyTol : Math.max(1000, Math.abs(sumVal) * 0.005)) : Math.max(0.5, Math.abs(sumVal) * 0.005);
        addCheck({
          id: `GPU-SCHED-FOOT-${code}${tid(ft.tableIdx)}`,
          kind: "GPU_CLUSTER_SCHEDULE",
          sheetName: ft.sheet,
          category: "GPU Fleet Collateral Schedule",
          title: `Fleet Schedule Footing — ${label}`,
          expectedValue: sumVal,
          actualValue: ef.value,
          variance: diff,
          unit,
          currency,
          status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
          detail: `Sum of ${label} (${unit === "MONEY" ? formatGpuMoney(sumVal, currency) : sumVal.toFixed(1)}) vs Total Row (${unit === "MONEY" ? formatGpuMoney(ef.value, currency) : ef.value.toFixed(1)}).`,
          refs: [ef.ref],
        });
      };
      checkFoot("GPU Count", "COUNT", "COUNT", ft.gpuCount, (cl) => cl.gpuCount);
      checkFoot("IT Power (MW)", "MW", "MW", ft.powerMw, (cl) => cl.itPowerMw);
      checkFoot("Hardware Cost", "HW", "MONEY", ft.hwCost, (cl) => cl.hardwareCost);
      checkFoot("Allocated Debt", "DEBT", "MONEY", ft.debt, (cl) => cl.allocatedDebt);
      checkFoot("Annual Revenue", "REV", "MONEY", ft.rev, (cl) => cl.annualRevenue);
    }

    const primaryTableIdx = footings[0]?.tableIdx ?? 0;
    const primaryRows = multiTbl ? clusters.filter((cl) => cl.tableIdx === primaryTableIdx) : clusters;
    const sumField = (rows: GpuClusterRow[], get: (cl: GpuClusterRow) => number | undefined): number | undefined => {
      const vals = rows.map(get).filter((v): v is number => v !== undefined);
      return vals.length > 0 ? vals.reduce((a, b) => a + b, 0) : undefined;
    };
    const headGpus = sumField(primaryRows, (cl) => cl.gpuCount);
    const headMw = sumField(primaryRows, (cl) => cl.itPowerMw);
    const headHw = sumField(primaryRows, (cl) => cl.hardwareCost);
    const headDebt = sumField(primaryRows, (cl) => cl.allocatedDebt);
    const headRev = sumField(primaryRows, (cl) => cl.annualRevenue);
    if (multiTbl) {
      warnings.push(`Multiple GPU cluster schedules detected (${footings.length}); headline reconciliations use primary schedule #1 to avoid double-counting.`);
    }

    if (headGpus !== undefined && gpuCount !== undefined) {
      const diff = gpuCount - headGpus;
      addCheck({
        id: "GPU-SCHED-HEADLINE-COUNT",
        kind: "GPU_CLUSTER_SCHEDULE",
        sheetName: getRef("totalGpuCount")?.sheet ?? primarySheet,
        category: "GPU Fleet Collateral Schedule",
        title: "Schedule GPU Count vs Headline Total GPU Count",
        expectedValue: headGpus,
        actualValue: gpuCount,
        variance: diff,
        unit: "COUNT",
        currency,
        status: Math.abs(diff) <= 0.5 ? "PASS" : "FAIL",
        detail: `Schedule GPU Count (${headGpus.toLocaleString("en-US")}) vs Headline (${gpuCount.toLocaleString("en-US")}).`,
        refs: collectRefs("totalGpuCount"),
      });
    }
    if (headMw !== undefined && itMw !== undefined) {
      const diff = itMw - headMw;
      const tol = Math.max(0.5, Math.abs(itMw) * 0.005);
      addCheck({
        id: "GPU-SCHED-HEADLINE-MW",
        kind: "GPU_CLUSTER_SCHEDULE",
        sheetName: getRef("totalItPowerMw")?.sheet ?? primarySheet,
        category: "GPU Fleet Collateral Schedule",
        title: "Schedule IT Power (MW) vs Headline Total IT Power (MW)",
        expectedValue: headMw,
        actualValue: itMw,
        variance: diff,
        unit: "MW",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Schedule IT Power (${headMw.toFixed(1)} MW) vs Headline (${itMw.toFixed(1)} MW).`,
        refs: collectRefs("totalItPowerMw"),
      });
    }
    if (headHw !== undefined && effHwCost !== undefined) {
      const diff = effHwCost - headHw;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, effHwCost * 0.005);
      addCheck({
        id: "GPU-SCHED-HEADLINE-COST",
        kind: "GPU_CLUSTER_SCHEDULE",
        sheetName: getRef("totalHardwareCost")?.sheet ?? primarySheet,
        category: "GPU Fleet Collateral Schedule",
        title: "Schedule Hardware Cost vs Headline Total Hardware Cost",
        expectedValue: headHw,
        actualValue: effHwCost,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Schedule Hardware Cost (${formatGpuMoney(headHw, currency)}) vs Headline (${formatGpuMoney(effHwCost, currency)}).`,
        refs: collectRefs("totalHardwareCost"),
      });
    }
    if (headDebt !== undefined && spvDebt !== undefined) {
      const diff = spvDebt - headDebt;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, spvDebt * 0.005);
      addCheck({
        id: "GPU-SCHED-HEADLINE-DEBT",
        kind: "GPU_CLUSTER_SCHEDULE",
        sheetName: getRef("gpuSpvDebt")?.sheet ?? primarySheet,
        category: "GPU Fleet Collateral Schedule",
        title: "Schedule Allocated Debt vs Headline GPU SPV Debt",
        expectedValue: headDebt,
        actualValue: spvDebt,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Schedule Allocated Debt (${formatGpuMoney(headDebt, currency)}) vs Headline (${formatGpuMoney(spvDebt, currency)}).`,
        refs: collectRefs("gpuSpvDebt"),
      });
    }
    if (headRev !== undefined && effRev !== undefined) {
      const diff = effRev - headRev;
      const tol = hasExplicitMat ? moneyTol : Math.max(1000, effRev * 0.005);
      addCheck({
        id: "GPU-SCHED-HEADLINE-REV",
        kind: "GPU_CLUSTER_SCHEDULE",
        sheetName: getRef("annualComputeRevenue")?.sheet ?? primarySheet,
        category: "GPU Fleet Collateral Schedule",
        title: "Schedule Compute Revenue vs Headline Annual Compute Revenue",
        expectedValue: headRev,
        actualValue: effRev,
        variance: diff,
        unit: "MONEY",
        currency,
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        detail: `Schedule Compute Revenue (${formatGpuMoney(headRev, currency)}) vs Headline (${formatGpuMoney(effRev, currency)}).`,
        refs: collectRefs("annualComputeRevenue"),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  if (checks.length === 0) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName,
      sourceKind,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, clusterCount: clusters.length, gpuSpvScore: 0, gpuSpvGrade: "F" },
      checks: [],
      clusters,
      warnings: ["Detected GPU SPV labels but insufficient paired inputs to execute deterministic collateral & DSCR proofs."],
    };
  }

  let score = 100 - failCount * 15 - warningCount * 5;
  const hasCritical = checks.some((c) => c.status === "FAIL");
  if (hasCritical && score > 55) score = 55;
  score = Math.max(0, Math.min(100, Math.round(score)));
  const gpuSpvGrade: GpuSpvMetrics["gpuSpvGrade"] =
    score >= 95 ? "A+" : score >= 88 ? "A" : score >= 78 ? "B" : score >= 68 ? "C" : score >= 55 ? "D" : "F";
  const overallStatus: GpuSpvAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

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
      totalGpuCount: gpuCount,
      costPerGpu,
      totalHardwareCost: effHwCost,
      gpuSpvDebt: spvDebt,
      gpuLtvPct: effLtv,
      usefulLifeYears: lifeYrs,
      residualValuePct: effResidPct,
      terminalResidualValue: residVal,
      effectiveRatePerGpuHr: rateHr,
      clusterUtilizationPct: utilPct,
      takeOrPayCoveragePct: topPct,
      annualComputeRevenue: effRev,
      totalItPowerMw: itMw,
      pueRatio: pue,
      powerRatePerMwh: pwrRate,
      annualPowerCost: effPwrCost,
      annualColoOpsCost: annColo,
      annualClusterEbitda: annEbitda,
      annualSpvDebtService: annDs,
      gpuSpvDscrX: effDscr,
      debtTenorYears: debtTenor,
      contractTermYears: contractTerm,
      singleOfftakerPct: offtakerPct,
      clusterCount: clusters.length,
      scheduleTotalGpuCount: schedTotalGpus,
      scheduleTotalPowerMw: schedTotalMw,
      scheduleTotalHardwareCost: schedTotalHw,
      scheduleTotalDebt: schedTotalDebt,
      scheduleTotalRevenue: schedTotalRev,
      gpuSpvScore: score,
      gpuSpvGrade,
    },
    checks,
    clusters,
    warnings,
  };
}

function escMdInline(s: string): string {
  return s
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
    .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\r?\n/g, " ")
    .replace(/([\\|`*_\[\]<>])/g, "\\$1");
}

function escMdCodeSpan(s: string): string {
  const clean = s
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
    .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/[\r\n`]+/g, " ");
  return `\`${clean}\``;
}

export function renderGpuCloudSpvDebtMarkdown(
  report: GpuSpvAuditReport,
  engagement?: { clientName?: string; engagementPeriod?: string; periodLabel?: string; preparedBy?: string; reviewer?: string },
): string {
  const m = report.metrics;
  const fp = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—");
  const fx = (v?: number) => (v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—");
  const ccyPfx = FORMAT_CCY_PREFIX[m.currency] ?? `${m.currency} `;
  const periodStr = engagement?.engagementPeriod ?? engagement?.periodLabel;
  const lines: string[] = [
    `# Crossfoot Institutional AI Data-Center & NeoCloud GPU-Backed SPV Debt Audit Memo`,
    "",
    `- **Engine:** Crossfoot v${report.version} (Enterprise Super-Engine #45 · HISTORIC 1,800 Canonical Functions!)`,
    `- **Source:** ${escMdCodeSpan(report.sourceName)} (${report.sourceKind.toUpperCase()})`,
  ];
  if (engagement?.clientName) lines.push(`- **NeoCloud / SPV Borrower:** ${escMdInline(engagement.clientName)}`);
  if (periodStr) lines.push(`- **Reporting Period:** ${escMdInline(periodStr)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMdInline(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMdInline(engagement.reviewer)}`);
  lines.push(
    `- **Overall Verdict:** **${report.overallStatus}** · Score **${m.gpuSpvScore}/100 (${m.gpuSpvGrade})** · ${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail`,
    "",
    "## Executive GPU Collateral, Compute Economics & SPV Credit Scorecard",
    "",
    "| Metric | Value |",
    "|---|---|",
    `| Total GPUs / Hardware Cost / GPU SPV Debt / Advance LTV | ${m.totalGpuCount !== undefined ? m.totalGpuCount.toLocaleString("en-US") : "—"} / ${formatGpuMoney(m.totalHardwareCost, m.currency)} / ${formatGpuMoney(m.gpuSpvDebt, m.currency)} / ${fp(m.gpuLtvPct)} |`,
    `| Useful Life / Residual % / Terminal Residual / $/GPU-Hr | ${m.usefulLifeYears !== undefined ? `${m.usefulLifeYears.toFixed(1)} yrs` : "—"} / ${fp(m.residualValuePct)} / ${formatGpuMoney(m.terminalResidualValue, m.currency)} / ${m.effectiveRatePerGpuHr !== undefined ? `${ccyPfx}${m.effectiveRatePerGpuHr.toFixed(2)}/hr` : "—"} |`,
    `| Utilization / Take-or-Pay % / Compute Rev / Cluster EBITDA | ${fp(m.clusterUtilizationPct)} / ${fp(m.takeOrPayCoveragePct)} / ${formatGpuMoney(m.annualComputeRevenue, m.currency)} / ${formatGpuMoney(m.annualClusterEbitda, m.currency)} |`,
    `| IT Power (MW) / PUE / SPV DSCR / Debt vs Contract Tenor | ${m.totalItPowerMw !== undefined ? `${m.totalItPowerMw.toFixed(1)} MW` : "—"} / ${m.pueRatio !== undefined ? m.pueRatio.toFixed(2) : "—"} / ${fx(m.gpuSpvDscrX)} / ${m.debtTenorYears !== undefined ? `${m.debtTenorYears.toFixed(1)}y` : "—"} vs ${m.contractTermYears !== undefined ? `${m.contractTermYears.toFixed(1)}y` : "—"} |`,
    "",
  );
  if (report.clusters.length > 0) {
    lines.push(
      "## GPU Cluster Fleet Collateral Schedule",
      "",
      "| Cluster | Model | GPUs | MW | Hardware Cost | SPV Debt | LTV | $/GPU-Hr | Util | Annual Rev |",
      "|---|---|---:|---:|---:|---:|---:|---:|---:|---:|",
      ...report.clusters.map(
        (cl) =>
          `| ${escMdInline(cl.clusterName)} | ${escMdInline(cl.gpuModel ?? "—")} | ${cl.gpuCount !== undefined ? cl.gpuCount.toLocaleString("en-US") : "—"} | ${cl.itPowerMw !== undefined ? cl.itPowerMw.toFixed(1) : "—"} | ${formatGpuMoney(cl.hardwareCost, m.currency)} | ${formatGpuMoney(cl.allocatedDebt, m.currency)} | ${fp(cl.clusterLtvPct)} | ${cl.ratePerGpuHr !== undefined ? `${ccyPfx}${cl.ratePerGpuHr.toFixed(2)}` : "—"} | ${fp(cl.utilizationPct)} | ${formatGpuMoney(cl.annualRevenue, m.currency)} |`,
      ),
      "",
    );
  }
  lines.push("## Deterministic GPU SPV Credit Audit Ledger", "", "| ID | Check | Status | Detail |", "|---|---|---|---|");
  for (const c of report.checks) {
    lines.push(`| ${escMdInline(c.id)} | ${escMdInline(c.title)} | **${c.status}** | ${escMdInline(c.detail)} |`);
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Scope Notes", ...report.warnings.map((w) => `- ${escMdInline(w)}`));
  }
  return lines.join("\n");
}
